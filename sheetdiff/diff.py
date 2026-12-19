"""Semantic diff engine for loaded workbooks.

Two comparison modes are supported for matched sheets:

``positional``
    Cells are compared by coordinate (A1 with A1, B2 with B2).  This is the
    right choice for dashboards, forms and free-form layouts.

``key``
    Row 1 is treated as the header and rows below are matched by a key
    column.  Inserted, deleted or reordered rows therefore show up as row
    events instead of shifting every cell below them.  A key column is
    chosen explicitly (``key_col``) or detected conservatively by
    :func:`detect_key_column`.

Cells are compared semantically: formulas by their text (cached results are
ignored, they are recomputed by Excel anyway), numbers by numeric value
(``1`` equals ``1.0``), and everything else by type and value.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Dict, List, Optional, Tuple

from .formula import col_to_letters, formula_to_r1c1
from .xlsx import Cell, Sheet, Workbook, cell_ref


class DiffError(Exception):
    """Raised for invalid diff options, e.g. a key column that is not unique."""


@dataclass
class CellChange:
    ref: str
    row: int
    col: int
    kind: str  # "modified" | "added" | "removed"
    old: Optional[Cell] = None
    new: Optional[Cell] = None


@dataclass
class RowRecord:
    row: int
    key: Optional[str]
    cells: Dict[int, Cell] = field(default_factory=dict)


@dataclass
class SheetDiff:
    name: str
    old_name: Optional[str]
    status: str  # "added" | "removed" | "modified" | "renamed" | "unchanged"
    renamed_from: Optional[str] = None
    alignment: Optional[str] = None  # "key" | "positional" | None
    key_col: Optional[int] = None
    key_label: Optional[str] = None
    header: Dict[int, Cell] = field(default_factory=dict)
    old_header: Dict[int, Cell] = field(default_factory=dict)
    cells: List[CellChange] = field(default_factory=list)
    rows_added: List[RowRecord] = field(default_factory=list)
    rows_removed: List[RowRecord] = field(default_factory=list)
    old_sheet: Optional[Sheet] = field(default=None, repr=False, compare=False)
    new_sheet: Optional[Sheet] = field(default=None, repr=False, compare=False)

    @property
    def changed(self) -> bool:
        return self.status in ("added", "removed", "modified", "renamed")


@dataclass
class WorkbookDiff:
    old_path: str
    new_path: str
    sheets: List[SheetDiff] = field(default_factory=list)
    identical: bool = True
    summary: Dict[str, int] = field(default_factory=dict)

    def to_dict(self) -> dict:
        return {
            "old": self.old_path,
            "new": self.new_path,
            "identical": self.identical,
            "summary": dict(self.summary),
            "sheets": [_sheet_to_dict(s) for s in self.sheets],
        }


def cell_to_dict(cell: Optional[Cell]) -> Optional[dict]:
    if cell is None:
        return None
    return {
        "kind": cell.kind,
        "value": cell.value,
        "formula": ("=" + cell.formula) if cell.formula is not None else None,
        "display": cell.display,
    }


def _sheet_to_dict(sheet: SheetDiff) -> dict:
    return {
        "name": sheet.name,
        "old_name": sheet.old_name,
        "status": sheet.status,
        "renamed_from": sheet.renamed_from,
        "alignment": sheet.alignment,
        "key_column": col_to_letters(sheet.key_col) if sheet.key_col else None,
        "key_label": sheet.key_label,
        "cells": [
            {
                "ref": c.ref,
                "row": c.row,
                "col": c.col,
                "kind": c.kind,
                "old": cell_to_dict(c.old),
                "new": cell_to_dict(c.new),
            }
            for c in sheet.cells
        ],
        "rows_added": [
            {"row": r.row, "key": r.key, "cells": {col_to_letters(col): cell_to_dict(cell) for col, cell in sorted(r.cells.items())}}
            for r in sheet.rows_added
        ],
        "rows_removed": [
            {"row": r.row, "key": r.key, "cells": {col_to_letters(col): cell_to_dict(cell) for col, cell in sorted(r.cells.items())}}
            for r in sheet.rows_removed
        ],
    }


# ---------------------------------------------------------------------------
# Cell comparison
# ---------------------------------------------------------------------------


def cells_equal(
    a: Optional[Cell],
    b: Optional[Cell],
    a_pos: Optional[Tuple[int, int]] = None,
    b_pos: Optional[Tuple[int, int]] = None,
) -> bool:
    """Semantic equality of two cells (``None`` means an empty cell).

    Formula cells are identified by their formula; cached results are ignored
    so recalculated files do not produce spurious changes.  When positions are
    supplied, formulas are compared in canonical R1C1 form so a formula that
    merely moved with its row (``=D5*E5`` -> ``=D6*E6``) is still equal.
    """
    if a is None or b is None:
        return a is b
    if a.formula is not None or b.formula is not None:
        if a.formula is None or b.formula is None:
            return False
        if a.formula == b.formula:
            return True
        if a_pos is None or b_pos is None:
            return False
        return formula_to_r1c1(a.formula, a_pos[0], a_pos[1]) == formula_to_r1c1(b.formula, b_pos[0], b_pos[1])
    return a.kind == b.kind and a.value == b.value


def _key_of(cell: Optional[Cell]) -> Optional[Tuple[str, object]]:
    """Return a hashable key for a cell, or ``None`` if it cannot be a key."""
    if cell is None or cell.kind not in ("number", "text", "bool"):
        return None
    return (cell.kind, cell.value)


def _rows_by_index(sheet: Sheet) -> Dict[int, Dict[int, Cell]]:
    rows: Dict[int, Dict[int, Cell]] = {}
    for (row, col), cell in sheet.cells.items():
        rows.setdefault(row, {})[col] = cell
    return rows


def _header_label(cell: Optional[Cell]) -> Optional[str]:
    if cell is None or cell.kind != "text":
        return None
    text = str(cell.value).strip()
    return text or None


def _header_plausible(rows: Dict[int, Dict[int, Cell]]) -> bool:
    header = rows.get(1, {})
    if len(header) < 2:
        return False
    if any(cell.kind != "text" for cell in header.values()):
        return False
    return any(row > 1 for row in rows)


def _column_keys(rows: Dict[int, Dict[int, Cell]], col: int) -> Optional[List[Tuple[str, object]]]:
    """Return the key of every data row, or ``None`` if *col* is not a usable key."""
    keys: List[Tuple[str, object]] = []
    seen = set()
    for row in sorted(r for r in rows if r > 1):
        key = _key_of(rows[row].get(col))
        if key is None or key in seen:
            return None
        seen.add(key)
        keys.append(key)
    return keys or None


def detect_key_column(old_rows: Dict[int, Dict[int, Cell]], new_rows: Dict[int, Dict[int, Cell]]) -> Optional[int]:
    """Conservatively detect a key column shared by two sheets.

    Requirements: row 1 is a text header in both sheets, a candidate column
    has a non-empty, unique, non-empty key in every data row of both sheets,
    and at least half of the larger key set is shared.
    """
    if not _header_plausible(old_rows) or not _header_plausible(new_rows):
        return None
    old_header = old_rows.get(1, {})
    new_header = new_rows.get(1, {})
    for col in sorted(set(old_header) & set(new_header)):
        if old_header[col].kind != "text" or new_header[col].kind != "text":
            continue
        old_keys = _column_keys(old_rows, col)
        new_keys = _column_keys(new_rows, col)
        if not old_keys or not new_keys:
            continue
        old_set, new_set = set(old_keys), set(new_keys)
        shared = len(old_set & new_set)
        if shared == 0:
            continue
        if shared / max(len(old_set), len(new_set)) < 0.5:
            continue
        return col
    return None


# ---------------------------------------------------------------------------
# Sheet diff
# ---------------------------------------------------------------------------


def _diff_positional(old: Sheet, new: Sheet) -> List[CellChange]:
    changes: List[CellChange] = []
    for pos in sorted(set(old.cells) | set(new.cells)):
        a = old.cells.get(pos)
        b = new.cells.get(pos)
        if cells_equal(a, b, pos, pos):
            continue
        row, col = pos
        if a is None:
            kind = "added"
        elif b is None:
            kind = "removed"
        else:
            kind = "modified"
        changes.append(CellChange(ref=cell_ref(row, col), row=row, col=col, kind=kind, old=a, new=b))
    return changes


def _row_record(row: int, cells: Dict[int, Cell], key_col: int) -> RowRecord:
    key_cell = cells.get(key_col)
    key_display = key_cell.display if key_cell is not None else None
    if key_display == "":
        key_display = None
    return RowRecord(row=row, key=key_display, cells=dict(cells))


def _index_key_rows(sheet: Sheet, rows: Dict[int, Dict[int, Cell]], key_col: int) -> Dict[Tuple[str, object], int]:
    col_letters = col_to_letters(key_col)
    mapping: Dict[Tuple[str, object], int] = {}
    first_row: Dict[Tuple[str, object], int] = {}
    for row in sorted(r for r in rows if r > 1):
        key = _key_of(rows[row].get(key_col))
        if key is None:
            raise DiffError(
                "%s: row %d has no usable value in key column %s" % (sheet.name, row, col_letters)
            )
        if key in mapping:
            display = rows[row][key_col].display if key_col in rows[row] else str(key[1])
            raise DiffError(
                "%s: duplicate key %r in column %s (rows %d and %d); "
                "key values must be unique" % (sheet.name, display, col_letters, first_row[key], row)
            )
        mapping[key] = row
        first_row[key] = row
    return mapping


def _diff_by_key(
    sheet_diff: SheetDiff,
    old: Sheet,
    new: Sheet,
    old_rows: Dict[int, Dict[int, Cell]],
    new_rows: Dict[int, Dict[int, Cell]],
    key_col: int,
) -> None:
    old_map = _index_key_rows(old, old_rows, key_col)
    new_map = _index_key_rows(new, new_rows, key_col)

    changes: List[CellChange] = []
    rows_added: List[RowRecord] = []
    rows_removed: List[RowRecord] = []

    # Row 1 is the header: column renames/additions/removals are real changes.
    old_header = old_rows.get(1, {})
    new_header = new_rows.get(1, {})
    for col in sorted(set(old_header) | set(new_header)):
        a = old_header.get(col)
        b = new_header.get(col)
        if cells_equal(a, b):
            continue
        kind = "added" if a is None else ("removed" if b is None else "modified")
        changes.append(CellChange(ref=cell_ref(1, col), row=1, col=col, kind=kind, old=a, new=b))

    for key, new_row in sorted(new_map.items(), key=lambda item: item[1]):
        new_cells = new_rows[new_row]
        if key not in old_map:
            rows_added.append(_row_record(new_row, new_cells, key_col))
            continue
        old_row = old_map[key]
        old_cells = old_rows[old_row]
        for col in sorted(set(old_cells) | set(new_cells)):
            if col == key_col:
                continue
            a = old_cells.get(col)
            b = new_cells.get(col)
            if cells_equal(a, b, (old_row, col), (new_row, col)):
                continue
            if a is None:
                kind = "added"
            elif b is None:
                kind = "removed"
            else:
                kind = "modified"
            changes.append(CellChange(ref=cell_ref(new_row, col), row=new_row, col=col, kind=kind, old=a, new=b))

    for key, old_row in sorted(old_map.items(), key=lambda item: item[1]):
        if key not in new_map:
            rows_removed.append(_row_record(old_row, old_rows[old_row], key_col))

    changes.sort(key=lambda c: (c.row, c.col))
    sheet_diff.cells = changes
    sheet_diff.rows_added = rows_added
    sheet_diff.rows_removed = rows_removed


def _sheet_with_all_cells(sheet: Sheet, kind: str) -> List[CellChange]:
    changes: List[CellChange] = []
    for pos in sorted(sheet.cells):
        row, col = pos
        cell = sheet.cells[pos]
        if kind == "added":
            changes.append(CellChange(ref=cell_ref(row, col), row=row, col=col, kind="added", old=None, new=cell))
        else:
            changes.append(CellChange(ref=cell_ref(row, col), row=row, col=col, kind="removed", old=cell, new=None))
    return changes


def _diff_pair(
    old: Sheet,
    new: Sheet,
    renamed_from: Optional[str],
    key_col: Optional[int],
    auto_align: bool,
) -> SheetDiff:
    old_rows = _rows_by_index(old)
    new_rows = _rows_by_index(new)
    sheet_diff = SheetDiff(
        name=new.name,
        old_name=old.name,
        status="unchanged",
        renamed_from=renamed_from,
        header=dict(new_rows.get(1, {})),
        old_header=dict(old_rows.get(1, {})),
        old_sheet=old,
        new_sheet=new,
    )

    if key_col is not None:
        chosen: Optional[int] = key_col
    elif auto_align:
        chosen = detect_key_column(old_rows, new_rows)
    else:
        chosen = None

    if chosen is not None:
        sheet_diff.alignment = "key"
        sheet_diff.key_col = chosen
        label = _header_label(new_rows.get(1, {}).get(chosen)) or _header_label(old_rows.get(1, {}).get(chosen))
        sheet_diff.key_label = label
        _diff_by_key(sheet_diff, old, new, old_rows, new_rows, chosen)
    else:
        sheet_diff.alignment = "positional"
        sheet_diff.cells = _diff_positional(old, new)

    changed = bool(sheet_diff.cells or sheet_diff.rows_added or sheet_diff.rows_removed)
    if changed:
        sheet_diff.status = "modified"
    elif renamed_from is not None:
        sheet_diff.status = "renamed"
    else:
        sheet_diff.status = "unchanged"
    return sheet_diff


def diff_workbooks(
    old: Workbook,
    new: Workbook,
    key_col: Optional[int] = None,
    auto_align: bool = True,
) -> WorkbookDiff:
    """Compare two loaded workbooks.

    ``key_col`` forces key alignment on that 1-based column for every matched
    sheet.  With ``auto_align`` (the default) a key column is detected per
    sheet when the data looks tabular; pass ``auto_align=False`` to compare
    purely by cell position.
    """
    old_by_name = {s.name: s for s in old.sheets}
    matched_old_names = set()
    matches: Dict[str, Tuple[Sheet, Optional[str]]] = {}

    # 1. Same name -> same sheet.
    for new_sheet in new.sheets:
        old_sheet = old_by_name.get(new_sheet.name)
        if old_sheet is not None and old_sheet.name not in matched_old_names:
            matches[new_sheet.name] = (old_sheet, None)
            matched_old_names.add(old_sheet.name)

    # 2. Leftovers with a unique, identical sheetId -> renamed sheet.
    old_left = [s for s in old.sheets if s.name not in matched_old_names]
    new_left = [s for s in new.sheets if s.name not in matches]
    old_id_counts: Dict[str, int] = {}
    new_id_counts: Dict[str, int] = {}
    for s in old_left:
        old_id_counts[s.sheet_id] = old_id_counts.get(s.sheet_id, 0) + 1
    for s in new_left:
        new_id_counts[s.sheet_id] = new_id_counts.get(s.sheet_id, 0) + 1
    old_by_id = {s.sheet_id: s for s in old_left if old_id_counts[s.sheet_id] == 1}
    for new_sheet in new_left:
        if new_id_counts[new_sheet.sheet_id] != 1:
            continue
        old_sheet = old_by_id.get(new_sheet.sheet_id)
        if old_sheet is not None and old_sheet.name not in matched_old_names:
            matches[new_sheet.name] = (old_sheet, old_sheet.name)
            matched_old_names.add(old_sheet.name)

    sheet_diffs: List[SheetDiff] = []
    for new_sheet in new.sheets:
        if new_sheet.name in matches:
            old_sheet, renamed_from = matches[new_sheet.name]
            sheet_diffs.append(_diff_pair(old_sheet, new_sheet, renamed_from, key_col, auto_align))
        else:
            sheet_diffs.append(
                SheetDiff(
                    name=new_sheet.name,
                    old_name=None,
                    status="added",
                    cells=_sheet_with_all_cells(new_sheet, "added"),
                    new_sheet=new_sheet,
                )
            )
    for old_sheet in old.sheets:
        if old_sheet.name in matched_old_names:
            continue
        sheet_diffs.append(
            SheetDiff(
                name=old_sheet.name,
                old_name=None,
                status="removed",
                cells=_sheet_with_all_cells(old_sheet, "removed"),
                old_sheet=old_sheet,
            )
        )

    summary = {
        "sheets_total": len(sheet_diffs),
        "sheets_changed": 0,
        "sheets_added": 0,
        "sheets_removed": 0,
        "sheets_renamed": 0,
        "sheets_modified": 0,
        "sheets_unchanged": 0,
        "cells_added": 0,
        "cells_removed": 0,
        "cells_modified": 0,
        "formula_changes": 0,
        "rows_added": 0,
        "rows_removed": 0,
    }
    for sd in sheet_diffs:
        if sd.changed:
            summary["sheets_changed"] += 1
        if sd.status == "added":
            summary["sheets_added"] += 1
        elif sd.status == "removed":
            summary["sheets_removed"] += 1
        elif sd.status == "modified":
            summary["sheets_modified"] += 1
        elif sd.status == "renamed":
            summary["sheets_renamed"] += 1
        else:
            summary["sheets_unchanged"] += 1
        if sd.renamed_from is not None and sd.status == "modified":
            summary["sheets_renamed"] += 1
        for change in sd.cells:
            if change.kind == "added":
                summary["cells_added"] += 1
            elif change.kind == "removed":
                summary["cells_removed"] += 1
            else:
                summary["cells_modified"] += 1
                if change.old is not None and change.new is not None:
                    if change.old.formula != change.new.formula:
                        summary["formula_changes"] += 1
        summary["rows_added"] += len(sd.rows_added)
        summary["rows_removed"] += len(sd.rows_removed)

    identical = all(sd.status == "unchanged" for sd in sheet_diffs)
    return WorkbookDiff(
        old_path=old.path,
        new_path=new.path,
        sheets=sheet_diffs,
        identical=identical,
        summary=summary,
    )
