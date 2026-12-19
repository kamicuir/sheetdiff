"""Human-readable terminal rendering of a :class:`WorkbookDiff`."""

from __future__ import annotations

import json
from typing import Dict, List, Optional, Tuple

from .diff import CellChange, RowRecord, SheetDiff, WorkbookDiff
from .formula import col_to_letters
from .xlsx import Cell

_RESET = "\x1b[0m"
_BOLD = "\x1b[1m"
_DIM = "\x1b[2m"
_RED = "\x1b[31m"
_GREEN = "\x1b[32m"
_YELLOW = "\x1b[33m"
_CYAN = "\x1b[36m"

_VALUE_LIMIT = 48
_FIELD_LIMIT = 36


class _Ink:
    def __init__(self, enabled: bool) -> None:
        self.enabled = enabled

    def __call__(self, text: str, *codes: str) -> str:
        if not self.enabled or not codes:
            return text
        return "".join(codes) + text + _RESET


def cell_inline(cell: Optional[Cell], limit: int = _VALUE_LIMIT) -> str:
    """Render a cell as a single-line value (formulas with a leading ``=``)."""
    if cell is None:
        return "(empty)"
    if cell.formula is not None:
        text = "=" + cell.formula
    elif cell.kind == "text":
        text = json.dumps(cell.value, ensure_ascii=False)
    elif cell.kind == "derived":
        text = cell.display or "(array result)"
    else:
        text = cell.display
    return _truncate(text, limit)


def _truncate(text: str, limit: int) -> str:
    if len(text) <= limit:
        return text
    return text[: limit - 1] + "…"


def _plural(count: int, singular: str, plural: Optional[str] = None) -> str:
    if count == 1:
        return "1 %s" % singular
    return "%d %s" % (count, plural or singular + "s")


def summary_line(result: WorkbookDiff) -> str:
    s = result.summary
    parts: List[str] = []
    if s.get("sheets_changed"):
        parts.append("%d of %d sheets changed" % (s["sheets_changed"], s.get("sheets_total", len(result.sheets))))
    if s.get("cells_modified"):
        parts.append(_plural(s["cells_modified"], "cell") + " modified")
    if s.get("cells_added"):
        parts.append(_plural(s["cells_added"], "cell") + " added")
    if s.get("cells_removed"):
        parts.append(_plural(s["cells_removed"], "cell") + " removed")
    if s.get("formula_changes"):
        parts.append(_plural(s["formula_changes"], "formula") + " changed")
    if s.get("rows_added"):
        parts.append(_plural(s["rows_added"], "row") + " added")
    if s.get("rows_removed"):
        parts.append(_plural(s["rows_removed"], "row") + " removed")
    return " · ".join(parts)


def _sheet_annotation(sheet: SheetDiff) -> str:
    bits: List[str] = []
    if sheet.renamed_from is not None:
        bits.append("renamed from %s" % json.dumps(sheet.renamed_from, ensure_ascii=False))
    if sheet.alignment == "key" and sheet.key_col is not None:
        label = " (%s)" % json.dumps(sheet.key_label, ensure_ascii=False) if sheet.key_label else ""
        bits.append("rows matched by key column %s%s" % (col_to_letters(sheet.key_col), label))
    return ", ".join(bits)


def _row_label(sheet: SheetDiff, row: int) -> str:
    if sheet.alignment == "key":
        if row == 1:
            return "Row 1 (header)"
        key_cell = None
        if sheet.new_sheet is not None:
            key_cell = sheet.new_sheet.cells.get((row, sheet.key_col))
        if key_cell is not None and key_cell.display != "":
            name = sheet.key_label or col_to_letters(sheet.key_col or 1)
            return "Row %d [%s=%s]" % (row, name, _truncate(key_cell.display, 32))
    return "Row %d" % row


def _field_name(sheet: SheetDiff, col: int) -> str:
    cell = sheet.header.get(col) or sheet.old_header.get(col)
    if cell is not None and cell.kind == "text" and str(cell.value).strip():
        return str(cell.value).strip()
    return col_to_letters(col)


def _row_record_line(sheet: SheetDiff, record: RowRecord, sign: str, ink: _Ink) -> str:
    fields: List[str] = []
    for col in sorted(record.cells):
        if sheet.key_col is not None and col == sheet.key_col:
            continue
        value = cell_inline(record.cells[col], _FIELD_LIMIT)
        if value.startswith("="):
            fields.append("%s %s" % (_field_name(sheet, col), value))
        else:
            fields.append("%s=%s" % (_field_name(sheet, col), value))
    key_part = ""
    if record.key is not None and sheet.key_col is not None:
        key_part = " [%s=%s]" % (sheet.key_label or col_to_letters(sheet.key_col), _truncate(record.key, 32))
    tail = ("  " + "  ".join(fields)) if fields else ""
    code = _GREEN if sign == "+" else _RED
    return "  %s Row %d%s%s" % (ink(sign, _BOLD, code), record.row, ink(key_part, _DIM), tail)


def _change_line(change: CellChange, ink: _Ink) -> str:
    old = cell_inline(change.old)
    new = cell_inline(change.new)
    if change.kind == "added":
        return "      %s  %s" % (ink("+", _GREEN), ink(new, _GREEN))
    if change.kind == "removed":
        return "      %s  %s" % (ink("-", _RED), ink(old, _RED))
    return "      %s  %s %s %s" % (change.ref, ink(old, _RED), ink("→", _DIM), ink(new, _GREEN))


def _render_modified_sheet(sheet: SheetDiff, ink: _Ink) -> List[str]:
    lines: List[str] = []
    annotation = _sheet_annotation(sheet)
    title = "  " + ink(sheet.name, _BOLD, _CYAN)
    if annotation:
        title += "  " + ink("(%s)" % annotation, _DIM)
    lines.append(title)

    if sheet.alignment == "key":
        # Group modified-row cell changes by their (new) row.
        by_row: Dict[int, List[CellChange]] = {}
        for change in sheet.cells:
            by_row.setdefault(change.row, []).append(change)
        events: List[Tuple[int, int, List[str]]] = []
        for row, changes in by_row.items():
            block = ["  %s %s" % (ink("~", _BOLD, _YELLOW), ink(_row_label(sheet, row), _BOLD))]
            block.extend(_change_line(c, ink) for c in changes)
            events.append((row, 0, block))
        for record in sheet.rows_added:
            events.append((record.row, 1, [_row_record_line(sheet, record, "+", ink)]))
        for _, _, block in sorted(events, key=lambda item: (item[0], item[1])):
            lines.extend(block)
        for record in sheet.rows_removed:
            lines.append(_row_record_line(sheet, record, "-", ink))
    else:
        by_row = {}
        for change in sheet.cells:
            by_row.setdefault(change.row, []).append(change)
        for row in sorted(by_row):
            lines.append("  %s %s" % (ink("~", _BOLD, _YELLOW), ink("Row %d" % row, _BOLD)))
            for change in by_row[row]:
                lines.append(_change_line(change, ink))
    return lines


def render_text(result: WorkbookDiff, color: bool = False) -> str:
    """Render *result* as a compact, coloured (optional) terminal report."""
    ink = _Ink(color)
    lines: List[str] = []
    header = "%s %s %s" % (ink(result.old_path, _BOLD), ink("→", _DIM), ink(result.new_path, _BOLD))
    lines.append(header)
    lines.append("")

    if result.identical:
        lines.append(ink("No differences: the workbooks are identical.", _GREEN))
        return "\n".join(lines) + "\n"

    for sheet in result.sheets:
        if sheet.status == "unchanged":
            continue
        if sheet.status == "added":
            count = len(sheet.cells)
            lines.append(
                "  %s  %s"
                % (ink(sheet.name, _BOLD, _CYAN), ink("(new sheet, %s)" % _plural(count, "non-empty cell"), _GREEN))
            )
            lines.append("")
            continue
        if sheet.status == "removed":
            count = len(sheet.cells)
            lines.append(
                "  %s  %s"
                % (ink(sheet.name, _BOLD, _CYAN), ink("(sheet removed, %s)" % _plural(count, "non-empty cell"), _RED))
            )
            lines.append("")
            continue
        lines.extend(_render_modified_sheet(sheet, ink))
        lines.append("")

    summary = summary_line(result)
    if summary:
        lines.append(ink("Summary: " + summary, _DIM))
    return "\n".join(lines).rstrip() + "\n"
