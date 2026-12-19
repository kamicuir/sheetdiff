"""Self-contained HTML report renderer (no external assets, no JavaScript)."""

from __future__ import annotations

import html
from typing import Dict, List, Optional, Sequence, Set, Tuple

from .diff import CellChange, RowRecord, SheetDiff, WorkbookDiff
from .formula import col_to_letters
from .xlsx import Cell, Sheet

_MAX_TABLE_ROWS = 400
_PREVIEW_ROWS = 60
_PREVIEW_COLS = 20

_CSS = """
:root {
  --bg: #f3f5f9;
  --panel: #ffffff;
  --ink: #0f172a;
  --muted: #64748b;
  --line: #e2e8f0;
  --line-strong: #cbd5e1;
  --accent: #4f46e5;
  --add-bg: #dcfce7; --add-line: #86efac; --add-ink: #166534;
  --del-bg: #fee2e2; --del-line: #fca5a5; --del-ink: #991b1b;
  --mod-bg: #fef3c7; --mod-line: #fcd34d; --mod-ink: #92400e;
  --fx: #6d28d9;
  --mono: ui-monospace, SFMono-Regular, Menlo, Consolas, "Liberation Mono", monospace;
  --sans: ui-sans-serif, system-ui, -apple-system, "Segoe UI", Roboto, "Helvetica Neue", Arial, sans-serif;
}
* { box-sizing: border-box; }
html { -webkit-text-size-adjust: 100%; }
body { margin: 0; background: var(--bg); color: var(--ink); font-family: var(--sans); font-size: 15px; line-height: 1.5; }
.hero { background: linear-gradient(135deg, #0b1220 0%, #1e293b 60%, #312e81 100%); color: #e2e8f0; padding: 34px 24px 30px; }
.hero-inner { max-width: 1180px; margin: 0 auto; }
.topline { display: flex; align-items: center; justify-content: space-between; gap: 16px; margin-bottom: 22px; }
.brand { display: flex; align-items: center; gap: 10px; font-weight: 700; letter-spacing: .02em; font-size: 15px; color: #f8fafc; }
.logo { width: 28px; height: 28px; border-radius: 8px; background: linear-gradient(135deg, #818cf8, #22d3ee); display: grid; place-items: center; color: #0b1220; font-weight: 800; font-family: var(--mono); font-size: 15px; }
.brand span { color: #94a3b8; font-weight: 500; }
.topnote { color: #94a3b8; font-size: 13px; }
h1.files { margin: 0 0 10px; font-size: clamp(20px, 2.6vw, 30px); line-height: 1.25; font-weight: 700; color: #f8fafc; word-break: break-word; }
h1.files code { font-family: var(--mono); font-size: .86em; font-weight: 600; background: rgba(148,163,184,.16); padding: 3px 9px; border-radius: 8px; color: #e0e7ff; }
h1.files .arrow { color: #67e8f9; padding: 0 6px; }
.verdict { margin: 0 0 22px; font-size: 14px; color: #cbd5e1; display: flex; align-items: center; gap: 9px; flex-wrap: wrap; }
.dot { width: 9px; height: 9px; border-radius: 50%; display: inline-block; }
.dot.warn { background: #fbbf24; box-shadow: 0 0 0 4px rgba(251,191,36,.18); }
.dot.ok { background: #34d399; box-shadow: 0 0 0 4px rgba(52,211,153,.18); }
.stats { display: grid; grid-template-columns: repeat(auto-fit, minmax(120px, 1fr)); gap: 10px; }
.stat { background: rgba(15,23,42,.55); border: 1px solid rgba(148,163,184,.22); border-radius: 12px; padding: 12px 14px; }
.stat .num { display: block; font-size: 24px; font-weight: 700; color: #f8fafc; font-variant-numeric: tabular-nums; line-height: 1.1; }
.stat .lbl { display: block; margin-top: 4px; font-size: 12px; color: #94a3b8; letter-spacing: .02em; }
.stat.zero .num { color: #64748b; }
.stat.hot { border-color: rgba(251,191,36,.45); }
.stat.hot .num { color: #fde68a; }
main { max-width: 1180px; margin: 0 auto; padding: 22px 24px 40px; }
.legend { display: flex; flex-wrap: wrap; gap: 14px; align-items: center; font-size: 12.5px; color: var(--muted); margin: 2px 0 18px; }
.legend .sw { display: inline-block; width: 12px; height: 12px; border-radius: 3px; margin-right: 6px; vertical-align: -1px; border: 1px solid rgba(15,23,42,.12); }
.sw.mod { background: var(--mod-bg); border-color: var(--mod-line); }
.sw.add { background: var(--add-bg); border-color: var(--add-line); }
.sw.del { background: var(--del-bg); border-color: var(--del-line); }
.sw.fx { background: #ede9fe; border-color: #c4b5fd; }
.legend .spacer { flex: 1; }
.nav { display: flex; flex-wrap: wrap; gap: 8px; }
.nav a { text-decoration: none; color: #334155; background: #fff; border: 1px solid var(--line); border-radius: 999px; padding: 4px 12px; font-size: 13px; font-weight: 600; }
.nav a:hover { border-color: var(--accent); color: var(--accent); }
.nav a .cnt { color: var(--muted); font-weight: 500; margin-left: 4px; }
section.sheet { background: var(--panel); border: 1px solid var(--line); border-radius: 16px; box-shadow: 0 1px 2px rgba(15,23,42,.04), 0 8px 24px -18px rgba(15,23,42,.25); margin: 0 0 22px; overflow: hidden; scroll-margin-top: 14px; }
.sheet-head { padding: 18px 20px 14px; border-bottom: 1px solid var(--line); }
.sheet-title { display: flex; align-items: center; gap: 10px; flex-wrap: wrap; margin: 0 0 6px; }
.sheet-title h2 { margin: 0; font-size: 19px; font-weight: 700; word-break: break-word; }
.badge { font-size: 11.5px; font-weight: 700; letter-spacing: .04em; text-transform: uppercase; padding: 2px 9px; border-radius: 999px; border: 1px solid transparent; }
.badge.modified, .badge.renamed { background: var(--mod-bg); color: var(--mod-ink); border-color: var(--mod-line); }
.badge.added { background: var(--add-bg); color: var(--add-ink); border-color: var(--add-line); }
.badge.removed { background: var(--del-bg); color: var(--del-ink); border-color: var(--del-line); }
.badge.unchanged { background: #f1f5f9; color: var(--muted); border-color: var(--line); }
.meta { margin: 0; color: var(--muted); font-size: 13px; }
.meta code { font-family: var(--mono); background: #f1f5f9; border: 1px solid var(--line); border-radius: 5px; padding: 0 5px; font-size: 12px; color: #334155; }
.meta .sep { padding: 0 5px; color: var(--line-strong); }
.table-wrap { overflow-x: auto; padding: 4px 0 2px; }
table.grid { border-collapse: separate; border-spacing: 0; width: 100%; font-size: 13px; }
table.grid th, table.grid td { border-bottom: 1px solid var(--line); border-right: 1px solid var(--line); padding: 6px 10px; vertical-align: top; text-align: left; }
table.grid th:last-child, table.grid td:last-child { border-right: none; }
table.grid thead th { position: sticky; top: 0; z-index: 1; background: #f8fafc; font-weight: 600; color: #334155; border-bottom: 1px solid var(--line-strong); white-space: nowrap; }
table.grid thead th .col-letter { font-family: var(--mono); font-size: 11px; color: var(--muted); font-weight: 600; margin-right: 6px; }
table.grid thead th .col-name { font-weight: 700; }
table.grid th.rowno { width: 1%; min-width: 52px; white-space: nowrap; background: #f8fafc; color: var(--muted); font-family: var(--mono); font-size: 12px; font-weight: 600; text-align: right; border-right: 1px solid var(--line-strong); }
table.grid td { min-width: 84px; max-width: 380px; overflow-wrap: anywhere; white-space: pre-wrap; font-variant-numeric: tabular-nums; }
table.grid td.num { text-align: right; }
table.grid td.empty { background: repeating-linear-gradient(135deg, #fafbfc, #fafbfc 5px, #f3f5f8 5px, #f3f5f8 10px); }
.fx { font-family: var(--mono); font-size: 12.5px; color: var(--fx); background: #f5f3ff; border: 1px solid #ddd6fe; border-radius: 5px; padding: 0 4px; white-space: pre-wrap; }
.derived { color: var(--muted); font-style: italic; }
.val-old { display: block; font-size: 11.5px; color: var(--del-ink); margin-top: 2px; }
.val-old::before { content: "was "; color: #b91c1c; opacity: .75; }
.cell-modified { background: var(--mod-bg); box-shadow: inset 0 0 0 1px var(--mod-line); }
.cell-added, tr.row-added td { background: var(--add-bg); box-shadow: inset 0 0 0 1px rgba(134,239,172,.55); }
.cell-removed, tr.row-removed td { background: var(--del-bg); box-shadow: inset 0 0 0 1px rgba(252,165,165,.6); }
tr.row-added th.rowno { color: var(--add-ink); background: #f0fdf4; }
tr.row-removed th.rowno { color: var(--del-ink); background: #fef2f2; }
tr.row-modified th.rowno { color: var(--mod-ink); background: #fffbeb; font-weight: 700; }
tr.row-removed td .fx, tr.row-added td .fx { background: rgba(255,255,255,.65); }
tr.sep td { background: #f8fafc; color: var(--muted); font-size: 12px; font-weight: 600; letter-spacing: .03em; text-transform: uppercase; padding: 6px 12px; }
tr.gap td { background: #fafbfc; color: var(--line-strong); text-align: center; padding: 2px; letter-spacing: .3em; }
.note { padding: 10px 20px 14px; color: var(--muted); font-size: 12.5px; margin: 0; }
.empty-state { background: var(--panel); border: 1px dashed var(--line-strong); border-radius: 16px; padding: 28px 22px; text-align: center; color: var(--muted); }
.empty-state strong { display: block; color: var(--ink); font-size: 17px; margin-bottom: 4px; }
details.unchanged { background: var(--panel); border: 1px solid var(--line); border-radius: 12px; padding: 12px 16px; color: var(--muted); font-size: 13px; }
details.unchanged summary { cursor: pointer; font-weight: 600; color: #334155; }
details.unchanged .chips { display: flex; flex-wrap: wrap; gap: 6px; margin-top: 10px; }
details.unchanged .chips span { background: #f1f5f9; border: 1px solid var(--line); border-radius: 999px; padding: 2px 10px; font-family: var(--mono); font-size: 12px; color: #475569; }
footer { max-width: 1180px; margin: 0 auto; padding: 0 24px 34px; color: var(--muted); font-size: 12.5px; }
footer code { font-family: var(--mono); color: #475569; }
@media print {
  body { background: #fff; }
  .hero { -webkit-print-color-adjust: exact; print-color-adjust: exact; }
  section.sheet { break-inside: avoid; box-shadow: none; }
  .legend .nav { display: none; }
}
@media (max-width: 640px) {
  .hero { padding: 24px 16px 22px; }
  main { padding: 16px 12px 30px; }
  .sheet-head { padding: 14px 14px 12px; }
}
"""


def _esc(value: object) -> str:
    return html.escape(str(value), quote=True)


def _plural(count: int, singular: str, plural: Optional[str] = None) -> str:
    if count == 1:
        return "1 %s" % singular
    return "%d %s" % (count, plural or singular + "s")


def _cell_html(cell: Optional[Cell]) -> str:
    if cell is None:
        return ""
    if cell.formula is not None:
        return '<span class="fx">=%s</span>' % _esc(cell.formula)
    if cell.kind == "derived":
        if not cell.display:
            return '<span class="derived">(array result)</span>'
        return '<span class="derived" title="result of an array formula">%s</span>' % _esc(cell.display)
    return _esc(cell.display)


def _cell_td_class(cell: Optional[Cell], extra: str = "") -> str:
    classes = ["cell"]
    if cell is None:
        classes.append("empty")
    elif cell.kind == "number":
        classes.append("num")
    if extra:
        classes.append(extra)
    return " ".join(classes)


def _column_headers(cols: Sequence[int], new_header: Dict[int, Cell], old_header: Dict[int, Cell]) -> str:
    out = ['<th class="rowno" scope="col">#</th>']
    for col in cols:
        header_cell = new_header.get(col) or old_header.get(col)
        name = ""
        if header_cell is not None and header_cell.kind == "text" and str(header_cell.value).strip():
            name = str(header_cell.value).strip()
        out.append(
            '<th scope="col"><span class="col-letter">%s</span><span class="col-name">%s</span></th>'
            % (col_to_letters(col), _esc(name))
        )
    return "<tr>" + "".join(out) + "</tr>"


def _sheet_meta(sheet: SheetDiff) -> str:
    bits: List[str] = []
    if sheet.renamed_from is not None:
        bits.append("Renamed from <code>%s</code>" % _esc(sheet.renamed_from))
    if sheet.alignment == "key" and sheet.key_col is not None:
        label = " (<code>%s</code>)" % _esc(sheet.key_label) if sheet.key_label else ""
        bits.append("Rows matched by key column <code>%s</code>%s" % (col_to_letters(sheet.key_col), label))
    elif sheet.alignment == "positional":
        bits.append("Compared cell by cell (same coordinates)")

    mod = sum(1 for c in sheet.cells if c.kind == "modified")
    add = sum(1 for c in sheet.cells if c.kind == "added")
    rem = sum(1 for c in sheet.cells if c.kind == "removed")
    fx = sum(1 for c in sheet.cells if c.kind == "modified" and c.old is not None and c.new is not None and c.old.formula != c.new.formula)
    counts: List[str] = []
    if mod:
        counts.append(_plural(mod, "cell") + " modified")
    if add:
        counts.append(_plural(add, "cell") + " added")
    if rem:
        counts.append(_plural(rem, "cell") + " removed")
    if fx:
        counts.append(_plural(fx, "formula") + " changed")
    if sheet.rows_added:
        counts.append(_plural(len(sheet.rows_added), "row") + " added")
    if sheet.rows_removed:
        counts.append(_plural(len(sheet.rows_removed), "row") + " removed")
    if sheet.status == "renamed" and not counts:
        counts.append("Content unchanged")
    if bits and counts:
        return " · ".join(bits) + '<span class="sep">|</span>' + " · ".join(counts)
    return " · ".join(bits + counts)


def _key_rows_cells(cells: Dict[int, Cell]) -> Dict[int, Cell]:
    return {col: cell for col, cell in cells.items() if cell.kind != "empty" or cell.formula is not None}


def _render_key_table(sheet: SheetDiff) -> Tuple[str, bool]:
    """Render the table for a key-aligned sheet. Returns (html, truncated)."""
    assert sheet.key_col is not None
    old_cells_by_row: Dict[int, Dict[int, Cell]] = {}
    if sheet.old_sheet is not None:
        for (row, col), cell in sheet.old_sheet.cells.items():
            old_cells_by_row.setdefault(row, {})[col] = cell
    new_cells_by_row: Dict[int, Dict[int, Cell]] = {}
    if sheet.new_sheet is not None:
        for (row, col), cell in sheet.new_sheet.cells.items():
            new_cells_by_row.setdefault(row, {})[col] = cell

    changes_by_row: Dict[int, Dict[int, CellChange]] = {}
    for change in sheet.cells:
        changes_by_row.setdefault(change.row, {})[change.col] = change

    col_set: Set[int] = {sheet.key_col}
    for header in (sheet.header, sheet.old_header):
        col_set.update(header)
    for colmap in changes_by_row.values():
        col_set.update(colmap)
    for rec in list(sheet.rows_added) + list(sheet.rows_removed):
        col_set.update(rec.cells)
    cols = sorted(col_set)

    events: List[Tuple[str, int, dict]] = []
    for row in sorted(changes_by_row):
        events.append(("modified", row, {"cells": new_cells_by_row.get(row, {}), "changes": changes_by_row[row]}))
    for rec in sheet.rows_added:
        events.append(("added", rec.row, {"record": rec}))
    for rec in sheet.rows_removed:
        events.append(("removed", rec.row, {"record": rec}))

    truncated = len(events) > _MAX_TABLE_ROWS
    shown = events[:_MAX_TABLE_ROWS]
    modified_shown = [e for e in shown if e[0] == "modified"]
    added_shown = [e for e in shown if e[0] == "added"]
    removed_shown = [e for e in shown if e[0] == "removed"]

    body: List[str] = []
    for kind, row, payload in modified_shown:
        cells: Dict[int, Cell] = payload["cells"]
        changes: Dict[int, CellChange] = payload["changes"]
        tds: List[str] = []
        for col in cols:
            change = changes.get(col)
            cell = cells.get(col)
            if change is None:
                tds.append('<td class="%s">%s</td>' % (_cell_td_class(cell), _cell_html(cell)))
            elif change.kind == "modified":
                new_html = _cell_html(change.new)
                old_html = _cell_html(change.old)
                tds.append(
                    '<td class="cell changed cell-modified"><span class="val-new">%s</span>'
                    '<span class="val-old">%s</span></td>' % (new_html, old_html)
                )
            elif change.kind == "added":
                tds.append('<td class="cell changed cell-added">%s</td>' % _cell_html(change.new))
            else:
                tds.append('<td class="cell changed cell-removed">%s</td>' % _cell_html(change.old))
        body.append('<tr class="row-modified"><th class="rowno">%d</th>%s</tr>' % (row, "".join(tds)))

    for kind, row, payload in added_shown:
        rec: RowRecord = payload["record"]
        cells = _key_rows_cells(rec.cells)
        tds = ['<td class="%s">%s</td>' % (_cell_td_class(cells.get(col), "cell-added"), _cell_html(cells.get(col))) for col in cols]
        body.append('<tr class="row-added"><th class="rowno">+%d</th>%s</tr>' % (row, "".join(tds)))

    if removed_shown:
        if modified_shown or added_shown:
            body.append('<tr class="sep"><td colspan="%d">Removed rows (present only in the old file)</td></tr>' % (len(cols) + 1))
        for kind, row, payload in removed_shown:
            rec = payload["record"]
            cells = _key_rows_cells(rec.cells)
            tds = ['<td class="%s">%s</td>' % (_cell_td_class(cells.get(col), "cell-removed"), _cell_html(cells.get(col))) for col in cols]
            body.append('<tr class="row-removed"><th class="rowno">−%d</th>%s</tr>' % (row, "".join(tds)))

    html_table = (
        '<div class="table-wrap"><table class="grid"><thead>%s</thead><tbody>%s</tbody></table></div>'
        % (_column_headers(cols, sheet.header, sheet.old_header), "".join(body))
    )
    return html_table, truncated


def _render_positional_table(sheet: SheetDiff, context: int = 1) -> Tuple[str, bool]:
    old_sheet = sheet.old_sheet
    new_sheet = sheet.new_sheet
    old_max_row = old_sheet.max_row if old_sheet else 0
    new_max_row = new_sheet.max_row if new_sheet else 0
    max_row = max(old_max_row, new_max_row)
    old_max_col = old_sheet.max_col if old_sheet else 0
    new_max_col = new_sheet.max_col if new_sheet else 0
    used_cols = max(old_max_col, new_max_col)

    changes_by_row: Dict[int, Dict[int, CellChange]] = {}
    for change in sheet.cells:
        changes_by_row.setdefault(change.row, {})[change.col] = change
    affected_rows = sorted(changes_by_row)
    changed_cols = [c.col for c in sheet.cells]

    if used_cols <= 14:
        cols = list(range(1, used_cols + 1))
    else:
        lo = max(1, min(changed_cols) - context) if changed_cols else 1
        hi = min(used_cols, max(changed_cols) + context) if changed_cols else min(used_cols, 14)
        cols = list(range(lo, hi + 1))

    visible: Set[int] = set()
    for row in affected_rows:
        for r in range(max(1, row - context), min(max_row, row + context) + 1):
            visible.add(r)
    visible_rows = sorted(visible)
    truncated = len(visible_rows) > _MAX_TABLE_ROWS
    visible_rows = visible_rows[:_MAX_TABLE_ROWS]

    body: List[str] = []
    prev_row: Optional[int] = None
    for row in visible_rows:
        if prev_row is not None and row > prev_row + 1:
            body.append('<tr class="gap"><td colspan="%d">⋯</td></tr>' % (len(cols) + 1))
        prev_row = row
        row_changes = changes_by_row.get(row, {})
        new_cells = {}
        old_cells = {}
        if new_sheet is not None:
            for col in cols:
                new_cells[col] = new_sheet.cells.get((row, col))
        if old_sheet is not None:
            for col in cols:
                old_cells[col] = old_sheet.cells.get((row, col))
        tds: List[str] = []
        for col in cols:
            change = row_changes.get(col)
            if change is None:
                cell = new_cells.get(col) if new_sheet is not None else old_cells.get(col)
                tds.append('<td class="%s">%s</td>' % (_cell_td_class(cell), _cell_html(cell)))
            elif change.kind == "modified":
                tds.append(
                    '<td class="cell changed cell-modified"><span class="val-new">%s</span>'
                    '<span class="val-old">%s</span></td>' % (_cell_html(change.new), _cell_html(change.old))
                )
            elif change.kind == "added":
                tds.append('<td class="cell changed cell-added">%s</td>' % _cell_html(change.new))
            else:
                tds.append('<td class="cell changed cell-removed">%s</td>' % _cell_html(change.old))
        row_class = ' class="row-modified"' if row_changes else ""
        body.append('<tr%s><th class="rowno">%d</th>%s</tr>' % (row_class, row, "".join(tds)))

    html_table = (
        '<div class="table-wrap"><table class="grid"><thead>%s</thead><tbody>%s</tbody></table></div>'
        % (_column_headers(cols, {}, {}), "".join(body))
    )
    return html_table, truncated


def _render_sheet_preview(sheet: Sheet) -> Tuple[str, bool]:
    rows: Dict[int, Dict[int, Cell]] = {}
    for (row, col), cell in sheet.cells.items():
        rows.setdefault(row, {})[col] = cell
    row_ids = sorted(rows)
    col_ids = sorted({col for r in rows.values() for col in r})
    truncated = len(row_ids) > _PREVIEW_ROWS or len(col_ids) > _PREVIEW_COLS
    row_ids = row_ids[:_PREVIEW_ROWS]
    col_ids = col_ids[:_PREVIEW_COLS]
    body: List[str] = []
    for row in row_ids:
        cells = rows[row]
        tds = ['<td class="%s">%s</td>' % (_cell_td_class(cells.get(col)), _cell_html(cells.get(col))) for col in col_ids]
        body.append('<tr><th class="rowno">%d</th>%s</tr>' % (row, "".join(tds)))
    html_table = (
        '<div class="table-wrap"><table class="grid"><thead>%s</thead><tbody>%s</tbody></table></div>'
        % (_column_headers(col_ids, {}, {}), "".join(body))
    )
    return html_table, truncated


def _render_sheet_section(sheet: SheetDiff, index: int) -> str:
    parts: List[str] = []
    badge = '<span class="badge %s">%s</span>' % (sheet.status, _esc(sheet.status))
    meta = _sheet_meta(sheet)
    parts.append('<section class="sheet" id="sheet-%d">' % index)
    parts.append(
        '<div class="sheet-head"><div class="sheet-title"><h2>%s</h2>%s</div><p class="meta">%s</p></div>'
        % (_esc(sheet.name), badge, meta)
    )
    if sheet.status == "added" and sheet.new_sheet is not None:
        table, truncated = _render_sheet_preview(sheet.new_sheet)
        parts.append(table)
        if truncated:
            parts.append('<p class="note">Preview limited to the first %d rows and %d columns. Use <code>--format json</code> for the complete cell list.</p>' % (_PREVIEW_ROWS, _PREVIEW_COLS))
    elif sheet.status == "removed" and sheet.old_sheet is not None:
        table, truncated = _render_sheet_preview(sheet.old_sheet)
        parts.append(table)
        if truncated:
            parts.append('<p class="note">Preview limited to the first %d rows and %d columns.</p>' % (_PREVIEW_ROWS, _PREVIEW_COLS))
    elif sheet.status == "renamed":
        parts.append('<p class="note">The sheet was renamed and its contents are unchanged.</p>')
    elif sheet.alignment == "key":
        table, truncated = _render_key_table(sheet)
        parts.append(table)
        if truncated:
            parts.append('<p class="note">Showing the first %d changed rows. Use <code>--format json</code> for the complete diff.</p>' % _MAX_TABLE_ROWS)
    else:
        table, truncated = _render_positional_table(sheet)
        parts.append(table)
        if truncated:
            parts.append('<p class="note">Showing the first %d rows around changes. Use <code>--format json</code> for the complete diff.</p>' % _MAX_TABLE_ROWS)
    parts.append("</section>")
    return "".join(parts)


def render_html(result: WorkbookDiff) -> str:
    """Render *result* as a single self-contained HTML document."""
    s = result.summary
    out: List[str] = []
    out.append("<!DOCTYPE html>")
    out.append('<html lang="en">')
    out.append("<head>")
    out.append('<meta charset="utf-8">')
    out.append('<meta name="viewport" content="width=device-width, initial-scale=1">')
    out.append('<meta name="generator" content="sheetdiff">')
    out.append("<title>sheetdiff report: %s → %s</title>" % (_esc(result.old_path), _esc(result.new_path)))
    out.append("<style>%s</style>" % _CSS)
    out.append("</head>")
    out.append("<body>")

    # --- hero ---
    out.append('<header class="hero"><div class="hero-inner">')
    out.append(
        '<div class="topline"><div class="brand"><span class="logo">Δ</span>sheetdiff <span>/ report</span></div>'
        '<div class="topnote">Semantic Excel diff · self-contained HTML</div></div>'
    )
    out.append(
        '<h1 class="files"><code>%s</code><span class="arrow">→</span><code>%s</code></h1>'
        % (_esc(result.old_path), _esc(result.new_path))
    )
    if result.identical:
        verdict = '<span class="dot ok"></span> No differences — the workbooks are identical (%s compared).' % _plural(s.get("sheets_total", len(result.sheets)), "sheet")
    else:
        verdict = '<span class="dot warn"></span> Differences found in %d of %s.' % (
            s.get("sheets_changed", 0),
            _plural(s.get("sheets_total", len(result.sheets)), "sheet"),
        )
    out.append('<p class="verdict">%s</p>' % verdict)

    stat_defs = [
        ("cells_modified", "cells modified", True),
        ("cells_added", "cells added", False),
        ("cells_removed", "cells removed", False),
        ("formula_changes", "formulas changed", False),
        ("rows_added", "rows added", False),
        ("rows_removed", "rows removed", False),
    ]
    out.append('<div class="stats">')
    for key, label, always_hot in stat_defs:
        value = s.get(key, 0)
        classes = ["stat"]
        if value == 0:
            classes.append("zero")
        elif always_hot or key in ("cells_added", "cells_removed", "rows_added", "rows_removed", "formula_changes"):
            classes.append("hot")
        out.append('<div class="%s"><span class="num">%d</span><span class="lbl">%s</span></div>' % (" ".join(classes), value, label))
    out.append("</div>")
    out.append("</div></header>")

    # --- main ---
    out.append("<main>")
    changed_sheets = [sd for sd in result.sheets if sd.changed]
    unchanged_sheets = [sd for sd in result.sheets if not sd.changed]

    out.append('<div class="legend">')
    out.append('<span><i class="sw mod"></i>modified</span>')
    out.append('<span><i class="sw add"></i>added</span>')
    out.append('<span><i class="sw del"></i>removed</span>')
    out.append('<span><i class="sw fx"></i>formula</span>')
    if changed_sheets:
        out.append('<span class="spacer"></span><nav class="nav">')
        for i, sd in enumerate(changed_sheets, start=1):
            count = len(sd.cells) + len(sd.rows_added) + len(sd.rows_removed)
            label = str(count) if count else ("renamed" if sd.status == "renamed" else "0")
            out.append('<a href="#sheet-%d">%s<span class="cnt">%s</span></a>' % (i, _esc(sd.name), label))
        out.append("</nav>")
    out.append("</div>")

    if result.identical:
        out.append(
            '<div class="empty-state"><strong>No differences</strong>'
            "Every sheet in both workbooks has the same values and formulas.</div>"
        )
    for i, sd in enumerate(changed_sheets, start=1):
        out.append(_render_sheet_section(sd, i))

    if unchanged_sheets:
        out.append('<details class="unchanged"><summary>%s</summary><div class="chips">' % _plural(len(unchanged_sheets), "unchanged sheet"))
        for sd in unchanged_sheets:
            out.append("<span>%s</span>" % _esc(sd.name))
        out.append("</div></details>")
    out.append("</main>")
    out.append("<footer>Generated by <code>sheetdiff</code> — zero-dependency semantic diff for Excel workbooks. Formatting-only changes are ignored by design.</footer>")
    out.append("</body>")
    out.append("</html>")
    return "\n".join(out) + "\n"
