"""Canonical text form of a workbook, used as a ``git diff`` textconv driver.

Each non-empty cell becomes one deterministic line ``REF: value`` grouped by
sheet, so git's line-based diff shows exactly which cells were added, removed
or edited.  Formula cells are printed as their formula (cached results are
skipped) and array-formula spill cells are omitted because they are derived
from the master formula.
"""

from __future__ import annotations

import json
from typing import List

from .xlsx import Cell, Workbook, cell_ref


def _line(cell: Cell) -> str:
    if cell.formula is not None:
        return "=" + cell.formula
    if cell.kind == "text":
        return json.dumps(cell.value, ensure_ascii=False)
    if cell.kind == "bool":
        return "TRUE" if cell.value else "FALSE"
    if cell.kind == "number":
        return cell.display
    if cell.kind == "error":
        return str(cell.value)
    return cell.display


def render_textconv(workbook: Workbook) -> str:
    """Return a stable, line-oriented text representation of *workbook*."""
    lines: List[str] = []
    for sheet in workbook.sheets:
        if lines:
            lines.append("")
        lines.append("[%s]" % sheet.name)
        for (row, col) in sorted(sheet.cells):
            cell = sheet.cells[(row, col)]
            if cell.kind == "derived":
                continue
            if cell.formula is None and cell.kind == "empty":
                continue
            lines.append("%s: %s" % (cell_ref(row, col), _line(cell)))
    return "\n".join(lines) + "\n"
