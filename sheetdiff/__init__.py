"""A small, dependency-free semantic diff for Excel (.xlsx / .xlsm) workbooks.

Public API::

    from sheetdiff import load_workbook, diff_workbooks

    wb_old = load_workbook("before.xlsx")
    wb_new = load_workbook("after.xlsx")
    result = diff_workbooks(wb_old, wb_new)
    print(result.identical)
"""

from .diff import CellChange, RowRecord, SheetDiff, WorkbookDiff, diff_workbooks
from .xlsx import Cell, Sheet, Workbook, XlsxError, col_to_letters, letters_to_col, load_workbook

__version__ = "0.1.0"

__all__ = [
    "Cell",
    "CellChange",
    "RowRecord",
    "Sheet",
    "SheetDiff",
    "Workbook",
    "WorkbookDiff",
    "XlsxError",
    "col_to_letters",
    "diff_workbooks",
    "letters_to_col",
    "load_workbook",
    "__version__",
]
