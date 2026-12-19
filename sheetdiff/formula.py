"""A1-style formula helpers.

Excel stores most formulas verbatim, but formulas shared by several cells
(``<f t="shared" si="0"/>``) only carry the full text on a single master cell.
The other cells reference the master by index and expect the reader to shift
relative references by the cell offset.  :func:`translate_formula` does that
shift while leaving string literals, sheet names and function names alone.
"""

from __future__ import annotations

import re

# A cell reference is 1-3 letters, an optional "$", and digits.  The
# look-arounds reject things that merely look like references:
#   LOG10(      -> function call
#   Sheet1!A1   -> the "Sheet1" part is followed by "!"
#   Table1[...] -> structured reference
#   Q1_total    -> defined name (identifier continues with "_")
_CELL_REF_RE = re.compile(
    r"(?<![A-Za-z0-9_.$])(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?![A-Za-z0-9_(!\[])"
)
_STRING_LITERAL_RE = re.compile(r'("(?:[^"]|"")*"|\[[^\]]*\])')

_MAX_ROW = 1048576
_MAX_COL = 16384


def letters_to_col(letters: str) -> int:
    """Convert column letters (``A`` -> 1, ``Z`` -> 26, ``AA`` -> 27)."""
    if not letters or not letters.isalpha():
        raise ValueError("invalid column letters: %r" % (letters,))
    col = 0
    for ch in letters.upper():
        col = col * 26 + (ord(ch) - 64)
    if col > _MAX_COL:
        raise ValueError("column out of range: %r" % (letters,))
    return col


def col_to_letters(col: int) -> str:
    """Convert a 1-based column index to letters (1 -> ``A``)."""
    if col < 1:
        raise ValueError("column index must be >= 1")
    out = []
    while col:
        col, rem = divmod(col - 1, 26)
        out.append(chr(65 + rem))
    return "".join(reversed(out))


def _shift(match: "re.Match[str]", dr: int, dc: int) -> str:
    col_abs, letters, row_abs, digits = match.groups()
    try:
        col = letters_to_col(letters)
    except ValueError:
        # Not a valid column (e.g. "ZZZ1" is a defined name, not a cell).
        return match.group(0)
    row = int(digits)
    if not col_abs:
        col += dc
    if not row_abs:
        row += dr
    if col < 1 or col > _MAX_COL or row < 1 or row > _MAX_ROW:
        return "#REF!"
    return "%s%s%s%d" % (col_abs, col_to_letters(col), row_abs, row)


def translate_formula(formula: str, dr: int, dc: int) -> str:
    """Shift relative references in *formula* by ``dr`` rows and ``dc`` columns.

    String literals are preserved verbatim.  References that would move off
    the sheet become ``#REF!``, matching Excel's own behaviour.
    """
    if dr == 0 and dc == 0:
        return formula
    parts = _STRING_LITERAL_RE.split(formula)
    # re.split with a capturing group yields [code, protected, code, ...] where
    # protected segments are string literals and structured-reference brackets.
    for i in range(0, len(parts), 2):
        parts[i] = _CELL_REF_RE.sub(lambda m: _shift(m, dr, dc), parts[i])
    return "".join(parts)


def _to_r1c1(match: "re.Match[str]", row: int, col: int) -> str:
    col_abs, letters, row_abs, digits = match.groups()
    try:
        ref_col = letters_to_col(letters)
    except ValueError:
        return match.group(0)
    ref_row = int(digits)
    row_part = "R%d" % ref_row if row_abs else "R[%d]" % (ref_row - row)
    col_part = "C%d" % ref_col if col_abs else "C[%d]" % (ref_col - col)
    return row_part + col_part


def formula_to_r1c1(formula: str, row: int, col: int) -> str:
    """Return a canonical, position-independent form of *formula*.

    ``=D5*E5`` evaluated at row 5 becomes ``=R[0]C[-2]*R[0]C[-1]``, the same
    canonical text as ``=D6*E6`` evaluated at row 6.  Two formulas that only
    differ because their row moved (or in letter case) therefore compare
    equal, while any real change to the referenced cells still differs.
    String literals and structured-reference brackets are kept verbatim.
    """
    parts = _STRING_LITERAL_RE.split(formula)
    for i in range(0, len(parts), 2):
        shifted = _CELL_REF_RE.sub(lambda m: _to_r1c1(m, row, col), parts[i])
        parts[i] = shifted.upper()
    return "".join(parts)
