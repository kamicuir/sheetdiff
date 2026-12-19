"""Minimal, dependency-free reader for SpreadsheetML workbooks (.xlsx/.xlsm).

Only what a semantic diff needs is extracted: sheet metadata and the cells
that carry a value or a formula.  Formatting, column widths, comments,
merged ranges and drawings are ignored on purpose.

The parser is namespace-tolerant (it matches local tag names), streams sheet
XML with ``iterparse`` so large sheets do not have to fit in memory as a DOM,
and understands the parts of OOXML that change what a cell *means*:

* shared strings, inline strings and rich-text runs (phonetic runs excluded)
* number formats, including the 1900 and 1904 date systems
* shared formulas (expanded by shifting relative references)
* array / dynamic-array spill ranges (derived cells are not compared by value)
"""

from __future__ import annotations

import datetime as _dt
import os
import posixpath
import re
import zipfile
import xml.etree.ElementTree as ET
from dataclasses import dataclass, replace
from typing import Dict, Iterable, List, Optional, Tuple

from .formula import col_to_letters, letters_to_col, translate_formula


class XlsxError(Exception):
    """Raised when a file cannot be read as an unencrypted SpreadsheetML workbook."""


@dataclass(frozen=True)
class Cell:
    """A non-empty cell.

    ``kind`` is one of ``number``, ``text``, ``bool``, ``error``, ``empty``
    (a formula cell without a cached value) or ``derived`` (a cell that is
    just the spill result of an array formula).  ``display`` is the
    human-readable rendering of the stored value (dates are formatted, a
    formula's cached value is shown when present).
    """

    kind: str
    value: object = None
    formula: Optional[str] = None
    display: str = ""


@dataclass
class Sheet:
    name: str
    sheet_id: str
    cells: Dict[Tuple[int, int], Cell]

    @property
    def max_row(self) -> int:
        return max((r for r, _ in self.cells), default=0)

    @property
    def max_col(self) -> int:
        return max((c for _, c in self.cells), default=0)


@dataclass
class Workbook:
    path: str
    date1904: bool
    sheets: List[Sheet]


# ---------------------------------------------------------------------------
# Column / reference helpers
# ---------------------------------------------------------------------------

_REF_RE = re.compile(r"^([A-Za-z]{1,3})(\d+)$")


def parse_ref(ref: str) -> Tuple[int, int]:
    """Parse ``"B12"`` into ``(row=12, col=2)``."""
    m = _REF_RE.match(ref.strip())
    if not m:
        raise XlsxError("invalid cell reference: %r" % (ref,))
    row = int(m.group(2))
    if row < 1:
        raise XlsxError("invalid cell reference: %r" % (ref,))
    return row, letters_to_col(m.group(1))


def cell_ref(row: int, col: int) -> str:
    return "%s%d" % (col_to_letters(col), row)


# ---------------------------------------------------------------------------
# Number / date formatting
# ---------------------------------------------------------------------------

# Built-in number format ids that Excel treats as dates or times.
_BUILTIN_DATE_IDS = frozenset(
    {14, 15, 16, 17, 22, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 50, 51, 52, 53, 54, 55, 56, 57, 58}
)
_BUILTIN_TIME_IDS = frozenset({18, 19, 20, 21, 45, 46, 47})

_QUOTED_RE = re.compile(r'"[^"]*"')
_ESCAPED_RE = re.compile(r"\\.")
_SKIP_WIDTH_RE = re.compile(r"[_*].")
_ELAPSED_RE = re.compile(r"\[[hHmMsS]+\]")
_BRACKET_RE = re.compile(r"\[[^\]]*\]")


def _classify_format_code(code: str) -> str:
    """Return ``"date"``, ``"time"``, ``"elapsed"`` or ``""`` for a format code."""
    s = _QUOTED_RE.sub("", code)
    s = _ESCAPED_RE.sub("", s)
    s = _SKIP_WIDTH_RE.sub("", s)
    if _ELAPSED_RE.search(s):
        return "elapsed"
    s = _BRACKET_RE.sub("", s).lower()
    if "general" in s:
        return ""
    has_date = "y" in s or "d" in s
    has_time = "h" in s or "s" in s
    if has_time and not has_date:
        return "time"
    if has_date or has_time or "m" in s:
        return "date"
    return ""


def _display_number(value: object) -> str:
    if isinstance(value, int):
        return str(value)
    return format(float(value), ".15g")


def _format_serial_date(serial: float, date1904: bool, mode: str) -> str:
    """Render an Excel serial date as ISO-like text.

    ``mode`` is ``"date"`` (date, plus time when the value has a fraction),
    ``"time"`` (time of day only) or ``"elapsed"`` (``[h]:mm:ss`` style).
    """
    if serial < 0 or serial >= 2958466:  # outside Excel's 0000-01-01 .. 9999-12-31 range
        return _display_number(serial)
    total_seconds = int(round(float(serial) * 86400))
    if mode == "elapsed":
        hours, rem = divmod(total_seconds, 3600)
        return "%d:%02d:%02d" % (hours, rem // 60, rem % 60)
    if date1904:
        base = _dt.datetime(1904, 1, 1)
        fake_leap_day = False
    elif serial < 60:
        base = _dt.datetime(1899, 12, 31)
        fake_leap_day = False
    elif serial < 61:
        base = _dt.datetime(1899, 12, 30)
        fake_leap_day = True
    else:
        base = _dt.datetime(1899, 12, 30)
        fake_leap_day = False

    days, rem = divmod(total_seconds, 86400)
    if fake_leap_day:
        date_part = "1900-02-29"
    else:
        date_part = (base + _dt.timedelta(days=days)).strftime("%Y-%m-%d")
    time_part = "%02d:%02d:%02d" % (rem // 3600, (rem % 3600) // 60, rem % 60)
    if mode == "time":
        return time_part
    if rem == 0:
        return date_part
    return "%s %s" % (date_part, time_part)


def _parse_number(text: str) -> Optional[object]:
    t = text.strip()
    if not t:
        return None
    try:
        if re.fullmatch(r"[+-]?\d+", t):
            return int(t)
        value = float(t)
    except ValueError:
        return None
    if value != value or value in (float("inf"), float("-inf")):
        return None
    if value.is_integer() and abs(value) < 2**53:
        return int(value)
    return value


# ---------------------------------------------------------------------------
# Archive / XML helpers
# ---------------------------------------------------------------------------


class _Package:
    """Thin wrapper over a ZipFile that normalises member names."""

    def __init__(self, zf: zipfile.ZipFile) -> None:
        self._zf = zf
        self._names: Dict[str, str] = {}
        for raw in zf.namelist():
            norm = raw.replace("\\", "/")
            if not norm.endswith("/"):
                self._names[norm] = raw

    def has(self, name: str) -> bool:
        return name in self._names

    def read(self, name: str) -> bytes:
        return self._zf.read(self._names[name])

    def open(self, name: str):
        return self._zf.open(self._names[name])


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _children(elem: ET.Element, name: str) -> Iterable[ET.Element]:
    for child in elem:
        if _local(child.tag) == name:
            yield child


def _first(elem: ET.Element, name: str) -> Optional[ET.Element]:
    for child in elem:
        if _local(child.tag) == name:
            return child
    return None


def _attr_local(elem: ET.Element, name: str) -> Optional[str]:
    if name in elem.attrib:
        return elem.attrib[name]
    for key, value in elem.attrib.items():
        if _local(key) == name:
            return value
    return None


def _rich_text(elem: ET.Element) -> str:
    """Concatenate visible text of a ``<si>`` or ``<is>`` element.

    Plain ``<t>`` children and rich-text runs ``<r><t>`` are included;
    phonetic guide runs ``<rPh>`` are not part of the cell value.
    """
    parts: List[str] = []
    for child in elem:
        tag = _local(child.tag)
        if tag == "t":
            parts.append(child.text or "")
        elif tag == "r":
            t = _first(child, "t")
            if t is not None:
                parts.append(t.text or "")
    return "".join(parts)


# ---------------------------------------------------------------------------
# Styles
# ---------------------------------------------------------------------------


@dataclass
class _Styles:
    # Per cellXfs entry: "" (plain), "date" or "time".
    xf_modes: List[str]

    def mode_for(self, style_index: int) -> str:
        if 0 <= style_index < len(self.xf_modes):
            return self.xf_modes[style_index]
        return ""


def _load_styles(pkg: _Package, path: Optional[str]) -> _Styles:
    if not path:
        return _Styles([])
    try:
        root = ET.fromstring(pkg.read(path))
    except ET.ParseError as exc:
        raise XlsxError("malformed styles XML: %s" % exc) from exc

    custom: Dict[int, str] = {}
    num_fmts = _first(root, "numFmts")
    if num_fmts is not None:
        for nf in _children(num_fmts, "numFmt"):
            try:
                fmt_id = int(_attr_local(nf, "numFmtId") or "")
            except ValueError:
                continue
            custom[fmt_id] = _attr_local(nf, "formatCode") or ""

    modes: List[str] = []
    cell_xfs = _first(root, "cellXfs")
    if cell_xfs is not None:
        for xf in _children(cell_xfs, "xf"):
            try:
                fmt_id = int(_attr_local(xf, "numFmtId") or "0")
            except ValueError:
                fmt_id = 0
            if fmt_id in _BUILTIN_DATE_IDS:
                modes.append("date")
            elif fmt_id == 46:  # built-in "[h]:mm:ss"
                modes.append("elapsed")
            elif fmt_id in _BUILTIN_TIME_IDS:
                modes.append("time")
            elif fmt_id in custom:
                modes.append(_classify_format_code(custom[fmt_id]))
            else:
                modes.append("")
    return _Styles(modes)


# ---------------------------------------------------------------------------
# Package structure
# ---------------------------------------------------------------------------


def _resolve_target(base_dir: str, target: str) -> str:
    target = target.replace("\\", "/")
    if target.startswith("/"):
        return posixpath.normpath(target.lstrip("/"))
    return posixpath.normpath(posixpath.join(base_dir, target))


def _rels_path_for(part: str) -> str:
    return posixpath.join(posixpath.dirname(part), "_rels", posixpath.basename(part) + ".rels")


def _read_rels(pkg: _Package, rels_path: str, base_dir: str) -> Dict[str, Tuple[str, str]]:
    """Return ``rId -> (type, resolved target)`` for a ``.rels`` part."""
    if not pkg.has(rels_path):
        return {}
    try:
        root = ET.fromstring(pkg.read(rels_path))
    except ET.ParseError as exc:
        raise XlsxError("malformed relationships XML (%s): %s" % (rels_path, exc)) from exc
    rels: Dict[str, Tuple[str, str]] = {}
    for rel in root:
        if _local(rel.tag) != "Relationship":
            continue
        rid = rel.get("Id")
        target = rel.get("Target")
        if not rid or not target or rel.get("TargetMode") == "External":
            continue
        rels[rid] = (rel.get("Type", ""), _resolve_target(base_dir, target))
    return rels


def _find_workbook_part(pkg: _Package) -> str:
    if pkg.has("_rels/.rels"):
        try:
            root = ET.fromstring(pkg.read("_rels/.rels"))
        except ET.ParseError:
            root = None
        if root is not None:
            for rel in root:
                if _local(rel.tag) != "Relationship":
                    continue
                if rel.get("Type", "").endswith("/officeDocument") and rel.get("Target"):
                    target = _resolve_target("", rel.get("Target", ""))
                    if pkg.has(target):
                        return target
    if pkg.has("xl/workbook.xml"):
        return "xl/workbook.xml"
    raise XlsxError("no workbook part found (is this really an .xlsx file?)")


# ---------------------------------------------------------------------------
# Shared strings
# ---------------------------------------------------------------------------


def _load_shared_strings(pkg: _Package, path: Optional[str]) -> List[str]:
    if not path or not pkg.has(path):
        return []
    strings: List[str] = []
    try:
        with pkg.open(path) as fh:
            for _, elem in ET.iterparse(fh, events=("end",)):
                if _local(elem.tag) == "si":
                    strings.append(_rich_text(elem))
                    elem.clear()
    except ET.ParseError as exc:
        raise XlsxError("malformed shared strings XML: %s" % exc) from exc
    return strings


# ---------------------------------------------------------------------------
# Worksheet parsing
# ---------------------------------------------------------------------------


def _value_display(kind: str, value: object) -> str:
    if kind == "number":
        return _display_number(value)
    if kind == "bool":
        return "TRUE" if value else "FALSE"
    if kind in ("text", "error"):
        return str(value)
    return ""


def _parse_sheet(
    pkg: _Package,
    part: str,
    name: str,
    sheet_id: str,
    styles: _Styles,
    shared: List[str],
    date1904: bool,
) -> Sheet:
    cells: Dict[Tuple[int, int], Cell] = {}
    shared_masters: Dict[str, Tuple[int, int, str]] = {}
    shared_pending: List[Tuple[Tuple[int, int], str]] = []
    array_ranges: List[Tuple[int, int, int, int, Tuple[int, int]]] = []

    cur_row = 0
    cur_col = 0
    try:
        with pkg.open(part) as fh:
            for event, elem in ET.iterparse(fh, events=("start", "end")):
                tag = _local(elem.tag)
                if event == "start":
                    if tag == "row":
                        r_attr = elem.get("r")
                        try:
                            cur_row = int(r_attr) if r_attr else cur_row + 1
                        except ValueError:
                            cur_row += 1
                        cur_col = 0
                    continue

                # --- end events ---
                if tag == "row":
                    elem.clear()
                    continue
                if tag != "c":
                    continue

                ref = elem.get("r")
                if ref:
                    row, col = parse_ref(ref)
                else:
                    row, col = cur_row or 1, cur_col + 1
                cur_col = col
                cur_row = row

                cell_type = elem.get("t", "n")
                try:
                    style_index = int(elem.get("s", "0") or 0)
                except ValueError:
                    style_index = 0

                f_elem = _first(elem, "f")
                v_elem = _first(elem, "v")
                is_elem = _first(elem, "is")

                formula: Optional[str] = None
                if f_elem is not None:
                    f_type = f_elem.get("t")
                    f_text = (f_elem.text or "").strip()
                    if f_type == "shared":
                        si = f_elem.get("si")
                        if f_text and si is not None:
                            formula = f_text
                            shared_masters[si] = (row, col, f_text)
                        elif si is not None:
                            shared_pending.append(((row, col), si))
                            formula = ""  # resolved after the sheet is parsed
                    elif f_type == "dataTable":
                        formula = None  # what-if table; compare cached values only
                    else:
                        if f_type == "array" and f_elem.get("ref"):
                            try:
                                parts = f_elem.get("ref", "").split(":")
                                r1, c1 = parse_ref(parts[0])
                                r2, c2 = parse_ref(parts[-1])
                                array_ranges.append((r1, c1, r2, c2, (row, col)))
                            except XlsxError:
                                pass
                        formula = f_text if f_text else None

                kind = "empty"
                value: object = None
                if cell_type == "s":
                    if v_elem is not None and v_elem.text:
                        try:
                            idx = int(v_elem.text.strip())
                        except ValueError:
                            idx = -1
                        if 0 <= idx < len(shared):
                            text = shared[idx]
                            if text != "":
                                kind, value = "text", text
                elif cell_type == "inlineStr":
                    if is_elem is not None:
                        text = _rich_text(is_elem)
                        if text != "":
                            kind, value = "text", text
                elif cell_type == "str":
                    text = v_elem.text if v_elem is not None and v_elem.text else ""
                    if text != "":
                        kind, value = "text", text
                elif cell_type == "b":
                    if v_elem is not None and v_elem.text is not None:
                        kind, value = "bool", v_elem.text.strip() in ("1", "true", "TRUE")
                elif cell_type == "e":
                    if v_elem is not None and v_elem.text:
                        kind, value = "error", v_elem.text.strip()
                elif cell_type == "d":
                    if v_elem is not None and v_elem.text:
                        kind, value = "text", v_elem.text.strip()
                else:
                    if v_elem is not None and v_elem.text:
                        num = _parse_number(v_elem.text)
                        if num is not None:
                            kind, value = "number", num

                if formula is None and kind == "empty":
                    elem.clear()
                    continue

                mode = styles.mode_for(style_index)
                if kind == "number" and mode in ("date", "time", "elapsed"):
                    display = _format_serial_date(float(value), date1904, mode)
                else:
                    display = _value_display(kind, value)

                cells[(row, col)] = Cell(kind=kind, value=value, formula=formula, display=display)
                elem.clear()
    except ET.ParseError as exc:
        raise XlsxError("malformed worksheet XML (%s): %s" % (part, exc)) from exc
    except KeyError as exc:
        raise XlsxError("worksheet part missing from archive: %s" % (part,)) from exc

    # Resolve shared formulas by shifting the master formula.
    for (row, col), si in shared_pending:
        master = shared_masters.get(si)
        cell = cells.get((row, col))
        if master is None:
            if cell is not None:
                cells[(row, col)] = replace(cell, formula=None)
            continue
        m_row, m_col, m_text = master
        shifted = translate_formula(m_text, row - m_row, col - m_col)
        if cell is not None:
            cells[(row, col)] = replace(cell, formula=shifted)
        else:
            cells[(row, col)] = Cell(kind="empty", value=None, formula=shifted, display="")

    # Cells inside an array formula's range are derived from the master
    # formula; their cached values are not compared.
    for r1, c1, r2, c2, master_pos in array_ranges:
        for pos in list(cells.keys()):
            r, c = pos
            if pos == master_pos or not (r1 <= r <= r2 and c1 <= c <= c2):
                continue
            cell = cells[pos]
            if cell.kind != "derived":
                cells[pos] = Cell(kind="derived", value=None, formula=None, display=cell.display)

    return Sheet(name=name, sheet_id=sheet_id, cells=cells)


# ---------------------------------------------------------------------------
# Public loader
# ---------------------------------------------------------------------------


def load_workbook(path: str) -> Workbook:
    """Load an ``.xlsx`` / ``.xlsm`` workbook from *path*."""
    if os.path.isdir(path):
        raise XlsxError("not a file: %s" % path)
    try:
        zf = zipfile.ZipFile(path)
    except FileNotFoundError as exc:
        raise XlsxError("file not found: %s" % path) from exc
    except IsADirectoryError as exc:
        raise XlsxError("not a file: %s" % path) from exc
    except PermissionError as exc:
        raise XlsxError("permission denied: %s" % path) from exc
    except zipfile.BadZipFile as exc:
        try:
            with open(path, "rb") as fh:
                head = fh.read(8)
        except OSError:
            head = b""
        if head.startswith(b"\xd0\xcf\x11\xe0"):
            raise XlsxError(
                "%s is an encrypted workbook or a legacy .xls file; "
                "only unencrypted .xlsx/.xlsm files are supported" % path
            ) from exc
        raise XlsxError("not a valid .xlsx file (not a zip archive): %s" % path) from exc

    with zf:
        pkg = _Package(zf)
        if not pkg._names:
            raise XlsxError("empty archive: %s" % path)

        wb_part = _find_workbook_part(pkg)
        wb_dir = posixpath.dirname(wb_part)
        wb_rels = _read_rels(pkg, _rels_path_for(wb_part), wb_dir)

        try:
            wb_root = ET.fromstring(pkg.read(wb_part))
        except ET.ParseError as exc:
            raise XlsxError("malformed workbook XML: %s" % exc) from exc

        date1904 = False
        wb_pr = _first(wb_root, "workbookPr")
        if wb_pr is not None:
            date1904 = (_attr_local(wb_pr, "date1904") or "").lower() in ("1", "true")

        # Shared strings and styles: locate through the workbook relationships
        # first, falling back to the conventional part names.
        shared_path: Optional[str] = None
        styles_path: Optional[str] = None
        for _, (rel_type, target) in wb_rels.items():
            if rel_type.endswith("/sharedStrings"):
                shared_path = target
            elif rel_type.endswith("/styles"):
                styles_path = target
        if shared_path is None:
            shared_path = posixpath.join(wb_dir, "sharedStrings.xml")
        if styles_path is None:
            styles_path = posixpath.join(wb_dir, "styles.xml")
        if not pkg.has(shared_path):
            shared_path = None
        if not pkg.has(styles_path):
            styles_path = None

        shared = _load_shared_strings(pkg, shared_path)
        styles = _load_styles(pkg, styles_path)

        sheets: List[Sheet] = []
        sheets_elem = _first(wb_root, "sheets")
        if sheets_elem is not None:
            for index, sheet_elem in enumerate(_children(sheets_elem, "sheet"), start=1):
                name = sheet_elem.get("name") or "Sheet%d" % index
                sheet_id = sheet_elem.get("sheetId") or str(index)
                rid = _attr_local(sheet_elem, "id")
                if not rid or rid not in wb_rels:
                    raise XlsxError("worksheet relationship missing for sheet %r" % name)
                target = wb_rels[rid][1]
                if not pkg.has(target):
                    raise XlsxError("worksheet part missing for sheet %r: %s" % (name, target))
                sheets.append(_parse_sheet(pkg, target, name, sheet_id, styles, shared, date1904))

        if not sheets:
            raise XlsxError("workbook contains no sheets: %s" % path)
        return Workbook(path=path, date1904=date1904, sheets=sheets)
