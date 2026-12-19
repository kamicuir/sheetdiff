"""Tiny OOXML workbook writer used to build test fixtures without dependencies.

It is intentionally independent from the reader under test: XML is assembled
from string templates that mirror what Excel itself writes.
"""

from __future__ import annotations

import re
import zipfile
from dataclasses import dataclass
from typing import Dict, List, Optional, Tuple, Union
from xml.sax.saxutils import escape as _xml_escape

_NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"

_REF_RE = re.compile(r"^([A-Za-z]{1,3})(\d+)$")


def _col_to_letters(col: int) -> str:
    out = []
    while col:
        col, rem = divmod(col - 1, 26)
        out.append(chr(65 + rem))
    return "".join(reversed(out))


def _parse_ref(ref: str) -> Tuple[int, int]:
    m = _REF_RE.match(ref)
    if not m:
        raise ValueError("bad ref %r" % ref)
    col = 0
    for ch in m.group(1).upper():
        col = col * 26 + ord(ch) - 64
    return int(m.group(2)), col


# ---------------------------------------------------------------------------
# Cell value markers
# ---------------------------------------------------------------------------


@dataclass
class Formula:
    text: str
    cached: object = None
    cached_type: str = "n"  # "n" number, "str" string, "b" bool, "e" error


@dataclass
class SharedMaster:
    text: str
    si: str
    ref: str
    cached: object = None


@dataclass
class SharedChild:
    si: str
    cached: object = None


@dataclass
class ArrayFormula:
    text: str
    ref: str
    cached: object = None


@dataclass
class Error:
    text: str


@dataclass
class Inline:
    text: str


@dataclass
class Styled:
    value: object
    style: int


@dataclass
class Rich:
    """Rich-text shared string. ``Phonetic`` segments are written as ``<rPh>``."""

    segments: Tuple[object, ...]


@dataclass
class Phonetic:
    text: str


@dataclass
class RawCell:
    """Raw XML attributes and inner XML, for edge cases the markers cannot express."""

    attrs: str
    inner: str


CellValue = Union[None, str, int, float, bool, Formula, SharedMaster, SharedChild, ArrayFormula, Error, Inline, Styled, Rich, RawCell]


class _SharedStrings:
    def __init__(self) -> None:
        self.items: List[str] = []
        self._index: Dict[str, int] = {}

    def add(self, item: str) -> int:
        if item not in self._index:
            self._index[item] = len(self.items)
            self.items.append(item)
        return self._index[item]


def _t(text: str) -> str:
    return '<t xml:space="preserve">%s</t>' % _xml_escape(text)


def _attr(text: str) -> str:
    return _xml_escape(text, {'"': "&quot;"})


def _rich_xml(rich: Rich) -> str:
    parts: List[str] = []
    for seg in rich.segments:
        if isinstance(seg, Phonetic):
            parts.append('<rPh sb="0" eb="0">%s</rPh>' % _t(seg.text))
        elif isinstance(seg, str):
            parts.append("<r>%s</r>" % _t(seg))
        else:
            raise TypeError("unsupported rich segment: %r" % (seg,))
    return "".join(parts)


def _cached_xml(value: object, cached_type: str = "n") -> str:
    if value is None:
        return ""
    if cached_type == "b":
        return "<v>%s</v>" % ("1" if value else "0")
    return "<v>%s</v>" % _xml_escape(str(value))


def _cell_xml(
    ref: str,
    value: CellValue,
    shared_strings: _SharedStrings,
    use_shared_strings: bool,
) -> str:
    if value is None:
        return ""
    style_attr = ""
    if isinstance(value, Styled):
        style_attr = ' s="%d"' % value.style
        value = value.value

    if isinstance(value, RawCell):
        return "<c %s>%s</c>" % (value.attrs, value.inner)
    if isinstance(value, Formula):
        t_attr = ' t="%s"' % value.cached_type if value.cached_type != "n" else ""
        return '<c r="%s"%s%s><f>%s</f>%s</c>' % (
            ref, style_attr, t_attr, _xml_escape(value.text), _cached_xml(value.cached, value.cached_type)
        )
    if isinstance(value, SharedMaster):
        return '<c r="%s"%s><f t="shared" ref="%s" si="%s">%s</f>%s</c>' % (
            ref, style_attr, value.ref, value.si, _xml_escape(value.text), _cached_xml(value.cached)
        )
    if isinstance(value, SharedChild):
        return '<c r="%s"%s><f t="shared" si="%s"/>%s</c>' % (
            ref, style_attr, value.si, _cached_xml(value.cached)
        )
    if isinstance(value, ArrayFormula):
        return '<c r="%s"%s><f t="array" ref="%s">%s</f>%s</c>' % (
            ref, style_attr, value.ref, _xml_escape(value.text), _cached_xml(value.cached)
        )
    if isinstance(value, Error):
        return '<c r="%s"%s t="e"><v>%s</v></c>' % (ref, style_attr, _xml_escape(value.text))
    if isinstance(value, Inline):
        return '<c r="%s"%s t="inlineStr"><is>%s</is></c>' % (ref, style_attr, _t(value.text))
    if isinstance(value, Rich):
        if use_shared_strings:
            idx = shared_strings.add("__RICH__" + _rich_xml(value))
            return '<c r="%s"%s t="s"><v>%d</v></c>' % (ref, style_attr, idx)
        return '<c r="%s"%s t="inlineStr"><is>%s</is></c>' % (ref, style_attr, _rich_xml(value))
    if isinstance(value, bool):
        return '<c r="%s"%s t="b"><v>%d</v></c>' % (ref, style_attr, 1 if value else 0)
    if isinstance(value, (int, float)):
        return '<c r="%s"%s><v>%s</v></c>' % (ref, style_attr, repr(value))
    if isinstance(value, str):
        if use_shared_strings:
            idx = shared_strings.add(value)
            return '<c r="%s"%s t="s"><v>%d</v></c>' % (ref, style_attr, idx)
        return '<c r="%s"%s t="inlineStr"><is>%s</is></c>' % (ref, style_attr, _t(value))
    raise TypeError("unsupported cell value: %r" % (value,))


def build_xlsx(
    path: str,
    sheets: List[Tuple[str, Dict[str, CellValue]]],
    *,
    sheet_ids: Optional[List[str]] = None,
    date1904: bool = False,
    use_shared_strings: bool = True,
    num_fmts: Optional[Dict[int, str]] = None,
    xf_numfmts: Optional[List[int]] = None,
) -> str:
    """Write a minimal .xlsx file and return its path.

    ``sheets`` is a list of ``(name, {"A1": value, ...})``.  ``xf_numfmts`` is
    the list of ``numFmtId`` values for ``cellXfs`` (style index -> format).
    """
    num_fmts = num_fmts or {}
    xf_numfmts = xf_numfmts or [0]
    if sheet_ids is None:
        sheet_ids = [str(i + 1) for i in range(len(sheets))]

    shared = _SharedStrings()
    sheet_xmls: List[str] = []
    for name, cells in sheets:
        rows: Dict[int, List[Tuple[int, str]]] = {}
        for ref, value in cells.items():
            row, col = _parse_ref(ref)
            xml = _cell_xml(ref, value, shared, use_shared_strings)
            if xml:
                rows.setdefault(row, []).append((col, xml))
        row_parts: List[str] = []
        for row in sorted(rows):
            row_parts.append('<row r="%d">%s</row>' % (row, "".join(xml for _, xml in sorted(rows[row]))))
        sheet_xmls.append(
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<worksheet xmlns="%s"><sheetData>%s</sheetData></worksheet>' % (_NS_MAIN, "".join(row_parts))
        )

    # Shared strings part (rich entries are stored as pre-rendered <si> XML).
    si_parts: List[str] = []
    for item in shared.items:
        if item.startswith("__RICH__"):
            si_parts.append("<si>%s</si>" % item[len("__RICH__"):])
        else:
            si_parts.append("<si>%s</si>" % _t(item))
    shared_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<sst xmlns="%s" count="%d" uniqueCount="%d">%s</sst>'
        % (_NS_MAIN, len(si_parts), len(si_parts), "".join(si_parts))
    )

    num_fmt_xml = ""
    if num_fmts:
        num_fmt_xml = '<numFmts count="%d">%s</numFmts>' % (
            len(num_fmts),
            "".join('<numFmt numFmtId="%d" formatCode="%s"/>' % (i, _attr(c)) for i, c in sorted(num_fmts.items())),
        )
    xfs = "".join('<xf numFmtId="%d" fontId="0" fillId="0" borderId="0" xfId="0"/>' % n for n in xf_numfmts)
    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="%s">%s'
        '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>'
        '<fills count="1"><fill><patternFill patternType="none"/></fill></fills>'
        '<borders count="1"><border/></borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="%d">%s</cellXfs>'
        "</styleSheet>" % (_NS_MAIN, num_fmt_xml, len(xf_numfmts), xfs)
    )

    sheet_entries = "".join(
        '<sheet name="%s" sheetId="%s" r:id="rId%d"/>' % (_attr(name), sid, i + 1)
        for i, ((name, _), sid) in enumerate(zip(sheets, sheet_ids))
    )
    date1904_attr = ' date1904="1"' if date1904 else ""
    workbook_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="%s" xmlns:r="%s"><workbookPr%s/><sheets>%s</sheets></workbook>'
        % (_NS_MAIN, _NS_REL, date1904_attr, sheet_entries)
    )

    rel_parts = [
        '<Relationship Id="rId%d" Type="%s/worksheet" Target="worksheets/sheet%d.xml"/>' % (i + 1, _NS_REL, i + 1)
        for i in range(len(sheets))
    ]
    rel_parts.append('<Relationship Id="rId%d" Type="%s/styles" Target="styles.xml"/>' % (len(sheets) + 1, _NS_REL))
    rel_parts.append(
        '<Relationship Id="rId%d" Type="%s/sharedStrings" Target="sharedStrings.xml"/>' % (len(sheets) + 2, _NS_REL)
    )
    workbook_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="%s">%s</Relationships>' % (_NS_PKG_REL, "".join(rel_parts))
    )
    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="%s">'
        '<Relationship Id="rId1" Type="%s/officeDocument" Target="xl/workbook.xml"/>'
        "</Relationships>" % (_NS_PKG_REL, _NS_REL)
    )
    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        "</Types>"
    )

    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("xl/workbook.xml", workbook_xml)
        zf.writestr("xl/_rels/workbook.xml.rels", workbook_rels)
        zf.writestr("xl/styles.xml", styles_xml)
        zf.writestr("xl/sharedStrings.xml", shared_xml)
        for i, xml in enumerate(sheet_xmls, start=1):
            zf.writestr("xl/worksheets/sheet%d.xml" % i, xml)
    return path
