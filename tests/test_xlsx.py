import os
import tempfile
import unittest
import zipfile

from sheetdiff.xlsx import XlsxError, load_workbook
from tests.xlsx_builder import (
    ArrayFormula,
    Error,
    Formula,
    Inline,
    Phonetic,
    RawCell,
    Rich,
    SharedChild,
    SharedMaster,
    Styled,
    build_xlsx,
)


class XlsxReaderTests(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self._tmp.cleanup)
        self.dir = self._tmp.name

    def path(self, name="book.xlsx"):
        return os.path.join(self.dir, name)

    def build(self, sheets, **kwargs):
        return load_workbook(build_xlsx(self.path(), sheets, **kwargs))

    def test_basic_cell_types(self):
        wb = self.build(
            [
                (
                    "Data",
                    {
                        "A1": "Name",
                        "B1": 42,
                        "C1": 3.5,
                        "D1": True,
                        "E1": False,
                        "F1": Error("#DIV/0!"),
                        "G1": Inline("inline text"),
                        "H1": "",
                        "A2": " padded ",
                    },
                )
            ]
        )
        sheet = wb.sheets[0]
        self.assertEqual(sheet.name, "Data")
        self.assertEqual(sheet.sheet_id, "1")
        self.assertEqual(sheet.cells[(1, 1)].kind, "text")
        self.assertEqual(sheet.cells[(1, 1)].value, "Name")
        self.assertEqual(sheet.cells[(1, 2)].value, 42)
        self.assertEqual(sheet.cells[(1, 3)].value, 3.5)
        self.assertEqual(sheet.cells[(1, 4)].kind, "bool")
        self.assertIs(sheet.cells[(1, 4)].value, True)
        self.assertEqual(sheet.cells[(1, 4)].display, "TRUE")
        self.assertIs(sheet.cells[(1, 5)].value, False)
        self.assertEqual(sheet.cells[(1, 6)].kind, "error")
        self.assertEqual(sheet.cells[(1, 6)].value, "#DIV/0!")
        self.assertEqual(sheet.cells[(1, 7)].value, "inline text")
        # Empty strings and blank cells are not stored.
        self.assertNotIn((1, 8), sheet.cells)
        self.assertEqual(sheet.cells[(2, 1)].value, " padded ")
        self.assertEqual(sheet.max_row, 2)
        self.assertEqual(sheet.max_col, 7)

    def test_inline_strings_without_shared_string_table(self):
        wb = self.build([("S", {"A1": "alpha", "A2": "beta"})], use_shared_strings=False)
        sheet = wb.sheets[0]
        self.assertEqual(sheet.cells[(1, 1)].value, "alpha")
        self.assertEqual(sheet.cells[(2, 1)].value, "beta")

    def test_rich_text_concatenation_skips_phonetic_runs(self):
        rich = Rich(("Hello ", "World", Phonetic("ignore me")))
        wb = self.build([("S", {"A1": rich})])
        self.assertEqual(wb.sheets[0].cells[(1, 1)].value, "Hello World")

        wb2 = load_workbook(
            build_xlsx(self.path("inline.xlsx"), [("S", {"A1": rich})], use_shared_strings=False)
        )
        self.assertEqual(wb2.sheets[0].cells[(1, 1)].value, "Hello World")

    def test_number_normalisation(self):
        wb = self.build([("S", {"A1": 1.0, "A2": 2.5, "A3": -3})])
        sheet = wb.sheets[0]
        self.assertEqual(sheet.cells[(1, 1)].value, 1)
        self.assertIsInstance(sheet.cells[(1, 1)].value, int)
        self.assertEqual(sheet.cells[(2, 1)].display, "2.5")
        self.assertEqual(sheet.cells[(3, 1)].value, -3)

    def test_raw_cells_without_reference_attribute(self):
        wb = self.build(
            [
                (
                    "S",
                    {
                        "A1": 5,
                        "B1": RawCell(attrs="", inner="<v>9</v>"),
                        "C1": RawCell(attrs='r="C1" t="inlineStr"', inner="<is><t>hi</t></is>"),
                    },
                )
            ]
        )
        sheet = wb.sheets[0]
        self.assertEqual(sheet.cells[(1, 1)].value, 5)
        self.assertEqual(sheet.cells[(1, 2)].value, 9)
        self.assertEqual(sheet.cells[(1, 3)].value, "hi")

    def test_1900_date_system(self):
        serials = {"A1": 1, "A2": 59, "A3": 60, "A4": 61, "A5": 45000, "A6": 45000.5}
        # Style every value as a date.
        wb = self.build(
            [("S", {ref: Styled(value, 1) for ref, value in serials.items()})],
            xf_numfmts=[0, 14],
        )
        cells = wb.sheets[0].cells
        self.assertEqual(cells[(1, 1)].display, "1900-01-01")
        self.assertEqual(cells[(2, 1)].display, "1900-02-28")
        self.assertEqual(cells[(3, 1)].display, "1900-02-29")  # Excel's fake leap day
        self.assertEqual(cells[(4, 1)].display, "1900-03-01")
        self.assertEqual(cells[(5, 1)].display, "2023-03-15")
        self.assertEqual(cells[(6, 1)].display, "2023-03-15 12:00:00")
        # The raw serial number is still the compared value.
        self.assertEqual(cells[(5, 1)].value, 45000)

    def test_1904_date_system(self):
        wb = self.build(
            [("S", {"A1": Styled(0, 1), "A2": Styled(1, 1), "A3": Styled(1.25, 1)})],
            date1904=True,
            xf_numfmts=[0, 14],
        )
        cells = wb.sheets[0].cells
        self.assertEqual(cells[(1, 1)].display, "1904-01-01")
        self.assertEqual(cells[(2, 1)].display, "1904-01-02")
        self.assertEqual(cells[(3, 1)].display, "1904-01-02 06:00:00")
        self.assertTrue(wb.date1904)

    def test_custom_date_and_time_formats(self):
        wb = self.build(
            [
                (
                    "S",
                    {
                        "A1": Styled(45000, 1),  # yyyy-mm-dd
                        "A2": Styled(0.5, 2),  # hh:mm:ss -> time only
                        "A3": Styled(1.5, 3),  # [h]:mm:ss -> elapsed time
                        "A4": Styled(1.5, 4),  # 0.00" hrs" -> not a date
                        "A5": Styled(0.25, 5),  # 0.0% -> not a date
                    },
                )
            ],
            num_fmts={164: "yyyy-mm-dd", 165: "hh:mm:ss", 166: "[h]:mm:ss", 167: '0.00" hrs"', 168: "0.0%"},
            xf_numfmts=[0, 164, 165, 166, 167, 168],
        )
        cells = wb.sheets[0].cells
        self.assertEqual(cells[(1, 1)].display, "2023-03-15")
        self.assertEqual(cells[(2, 1)].display, "12:00:00")
        self.assertEqual(cells[(3, 1)].display, "36:00:00")
        self.assertEqual(cells[(4, 1)].display, "1.5")
        self.assertEqual(cells[(5, 1)].display, "0.25")

    def test_builtin_time_format(self):
        wb = self.build([("S", {"A1": Styled(0.75, 1)})], xf_numfmts=[0, 20])
        self.assertEqual(wb.sheets[0].cells[(1, 1)].display, "18:00:00")

    def test_formula_cells(self):
        wb = self.build(
            [
                (
                    "S",
                    {
                        "A1": 2,
                        "B1": 3,
                        "C1": Formula("A1+B1", cached=5),
                        "D1": Formula("A1&\"!\"", cached="2!", cached_type="str"),
                        "E1": Formula("A1>B1", cached=False, cached_type="b"),
                        "F1": Formula("A1+B1"),  # no cached value
                    },
                )
            ]
        )
        cells = wb.sheets[0].cells
        self.assertEqual(cells[(1, 3)].formula, "A1+B1")
        self.assertEqual(cells[(1, 3)].display, "5")
        self.assertEqual(cells[(1, 4)].formula, 'A1&"!"')
        self.assertEqual(cells[(1, 4)].kind, "text")
        self.assertEqual(cells[(1, 4)].value, "2!")
        self.assertEqual(cells[(1, 5)].kind, "bool")
        self.assertEqual(cells[(1, 6)].formula, "A1+B1")
        self.assertEqual(cells[(1, 6)].kind, "empty")
        self.assertEqual(cells[(1, 6)].display, "")

    def test_shared_formulas_are_expanded(self):
        wb = self.build(
            [
                (
                    "S",
                    {
                        "A1": 2,
                        "C1": 10,
                        "A2": 3,
                        "A3": 4,
                        "A4": 5,
                        "B2": SharedMaster("A2*$C$1+LOG10(A2)", "0", "B2:B4", cached=60),
                        "B3": SharedChild("0", cached=70),
                        "B4": SharedChild("0", cached=80),
                    },
                )
            ]
        )
        cells = wb.sheets[0].cells
        self.assertEqual(cells[(2, 2)].formula, "A2*$C$1+LOG10(A2)")
        self.assertEqual(cells[(3, 2)].formula, "A3*$C$1+LOG10(A3)")
        self.assertEqual(cells[(4, 2)].formula, "A4*$C$1+LOG10(A4)")
        self.assertEqual(cells[(3, 2)].display, "70")

    def test_shared_formula_without_master_degrades_to_value(self):
        wb = self.build([("S", {"A1": 1, "B1": SharedChild("7", cached=42)})])
        cell = wb.sheets[0].cells[(1, 2)]
        self.assertIsNone(cell.formula)
        self.assertEqual(cell.value, 42)

    def test_array_formula_spill_cells_are_marked_derived(self):
        wb = self.build(
            [
                (
                    "S",
                    {
                        "A2": 1,
                        "A3": 2,
                        "B2": ArrayFormula("A2:A3*2", "B2:B3", cached=2),
                        "B3": 4,
                    },
                )
            ]
        )
        cells = wb.sheets[0].cells
        self.assertEqual(cells[(2, 2)].formula, "A2:A3*2")
        self.assertEqual(cells[(3, 2)].kind, "derived")
        self.assertEqual(cells[(3, 2)].display, "4")

    def test_multiple_sheets_and_sheet_ids(self):
        wb = self.build(
            [("First", {"A1": 1}), ("Second Sheet", {"A1": 2}), ("Third", {"A1": 3})],
            sheet_ids=["10", "20", "30"],
        )
        self.assertEqual([s.name for s in wb.sheets], ["First", "Second Sheet", "Third"])
        self.assertEqual([s.sheet_id for s in wb.sheets], ["10", "20", "30"])
        self.assertEqual(wb.sheets[1].cells[(1, 1)].value, 2)

    def test_empty_sheet_is_allowed(self):
        wb = self.build([("Empty", {})])
        self.assertEqual(wb.sheets[0].cells, {})
        self.assertEqual(wb.sheets[0].max_row, 0)


class XlsxErrorTests(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self._tmp.cleanup)
        self.dir = self._tmp.name

    def test_missing_file(self):
        with self.assertRaises(XlsxError) as ctx:
            load_workbook(os.path.join(self.dir, "nope.xlsx"))
        self.assertIn("file not found", str(ctx.exception))

    def test_not_a_zip(self):
        path = os.path.join(self.dir, "notes.xlsx")
        with open(path, "w", encoding="utf-8") as fh:
            fh.write("hello")
        with self.assertRaises(XlsxError) as ctx:
            load_workbook(path)
        self.assertIn("not a valid .xlsx", str(ctx.exception))

    def test_encrypted_or_legacy_office_file(self):
        path = os.path.join(self.dir, "secret.xlsx")
        with open(path, "wb") as fh:
            fh.write(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\x00" * 64)
        with self.assertRaises(XlsxError) as ctx:
            load_workbook(path)
        self.assertIn("encrypted workbook or a legacy .xls", str(ctx.exception))

    def test_zip_without_workbook(self):
        path = os.path.join(self.dir, "empty.zip")
        with zipfile.ZipFile(path, "w") as zf:
            zf.writestr("readme.txt", "not a workbook")
        with self.assertRaises(XlsxError) as ctx:
            load_workbook(path)
        self.assertIn("no workbook part found", str(ctx.exception))

    def test_directory_is_rejected(self):
        with self.assertRaises(XlsxError) as ctx:
            load_workbook(self.dir)
        self.assertIn("not a file", str(ctx.exception))


if __name__ == "__main__":
    unittest.main()
