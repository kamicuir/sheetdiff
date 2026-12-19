import json
import os
import tempfile
import unittest

from sheetdiff.diff import DiffError, cells_equal, detect_key_column, diff_workbooks, _rows_by_index
from sheetdiff.xlsx import Cell, load_workbook
from tests.xlsx_builder import ArrayFormula, Formula, build_xlsx


class DiffTestCase(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self._tmp.cleanup)
        self.dir = self._tmp.name

    def wb(self, name, sheets, **kwargs):
        return load_workbook(build_xlsx(os.path.join(self.dir, name), sheets, **kwargs))

    def diff(self, old_sheets, new_sheets, **kwargs):
        old_kwargs = kwargs.pop("old_kwargs", {})
        new_kwargs = kwargs.pop("new_kwargs", {})
        old = self.wb("old.xlsx", old_sheets, **old_kwargs)
        new = self.wb("new.xlsx", new_sheets, **new_kwargs)
        return diff_workbooks(old, new, **kwargs)


class CellEqualityTests(unittest.TestCase):
    def test_none_and_empty(self):
        self.assertTrue(cells_equal(None, None))
        self.assertFalse(cells_equal(None, Cell("text", "x", display="x")))
        self.assertFalse(cells_equal(Cell("text", "x"), None))

    def test_numbers_compare_by_value(self):
        self.assertTrue(cells_equal(Cell("number", 1, display="1"), Cell("number", 1.0, display="1")))
        self.assertFalse(cells_equal(Cell("number", 1), Cell("number", 2)))

    def test_types_are_not_interchangeable(self):
        self.assertFalse(cells_equal(Cell("bool", True, display="TRUE"), Cell("number", 1, display="1")))
        self.assertFalse(cells_equal(Cell("text", "1", display="1"), Cell("number", 1, display="1")))

    def test_formula_cells_compare_by_formula_only(self):
        a = Cell("number", 10, formula="A1*2", display="10")
        b = Cell("number", 99, formula="A1*2", display="99")
        c = Cell("number", 10, formula="A1*3", display="10")
        self.assertTrue(cells_equal(a, b))
        self.assertFalse(cells_equal(a, c))
        self.assertFalse(cells_equal(a, Cell("number", 10, display="10")))
        self.assertFalse(cells_equal(Cell("number", 10), a))

    def test_derived_cells_equal_each_other(self):
        self.assertTrue(cells_equal(Cell("derived", display="1"), Cell("derived", display="2")))
        self.assertFalse(cells_equal(Cell("derived", display="1"), Cell("number", 1, display="1")))


class PositionalDiffTests(DiffTestCase):
    def test_modified_added_removed_cells(self):
        old = [("S", {"A1": 1, "B1": 2, "A2": "x", "C2": 9})]
        new = [("S", {"A1": 1, "B1": 5, "A2": "x", "D2": 7})]
        result = self.diff(old, new, auto_align=False)
        self.assertFalse(result.identical)
        sheet = result.sheets[0]
        self.assertEqual(sheet.status, "modified")
        self.assertEqual(sheet.alignment, "positional")
        kinds = {(c.ref, c.kind) for c in sheet.cells}
        self.assertEqual(kinds, {("B1", "modified"), ("C2", "removed"), ("D2", "added")})
        by_ref = {c.ref: c for c in sheet.cells}
        self.assertEqual(by_ref["B1"].old.value, 2)
        self.assertEqual(by_ref["B1"].new.value, 5)
        self.assertEqual(by_ref["C2"].old.value, 9)
        self.assertIsNone(by_ref["C2"].new)
        self.assertEqual(result.summary["cells_modified"], 1)
        self.assertEqual(result.summary["cells_added"], 1)
        self.assertEqual(result.summary["cells_removed"], 1)
        self.assertEqual(result.summary["sheets_changed"], 1)

    def test_identical_workbooks(self):
        sheets = [("S", {"A1": "Name", "B1": 1, "A2": "Widget", "B2": 2})]
        result = self.diff(sheets, sheets, auto_align=False)
        self.assertTrue(result.identical)
        self.assertEqual(result.summary["sheets_unchanged"], 1)
        self.assertEqual(result.summary["sheets_changed"], 0)
        self.assertEqual(result.sheets[0].cells, [])

    def test_formula_cached_value_only_is_not_a_change(self):
        old = [("S", {"A1": 2, "B1": Formula("A1*2", cached=4)})]
        new = [("S", {"A1": 2, "B1": Formula("A1*2", cached=999)})]
        result = self.diff(old, new, auto_align=False)
        self.assertTrue(result.identical)

    def test_formula_change_is_reported(self):
        old = [("S", {"A1": 2, "B1": Formula("A1*2", cached=4)})]
        new = [("S", {"A1": 2, "B1": Formula("A1*3", cached=6)})]
        result = self.diff(old, new, auto_align=False)
        self.assertFalse(result.identical)
        change = result.sheets[0].cells[0]
        self.assertEqual(change.kind, "modified")
        self.assertEqual(change.old.formula, "A1*2")
        self.assertEqual(change.new.formula, "A1*3")
        self.assertEqual(result.summary["formula_changes"], 1)
        self.assertEqual(result.summary["cells_modified"], 1)

    def test_value_to_formula_is_a_change(self):
        old = [("S", {"A1": 5})]
        new = [("S", {"A1": Formula("2+3", cached=5)})]
        result = self.diff(old, new, auto_align=False)
        self.assertFalse(result.identical)
        self.assertEqual(result.summary["formula_changes"], 1)

    def test_number_formatting_noise_is_equal(self):
        old = [("S", {"A1": 1, "A2": 2.5})]
        new = [("S", {"A1": 1.0, "A2": 2.50})]
        result = self.diff(old, new, auto_align=False)
        self.assertTrue(result.identical)

    def test_bool_and_number_are_different(self):
        old = [("S", {"A1": True})]
        new = [("S", {"A1": 1})]
        result = self.diff(old, new, auto_align=False)
        self.assertFalse(result.identical)
        self.assertEqual(result.sheets[0].cells[0].kind, "modified")

    def test_empty_string_and_blank_are_equal(self):
        old = [("S", {"A1": "", "B1": 1})]
        new = [("S", {"B1": 1})]
        result = self.diff(old, new, auto_align=False)
        self.assertTrue(result.identical)

    def test_array_spill_values_do_not_produce_noise(self):
        old = [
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
        new = [
            (
                "S",
                {
                    "A2": 1,
                    "A3": 5,
                    "B2": ArrayFormula("A2:A3*2", "B2:B3", cached=2),
                    "B3": 10,
                },
            )
        ]
        result = self.diff(old, new)
        self.assertFalse(result.identical)
        sheet = result.sheets[0]
        self.assertEqual(sheet.alignment, "positional")
        self.assertEqual([(c.ref, c.kind) for c in sheet.cells], [("A3", "modified")])

    def test_array_range_replaced_by_value_is_a_change(self):
        old = [("S", {"B2": ArrayFormula("A2:A3*2", "B2:B3", cached=2), "B3": 4})]
        new = [("S", {"B2": 2, "B3": 4})]
        result = self.diff(old, new, auto_align=False)
        self.assertFalse(result.identical)
        # B2 turns from a formula into a constant, B3 from a derived spill cell into a constant.
        self.assertEqual([(c.ref, c.kind) for c in result.sheets[0].cells], [("B2", "modified"), ("B3", "modified")])


class KeyAlignmentTests(DiffTestCase):
    def table(self, rows, header=("id", "name", "qty", "price")):
        cells = {}
        for col, title in zip("ABCD", header):
            cells["%s1" % col] = title
        for row_index, row in enumerate(rows, start=2):
            for col, value in zip("ABCD", row):
                if value is not None:
                    cells["%s%d" % (col, row_index)] = value
        return cells

    def test_explicit_key_alignment_handles_insert_delete_and_modify(self):
        old = [("Orders", self.table([(1001, "Widget", 2, 10), (1002, "Gadget", 3, 20), (1003, "Doohickey", 1, 30)]))]
        new = [("Orders", self.table([(1001, "Widget", 5, 10), (1002, "Gadget", 3, 20), (1004, "New thing", 7, 40)]))]
        result = self.diff(old, new, key_col=1)
        sheet = result.sheets[0]
        self.assertEqual(sheet.alignment, "key")
        self.assertEqual(sheet.key_col, 1)
        self.assertEqual(sheet.key_label, "id")
        self.assertEqual(sheet.status, "modified")

        self.assertEqual([(c.ref, c.kind, c.old.value, c.new.value) for c in sheet.cells], [("C2", "modified", 2, 5)])
        self.assertEqual(len(sheet.rows_added), 1)
        added = sheet.rows_added[0]
        self.assertEqual(added.row, 4)
        self.assertEqual(added.key, "1004")
        self.assertEqual({col: cell.value for col, cell in added.cells.items()}, {1: 1004, 2: "New thing", 3: 7, 4: 40})
        self.assertEqual(len(sheet.rows_removed), 1)
        removed = sheet.rows_removed[0]
        self.assertEqual(removed.row, 4)
        self.assertEqual(removed.key, "1003")
        self.assertEqual(result.summary["rows_added"], 1)
        self.assertEqual(result.summary["rows_removed"], 1)
        self.assertEqual(result.summary["cells_modified"], 1)
        self.assertEqual(result.summary["cells_added"], 0)
        self.assertEqual(result.summary["cells_removed"], 0)

    def test_reordered_rows_are_not_changes_in_key_mode(self):
        rows_a = [(1001, "Widget", 2, 10), (1002, "Gadget", 3, 20), (1003, "Doohickey", 1, 30)]
        old = [("Orders", self.table(rows_a))]
        new = [("Orders", self.table([rows_a[2], rows_a[0], rows_a[1]]))]
        result = self.diff(old, new)
        self.assertEqual(result.sheets[0].alignment, "key")
        self.assertTrue(result.identical)

    def test_key_alignment_reports_added_and_removed_cells_in_matched_rows(self):
        old = [("T", {"A1": "id", "B1": "a", "C1": "b", "A2": 1, "B2": 10, "C2": 20})]
        new = [("T", {"A1": "id", "B1": "a", "D1": "c", "A2": 1, "B2": 10, "D2": 30})]
        result = self.diff(old, new, key_col=1)
        sheet = result.sheets[0]
        self.assertEqual(
            [(c.ref, c.kind) for c in sheet.cells],
            [("C1", "removed"), ("D1", "added"), ("C2", "removed"), ("D2", "added")],
        )

    def test_header_rename_is_reported_in_key_mode(self):
        old = [("T", {"A1": "id", "B1": "qty", "A2": 1, "B2": 10})]
        new = [("T", {"A1": "id", "B1": "quantity", "A2": 1, "B2": 10})]
        result = self.diff(old, new, key_col=1)
        sheet = result.sheets[0]
        self.assertEqual([(c.ref, c.kind, c.old.value, c.new.value) for c in sheet.cells], [("B1", "modified", "qty", "quantity")])

    def test_key_column_itself_is_not_compared_as_a_cell(self):
        old = [("T", {"A1": "id", "B1": "v", "A2": 1, "B2": "x", "A3": 2, "B3": "y"})]
        new = [("T", {"A1": "id", "B1": "v", "A2": 1, "B2": "x", "A3": 2, "B3": "y"})]
        result = self.diff(old, new, key_col=1)
        self.assertTrue(result.identical)

    def test_duplicate_keys_raise(self):
        old = [("T", {"A1": "id", "B1": "v", "A2": 1, "B2": "x", "A3": 2, "B3": "y"})]
        new = [("T", {"A1": "id", "B1": "v", "A2": 1, "B2": "x", "A3": 1, "B3": "y"})]
        with self.assertRaises(DiffError) as ctx:
            self.diff(old, new, key_col=1)
        message = str(ctx.exception)
        self.assertIn("duplicate key", message)
        self.assertIn("rows 2 and 3", message)

    def test_missing_key_raises(self):
        old = [("T", {"A1": "id", "B1": "v", "A2": 1, "B2": "x", "A3": 2, "B3": "y"})]
        new = [("T", {"A1": "id", "B1": "v", "A2": 1, "B2": "x", "B3": "y"})]
        with self.assertRaises(DiffError) as ctx:
            self.diff(old, new, key_col=1)
        self.assertIn("row 3 has no usable value in key column A", str(ctx.exception))

    def test_formula_key_uses_cached_value(self):
        old = [("T", {"A1": "id", "B1": "v", "A2": Formula("1+1", cached=2), "B2": "x"})]
        new = [("T", {"A1": "id", "B1": "v", "A2": 2, "B2": "y"})]
        result = self.diff(old, new, key_col=1)
        sheet = result.sheets[0]
        self.assertEqual(len(sheet.rows_added), 0)
        self.assertEqual(len(sheet.rows_removed), 0)
        self.assertEqual([(c.ref, c.kind) for c in sheet.cells], [("B2", "modified")])

    def test_numeric_and_text_keys_are_distinct(self):
        old = [("T", {"A1": "id", "B1": "v", "A2": 1, "B2": "a"})]
        new = [("T", {"A1": "id", "B1": "v", "A2": "1", "B2": "a"})]
        result = self.diff(old, new, key_col=1)
        sheet = result.sheets[0]
        self.assertEqual(len(sheet.rows_added), 1)
        self.assertEqual(len(sheet.rows_removed), 1)

    def test_auto_detection_chooses_key_alignment_for_tables(self):
        old = [("Orders", self.table([(1001, "Widget", 2, 10), (1002, "Gadget", 3, 20)]))]
        new = [("Orders", self.table([(1001, "Widget", 2, 10), (1002, "Gadget", 4, 20)]))]
        result = self.diff(old, new)
        self.assertEqual(result.sheets[0].alignment, "key")
        self.assertEqual(result.sheets[0].key_col, 1)

    def test_no_align_forces_positional(self):
        old = [("Orders", self.table([(1001, "Widget", 2, 10), (1002, "Gadget", 3, 20)]))]
        new = [("Orders", self.table([(1001, "Widget", 2, 10), (1002, "Gadget", 4, 20)]))]
        result = self.diff(old, new, auto_align=False)
        self.assertEqual(result.sheets[0].alignment, "positional")
        self.assertEqual([c.ref for c in result.sheets[0].cells], ["C3"])

    def test_auto_detection_skips_non_tabular_sheets(self):
        old = [("Dashboard", {"A1": "Revenue", "B1": 100, "A2": "Cost", "B2": 50})]
        new = [("Dashboard", {"A1": "Revenue", "B1": 120, "A2": "Cost", "B2": 50})]
        result = self.diff(old, new)
        self.assertEqual(result.sheets[0].alignment, "positional")
        self.assertEqual([c.ref for c in result.sheets[0].cells], ["B1"])

    def test_auto_detection_requires_shared_keys(self):
        old = [("T", {"A1": "id", "B1": "v", "A2": 1, "B2": "a", "A3": 2, "B3": "a"})]
        new = [("T", {"A1": "id", "B1": "v", "A2": 8, "B2": "a", "A3": 9, "B3": "a"})]
        result = self.diff(old, new)
        self.assertEqual(result.sheets[0].alignment, "positional")

    def test_detection_skips_columns_with_duplicates(self):
        old = [("T", {"A1": "group", "B1": "id", "C1": "v", "A2": "x", "B2": 1, "C2": "a", "A3": "x", "B3": 2, "C3": "b"})]
        new = [("T", {"A1": "group", "B1": "id", "C1": "v", "A2": "x", "B2": 1, "C2": "a", "A3": "x", "B3": 2, "C3": "c"})]
        old_rows = _rows_by_index(self.wb("a.xlsx", old).sheets[0])
        new_rows = _rows_by_index(self.wb("b.xlsx", new).sheets[0])
        self.assertEqual(detect_key_column(old_rows, new_rows), 2)
        result = self.diff(old, new)
        self.assertEqual(result.sheets[0].key_col, 2)
        self.assertEqual([c.ref for c in result.sheets[0].cells], ["C3"])

    def test_explicit_key_on_single_column_sheet(self):
        old = [("T", {"A1": "id", "A2": 1, "A3": 2})]
        new = [("T", {"A1": "id", "A2": 1, "A3": 3})]
        result = self.diff(old, new, key_col=1)
        self.assertEqual(len(result.sheets[0].rows_added), 1)
        self.assertEqual(len(result.sheets[0].rows_removed), 1)

    def test_formula_on_a_moved_row_is_not_a_change(self):
        # Row 2 is deleted, so the row with key 2 moves from row 3 to row 2 and
        # its relative formula text changes from =B3*2 to =B2*2.  Same formula.
        old = [
            (
                "T",
                {
                    "A1": "id", "B1": "qty", "C1": "total",
                    "A2": 1, "B2": 10, "C2": Formula("B2*2", cached=20),
                    "A3": 2, "B3": 20, "C3": Formula("B3*2", cached=40),
                },
            )
        ]
        new = [
            (
                "T",
                {
                    "A1": "id", "B1": "qty", "C1": "total",
                    "A2": 2, "B2": 20, "C2": Formula("B2*2", cached=40),
                },
            )
        ]
        result = self.diff(old, new, key_col=1)
        sheet = result.sheets[0]
        self.assertEqual(len(sheet.rows_removed), 1)
        self.assertEqual(sheet.cells, [])
        self.assertEqual(result.summary["formula_changes"], 0)

    def test_formula_change_on_a_moved_row_is_still_reported(self):
        old = [
            (
                "T",
                {
                    "A1": "id", "B1": "qty", "C1": "total",
                    "A2": 1, "B2": 10, "C2": Formula("B2*2", cached=20),
                    "A3": 2, "B3": 20, "C3": Formula("B3*2", cached=40),
                },
            )
        ]
        new = [
            (
                "T",
                {
                    "A1": "id", "B1": "qty", "C1": "total",
                    "A2": 2, "B2": 20, "C2": Formula("B2*3", cached=60),
                },
            )
        ]
        result = self.diff(old, new, key_col=1)
        sheet = result.sheets[0]
        self.assertEqual([(c.ref, c.kind) for c in sheet.cells], [("C2", "modified")])
        self.assertEqual(result.summary["formula_changes"], 1)

    def test_switching_to_an_absolute_reference_is_reported(self):
        old = [
            (
                "T",
                {
                    "A1": "id", "B1": "v", "C1": "calc",
                    "A2": 1, "B2": 10, "C2": Formula("B2+1", cached=11),
                    "A3": 2, "B3": 20, "C3": Formula("B3+1", cached=21),
                },
            )
        ]
        new = [
            (
                "T",
                {
                    "A1": "id", "B1": "v", "C1": "calc",
                    "A2": 2, "B2": 20, "C2": Formula("$B$2+1", cached=21),
                },
            )
        ]
        result = self.diff(old, new, key_col=1)
        sheet = result.sheets[0]
        self.assertEqual([(c.ref, c.kind) for c in sheet.cells], [("C2", "modified")])

    def test_formula_letter_case_is_not_a_change(self):
        old = [("T", {"A1": "id", "B1": "v", "A2": 1, "B2": Formula("A2*2", cached=2)})]
        new = [("T", {"A1": "id", "B1": "v", "A2": 1, "B2": Formula("a2*2", cached=2)})]
        result = self.diff(old, new, key_col=1)
        self.assertTrue(result.identical)


class SheetMatchingTests(DiffTestCase):
    def test_added_and_removed_sheets(self):
        old = [("Keep", {"A1": 1}), ("Old", {"A1": 2, "A2": 3})]
        new = [("Keep", {"A1": 1}), ("New", {"A1": 4, "B1": 5, "A2": 6})]
        result = self.diff(
            old, new, old_kwargs={"sheet_ids": ["1", "2"]}, new_kwargs={"sheet_ids": ["1", "3"]}
        )
        self.assertEqual([(s.name, s.status) for s in result.sheets], [("Keep", "unchanged"), ("New", "added"), ("Old", "removed")])
        added = result.sheets[1]
        removed = result.sheets[2]
        self.assertEqual([c.ref for c in added.cells], ["A1", "B1", "A2"])
        self.assertTrue(all(c.kind == "added" and c.old is None for c in added.cells))
        self.assertEqual([c.ref for c in removed.cells], ["A1", "A2"])
        self.assertTrue(all(c.kind == "removed" and c.new is None for c in removed.cells))
        s = result.summary
        self.assertEqual((s["sheets_added"], s["sheets_removed"], s["sheets_unchanged"]), (1, 1, 1))
        self.assertEqual((s["cells_added"], s["cells_removed"]), (3, 2))
        self.assertEqual(s["sheets_changed"], 2)
        self.assertEqual(s["sheets_total"], 3)
        self.assertFalse(result.identical)

    def test_sheet_rename_detected_by_sheet_id(self):
        old = [("Data", {"A1": 1, "B1": "x"})]
        new = [("Data 2026", {"A1": 1, "B1": "x"})]
        result = self.diff(old, new, old_kwargs={"sheet_ids": ["7"]}, new_kwargs={"sheet_ids": ["7"]})
        sheet = result.sheets[0]
        self.assertEqual(sheet.status, "renamed")
        self.assertEqual(sheet.renamed_from, "Data")
        self.assertEqual(sheet.name, "Data 2026")
        self.assertEqual(result.summary["sheets_renamed"], 1)
        self.assertEqual(result.summary["sheets_changed"], 1)
        self.assertFalse(result.identical)

    def test_renamed_and_modified_sheet(self):
        old = [("Data", {"A1": 1})]
        new = [("Data 2026", {"A1": 2})]
        result = self.diff(old, new, old_kwargs={"sheet_ids": ["7"]}, new_kwargs={"sheet_ids": ["7"]})
        sheet = result.sheets[0]
        self.assertEqual(sheet.status, "modified")
        self.assertEqual(sheet.renamed_from, "Data")
        self.assertEqual([c.ref for c in sheet.cells], ["A1"])
        self.assertEqual(result.summary["sheets_renamed"], 1)
        self.assertEqual(result.summary["sheets_modified"], 1)
        self.assertEqual(result.summary["sheets_changed"], 1)

    def test_different_sheet_ids_are_add_and_remove(self):
        old = [("Data", {"A1": 1})]
        new = [("Other", {"A1": 1})]
        result = self.diff(old, new, old_kwargs={"sheet_ids": ["7"]}, new_kwargs={"sheet_ids": ["8"]})
        self.assertEqual([(s.name, s.status) for s in result.sheets], [("Other", "added"), ("Data", "removed")])

    def test_sheet_order_change_is_not_a_difference(self):
        old = [("A", {"A1": 1}), ("B", {"A1": 2})]
        new = [("B", {"A1": 2}), ("A", {"A1": 1})]
        result = self.diff(old, new)
        self.assertTrue(result.identical)

    def test_key_option_applies_to_every_matched_sheet(self):
        old = [
            ("T1", {"A1": "id", "B1": "v", "A2": 1, "B2": "a"}),
            ("T2", {"A1": "id", "B1": "v", "A2": 1, "B2": "a"}),
        ]
        new = [
            ("T1", {"A1": "id", "B1": "v", "A2": 1, "B2": "b"}),
            ("T2", {"A1": "id", "B1": "v", "A2": 2, "B2": "a"}),
        ]
        result = self.diff(old, new, key_col=1)
        self.assertEqual([s.alignment for s in result.sheets], ["key", "key"])
        self.assertEqual(result.summary["cells_modified"], 1)
        self.assertEqual(result.summary["rows_added"], 1)
        self.assertEqual(result.summary["rows_removed"], 1)


class SerializationTests(DiffTestCase):
    def test_to_dict_is_json_serialisable_and_complete(self):
        old = [("Orders", {"A1": "id", "B1": "total", "A2": 1, "B2": Formula("A2*2", cached=2), "A3": 2, "B3": 4})]
        new = [("Orders", {"A1": "id", "B1": "total", "A2": 1, "B2": Formula("A2*3", cached=3), "A3": 2, "B3": 4})]
        result = self.diff(old, new)
        payload = result.to_dict()
        text = json.dumps(payload, ensure_ascii=False)
        decoded = json.loads(text)
        self.assertTrue(decoded["old"].endswith("old.xlsx"))
        self.assertTrue(decoded["new"].endswith("new.xlsx"))
        self.assertFalse(decoded["identical"])
        sheet = decoded["sheets"][0]
        self.assertEqual(sheet["name"], "Orders")
        self.assertEqual(sheet["alignment"], "key")
        self.assertEqual(sheet["key_column"], "A")
        self.assertEqual(sheet["key_label"], "id")
        change = sheet["cells"][0]
        self.assertEqual(change["ref"], "B2")
        self.assertEqual(change["kind"], "modified")
        self.assertEqual(change["old"]["formula"], "=A2*2")
        self.assertEqual(change["new"]["formula"], "=A2*3")
        self.assertEqual(change["new"]["value"], 3)
        self.assertEqual(decoded["summary"]["formula_changes"], 1)

    def test_rows_serialised_with_column_letters(self):
        old = [("T", {"A1": "id", "B1": "v", "A2": 1, "B2": "a"})]
        new = [("T", {"A1": "id", "B1": "v", "A2": 1, "B2": "a", "A3": 2, "B3": "b"})]
        payload = self.diff(old, new, key_col=1).to_dict()
        rows = payload["sheets"][0]["rows_added"]
        self.assertEqual(rows[0]["row"], 3)
        self.assertEqual(rows[0]["key"], "2")
        self.assertEqual(set(rows[0]["cells"]), {"A", "B"})
        self.assertEqual(rows[0]["cells"]["B"]["value"], "b")


if __name__ == "__main__":
    unittest.main()
