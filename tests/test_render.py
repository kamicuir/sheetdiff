import os
import tempfile
import unittest

from sheetdiff.diff import diff_workbooks
from sheetdiff.render_html import render_html
from sheetdiff.render_text import render_text
from sheetdiff.textconv import render_textconv
from sheetdiff.xlsx import load_workbook
from tests.xlsx_builder import ArrayFormula, Formula, SharedChild, SharedMaster, build_xlsx


def _table(rows):
    cells = {"A1": "id", "B1": "name", "C1": "qty", "D1": "price"}
    for row_index, row in enumerate(rows, start=2):
        for col, value in zip("ABCD", row):
            cells["%s%d" % (col, row_index)] = value
    return cells


class RenderTestCase(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self._tmp.cleanup)
        self.dir = self._tmp.name

    def build(self, name, sheets, **kwargs):
        return load_workbook(build_xlsx(os.path.join(self.dir, name), sheets, **kwargs))

    def sample_diff(self):
        old_orders = _table([(1001, "Widget", 2, 10), (1002, "Gadget", 3, 20), (1003, "Doohickey", 1, 30)])
        old_orders["D2"] = Formula("C2*5", cached=10)
        new_orders = _table([(1001, "Widget", 5, 10), (1002, "Gadget", 3, 20), (1004, "New thing", 7, 40)])
        new_orders["D2"] = Formula("C2*2", cached=10)
        old = self.build(
            "before.xlsx",
            [
                ("Orders", old_orders),
                ("Notes", {"A1": "Draft", "B2": 1}),
                ("Unchanged", {"A1": 1}),
            ],
        )
        new = self.build(
            "after.xlsx",
            [
                ("Orders", new_orders),
                ("Notes", {"A1": "Final", "B2": 1}),
                ("Unchanged", {"A1": 1}),
            ],
        )
        return diff_workbooks(old, new)


class TextRenderTests(RenderTestCase):
    def test_key_aligned_report(self):
        result = self.sample_diff()
        text = render_text(result, color=False)
        self.assertNotIn("\x1b[", text)
        self.assertIn("%s → %s" % (os.path.join(self.dir, "before.xlsx"), os.path.join(self.dir, "after.xlsx")), text)
        self.assertIn('Orders  (rows matched by key column A ("id"))', text)
        self.assertIn("~ Row 2 [id=1001]", text)
        self.assertIn("C2  2 → 5", text)
        self.assertIn("D2  =C2*5 → =C2*2", text)
        self.assertIn("+ Row 4 [id=1004]  name=\"New thing\"  qty=7  price=40", text)
        self.assertIn("- Row 4 [id=1003]  name=\"Doohickey\"  qty=1  price=30", text)
        self.assertIn("Notes", text)
        self.assertIn("A1  \"Draft\" → \"Final\"", text)
        self.assertIn("Summary: 2 of 3 sheets changed · 3 cells modified · 1 formula changed · 1 row added · 1 row removed", text)
        self.assertNotIn("Unchanged", text)

    def test_colour_output(self):
        result = self.sample_diff()
        text = render_text(result, color=True)
        self.assertIn("\x1b[", text)
        self.assertIn("\x1b[0m", text)

    def test_identical_report(self):
        old = self.build("a.xlsx", [("S", {"A1": 1})])
        new = self.build("b.xlsx", [("S", {"A1": 1})])
        text = render_text(diff_workbooks(old, new))
        self.assertIn("No differences", text)
        self.assertNotIn("Summary", text)

    def test_added_and_removed_sheets(self):
        old = self.build("a.xlsx", [("Keep", {"A1": 1}), ("Gone", {"A1": 2, "A2": 3})], sheet_ids=["1", "2"])
        new = self.build("b.xlsx", [("Keep", {"A1": 1}), ("Fresh", {"A1": 4, "B1": 5})], sheet_ids=["1", "3"])
        text = render_text(diff_workbooks(old, new))
        self.assertIn("(new sheet, 2 non-empty cells)", text)
        self.assertIn("(sheet removed, 2 non-empty cells)", text)
        self.assertIn("Summary: 2 of 3 sheets changed · 2 cells added · 2 cells removed", text)

    def test_long_values_are_truncated(self):
        old = self.build("a.xlsx", [("S", {"A1": "short"})])
        new = self.build("b.xlsx", [("S", {"A1": "x" * 200})])
        text = render_text(diff_workbooks(old, new))
        self.assertIn("…", text)
        for line in text.splitlines():
            self.assertLess(len(line), 140)

    def test_formula_and_text_values_are_readable(self):
        old = self.build("a.xlsx", [("S", {"A1": Formula("SUM(B1:B2)", cached=3), "B1": "a\nb"})])
        new = self.build("b.xlsx", [("S", {"A1": Formula("AVERAGE(B1:B2)", cached=3), "B1": "a\nc"})])
        text = render_text(diff_workbooks(old, new, auto_align=False))
        self.assertIn("=SUM(B1:B2) → =AVERAGE(B1:B2)", text)
        self.assertIn('"a\\nb" → "a\\nc"', text)


class HtmlRenderTests(RenderTestCase):
    def test_document_is_self_contained(self):
        html = render_html(self.sample_diff())
        self.assertTrue(html.startswith("<!DOCTYPE html>"))
        self.assertIn('<meta charset="utf-8">', html)
        self.assertNotIn("<script", html.lower())
        self.assertNotIn("http://", html)
        self.assertNotIn("https://", html)
        self.assertNotIn("<link", html.lower())
        self.assertNotIn("src=", html.lower())

    def test_contains_expected_structure(self):
        html = render_html(self.sample_diff())
        self.assertIn("cell-modified", html)
        self.assertIn("row-added", html)
        self.assertIn("row-removed", html)
        self.assertIn("Rows matched by key column", html)
        self.assertIn("New thing", html)
        self.assertIn("Doohickey", html)
        self.assertIn("was ", html)  # old value under a modified cell
        self.assertIn('id="sheet-1"', html)
        self.assertIn('id="sheet-2"', html)
        self.assertIn("1 unchanged sheet", html)
        self.assertIn("Unchanged", html)
        self.assertIn("fx", html)

    def test_escapes_untrusted_content(self):
        old = self.build("a.xlsx", [("S", {"A1": "<script>alert('x')</script>", "B1": "ok"})])
        new = self.build("b.xlsx", [("S", {"A1": "<img src=x onerror=alert(1)>", "B1": "ok & fine"})])
        html = render_html(diff_workbooks(old, new))
        self.assertNotIn("<script>alert", html)
        self.assertNotIn("<img src=x", html)
        self.assertIn("&lt;script&gt;alert(", html)
        self.assertIn("&lt;img src=x onerror=alert(1)&gt;", html)
        self.assertIn("ok &amp; fine", html)

    def test_identical_workbooks(self):
        old = self.build("a.xlsx", [("S", {"A1": 1})])
        new = self.build("b.xlsx", [("S", {"A1": 1})])
        html = render_html(diff_workbooks(old, new))
        self.assertIn("No differences", html)
        self.assertIn("unchanged sheet", html)

    def test_added_and_removed_sheet_previews(self):
        old = self.build("a.xlsx", [("Keep", {"A1": 1}), ("Gone", {"A1": 2, "A2": 3})], sheet_ids=["1", "2"])
        new = self.build("b.xlsx", [("Keep", {"A1": 1}), ("Fresh", {"A1": 4, "B1": 5})], sheet_ids=["1", "3"])
        html = render_html(diff_workbooks(old, new))
        self.assertIn('class="badge added"', html)
        self.assertIn('class="badge removed"', html)
        self.assertIn("Fresh", html)
        self.assertIn("Gone", html)

    def test_positional_sheet_renders_context_rows(self):
        old = self.build("a.xlsx", [("S", {"A1": "k", "A2": "v", "A3": 1, "A4": 2, "A5": 3})])
        new = self.build("b.xlsx", [("S", {"A1": "k", "A2": "v", "A3": 1, "A4": 20, "A5": 3})])
        html = render_html(diff_workbooks(old, new))
        self.assertIn("cell-modified", html)
        self.assertIn("Compared cell by cell", html)
        # Context rows (3 and 5) are rendered next to the changed row 4.
        self.assertIn('<th class="rowno">3</th>', html)
        self.assertIn('<th class="rowno">4</th>', html)
        self.assertIn('<th class="rowno">5</th>', html)

    def test_large_key_diff_is_truncated(self):
        old_rows = [(i, "old%d" % i, i, i * 2) for i in range(1, 600)]
        new_rows = [(i, "new%d" % i, i, i * 2) for i in range(1, 600)]
        old = self.build("a.xlsx", [("T", _table(old_rows))])
        new = self.build("b.xlsx", [("T", _table(new_rows))])
        html = render_html(diff_workbooks(old, new))
        self.assertIn("Showing the first 400 changed rows", html)
        self.assertLess(html.count('<tr class="row-modified">'), 401)


class TextconvTests(RenderTestCase):
    def test_canonical_output(self):
        wb = self.build(
            "book.xlsx",
            [
                (
                    "Sheet1",
                    {
                        "B2": 42,
                        "A1": "Name",
                        "A2": "Widget",
                        "C1": Formula("SUM(B1:B2)", cached=42),
                        "D2": Formula("A2&\"!\"", cached="Widget!", cached_type="str"),
                        "E2": True,
                    },
                ),
                ("Empty", {}),
                (
                    "Shared",
                    {
                        "A2": 2,
                        "A3": 3,
                        "B2": SharedMaster("A2*2", "0", "B2:B3", cached=4),
                        "B3": SharedChild("0", cached=6),
                    },
                ),
            ],
        )
        text = render_textconv(wb)
        expected = "\n".join(
            [
                "[Sheet1]",
                'A1: "Name"',
                "C1: =SUM(B1:B2)",
                'A2: "Widget"',
                "B2: 42",
                'D2: =A2&"!"',
                "E2: TRUE",
                "",
                "[Empty]",
                "",
                "[Shared]",
                "A2: 2",
                "B2: =A2*2",
                "A3: 3",
                "B3: =A3*2",
            ]
        ) + "\n"
        self.assertEqual(text, expected)
        # Deterministic across calls.
        self.assertEqual(render_textconv(wb), text)

    def test_derived_cells_are_skipped(self):
        wb = self.build(
            "book.xlsx",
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
            ],
        )
        text = render_textconv(wb)
        self.assertIn("B2: =A2:A3*2", text)
        self.assertNotIn("B3:", text)

    def test_formula_cached_value_changes_do_not_change_text(self):
        a = self.build("a.xlsx", [("S", {"A1": Formula("1+1", cached=2)})])
        b = self.build("b.xlsx", [("S", {"A1": Formula("1+1", cached=999)})])
        self.assertEqual(render_textconv(a), render_textconv(b))


if __name__ == "__main__":
    unittest.main()
