import contextlib
import io
import json
import os
import subprocess
import sys
import tempfile
import unittest

from sheetdiff.cli import main
from tests.xlsx_builder import build_xlsx

PROJECT_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


class CliTestCase(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self._tmp.cleanup)
        self.dir = self._tmp.name
        self.old = os.path.join(self.dir, "old.xlsx")
        self.new = os.path.join(self.dir, "new.xlsx")

    def write_pair(self, old_sheets, new_sheets, **kwargs):
        build_xlsx(self.old, old_sheets, **kwargs)
        build_xlsx(self.new, new_sheets, **kwargs)

    def run_cli(self, *args):
        stdout, stderr = io.StringIO(), io.StringIO()
        code = 0
        with contextlib.redirect_stdout(stdout), contextlib.redirect_stderr(stderr):
            try:
                code = main(list(args))
            except SystemExit as exc:
                code = exc.code if isinstance(exc.code, int) else 1
        return code, stdout.getvalue(), stderr.getvalue()

    def simple_pair(self):
        old = [("S", {"A1": "id", "B1": "v", "A2": 1, "B2": "a", "A3": 2, "B3": "b"})]
        new = [("S", {"A1": "id", "B1": "v", "A2": 1, "B2": "a", "A3": 2, "B3": "c"})]
        self.write_pair(old, new)


class ExitCodeTests(CliTestCase):
    def test_identical_exits_zero(self):
        self.write_pair([("S", {"A1": 1})], [("S", {"A1": 1})])
        code, out, err = self.run_cli(self.old, self.new)
        self.assertEqual(code, 0)
        self.assertIn("No differences", out)
        self.assertEqual(err, "")

    def test_differences_exit_one(self):
        self.simple_pair()
        code, out, err = self.run_cli(self.old, self.new)
        self.assertEqual(code, 1)
        self.assertIn("B3", out)
        self.assertEqual(err, "")

    def test_missing_file_exits_two(self):
        self.simple_pair()
        code, out, err = self.run_cli(os.path.join(self.dir, "missing.xlsx"), self.new)
        self.assertEqual(code, 2)
        self.assertEqual(out, "")
        self.assertIn("sheetdiff: error: file not found", err)

    def test_duplicate_key_exits_two(self):
        self.write_pair(
            [("T", {"A1": "id", "B1": "v", "A2": 1, "B2": "a", "A3": 2, "B3": "b"})],
            [("T", {"A1": "id", "B1": "v", "A2": 1, "B2": "a", "A3": 1, "B3": "b"})],
        )
        code, out, err = self.run_cli(self.old, self.new, "--key", "A")
        self.assertEqual(code, 2)
        self.assertIn("duplicate key", err)

    def test_wrong_number_of_files(self):
        code, out, err = self.run_cli(self.old)
        self.assertEqual(code, 2)
        self.assertIn("expected exactly two workbooks", err)

    def test_invalid_key_column(self):
        self.simple_pair()
        code, out, err = self.run_cli(self.old, self.new, "--key", "12")
        self.assertEqual(code, 2)
        self.assertIn("--key expects a column letter", err)


class OutputModeTests(CliTestCase):
    def test_quiet_prints_nothing_but_keeps_exit_code(self):
        self.simple_pair()
        code, out, err = self.run_cli(self.old, self.new, "--quiet")
        self.assertEqual(code, 1)
        self.assertEqual(out, "")
        self.assertEqual(err, "")

    def test_json_output(self):
        self.simple_pair()
        code, out, err = self.run_cli(self.old, self.new, "--format", "json")
        self.assertEqual(code, 1)
        payload = json.loads(out)
        self.assertFalse(payload["identical"])
        self.assertEqual(payload["summary"]["cells_modified"], 1)
        self.assertEqual(payload["sheets"][0]["alignment"], "key")
        self.assertEqual(payload["sheets"][0]["cells"][0]["ref"], "B3")
        self.assertEqual(payload["sheets"][0]["cells"][0]["new"]["value"], "c")

    def test_html_output_file(self):
        self.simple_pair()
        report = os.path.join(self.dir, "report.html")
        code, out, err = self.run_cli(self.old, self.new, "-f", "html", "-o", report)
        self.assertEqual(code, 1)
        self.assertEqual(out, "")
        with open(report, "r", encoding="utf-8") as fh:
            html = fh.read()
        self.assertTrue(html.startswith("<!DOCTYPE html>"))
        self.assertIn("cell-modified", html)

    def test_output_file_for_text(self):
        self.simple_pair()
        report = os.path.join(self.dir, "report.txt")
        code, out, err = self.run_cli(self.old, self.new, "-o", report)
        self.assertEqual(code, 1)
        self.assertEqual(out, "")
        with open(report, "r", encoding="utf-8") as fh:
            text = fh.read()
        self.assertIn("→", text)
        self.assertNotIn("\x1b[", text)

    def test_unwritable_output(self):
        self.simple_pair()
        target = os.path.join(self.dir, "no-such-dir", "report.html")
        code, out, err = self.run_cli(self.old, self.new, "-f", "html", "-o", target)
        self.assertEqual(code, 2)
        self.assertIn("cannot write", err)

    def test_colour_flags(self):
        self.simple_pair()
        code, out, _ = self.run_cli(self.old, self.new, "--color", "always")
        self.assertIn("\x1b[", out)
        code, out, _ = self.run_cli(self.old, self.new, "--color", "never")
        self.assertNotIn("\x1b[", out)

    def test_version(self):
        code, out, err = self.run_cli("--version")
        self.assertEqual(code, 0)
        self.assertTrue(out.startswith("sheetdiff "))

    def test_help(self):
        code, out, err = self.run_cli("--help")
        self.assertEqual(code, 0)
        self.assertIn("Semantic diff for Excel", out)


class OptionTests(CliTestCase):
    def test_key_option_and_no_align(self):
        old = [("T", {"A1": "id", "B1": "v", "A2": 1, "B2": "a", "A3": 2, "B3": "b"})]
        new = [("T", {"A1": "id", "B1": "v", "A2": 1, "B2": "a", "A3": 3, "B3": "b"})]
        self.write_pair(old, new)
        code, out, _ = self.run_cli(self.old, self.new, "--key", "A")
        self.assertEqual(code, 1)
        self.assertIn("rows matched by key column A", out)
        self.assertIn("1 row added", out)
        self.assertIn("1 row removed", out)

        code, out, _ = self.run_cli(self.old, self.new, "--no-align")
        self.assertEqual(code, 1)
        self.assertNotIn("rows matched by key column", out)
        self.assertIn("A3  2 → 3", out)

    def test_textconv_mode(self):
        self.write_pair([("S", {"A1": "Name", "B1": 7})], [("S", {"A1": "Name", "B1": 7})])
        code, out, err = self.run_cli("--textconv", self.old)
        self.assertEqual(code, 0)
        self.assertEqual(out, '[S]\nA1: "Name"\nB1: 7\n')
        self.assertEqual(err, "")

    def test_textconv_rejects_extra_files(self):
        self.simple_pair()
        code, out, err = self.run_cli("--textconv", self.old, self.new)
        self.assertEqual(code, 2)
        self.assertIn("--textconv takes a single FILE", err)

    def test_textconv_error(self):
        code, out, err = self.run_cli("--textconv", os.path.join(self.dir, "missing.xlsx"))
        self.assertEqual(code, 2)
        self.assertIn("file not found", err)


class SubprocessTests(CliTestCase):
    def test_module_entry_point_emits_utf8(self):
        self.simple_pair()
        env = dict(os.environ)
        env["PYTHONPATH"] = PROJECT_ROOT + os.pathsep + env.get("PYTHONPATH", "")
        proc = subprocess.run(
            [sys.executable, "-m", "sheetdiff", self.old, self.new],
            cwd=PROJECT_ROOT,
            env=env,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            timeout=60,
        )
        self.assertEqual(proc.returncode, 1, proc.stderr.decode("utf-8", "replace"))
        out = proc.stdout.decode("utf-8")
        self.assertIn("→", out)
        self.assertEqual(proc.stderr, b"")


if __name__ == "__main__":
    unittest.main()
