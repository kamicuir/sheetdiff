import datetime as dt
import os
import sys
import unittest
from pathlib import Path
from unittest import mock

from scripts import cadence, notify_issue, scheduled_audit

ROOT = Path(__file__).resolve().parent.parent


class CadenceTests(unittest.TestCase):
    def utc(self, *args):
        return dt.datetime(*args, tzinfo=dt.timezone.utc)

    def test_parse_time_handles_zulu_and_offsets(self):
        self.assertEqual(cadence.parse_time("2026-12-19T06:50:08Z"), self.utc(2026, 12, 19, 6, 50, 8))
        self.assertEqual(cadence.parse_time("2026-12-19T14:50:08+08:00"), self.utc(2026, 12, 19, 6, 50, 8))

    def test_manual_dispatch_always_runs(self):
        run, reason = cadence.decide(self.utc(2026, 12, 19, 2, 0), self.utc(2026, 12, 19, 1, 0), force=True)
        self.assertTrue(run)
        self.assertIn("manual dispatch", reason)

    def test_first_scheduled_run_runs(self):
        run, reason = cadence.decide(self.utc(2026, 12, 19, 2, 0), None)
        self.assertTrue(run)
        self.assertIn("first audit", reason)

    def test_skips_before_interval(self):
        now = self.utc(2026, 12, 20, 2, 0)
        for hours in (1, 24, 48, 59):
            run, reason = cadence.decide(now, now - dt.timedelta(hours=hours))
            self.assertFalse(run, "should skip after %d h" % hours)
            self.assertIn("skipping", reason)

    def test_runs_after_interval(self):
        now = self.utc(2026, 12, 22, 2, 0)
        for hours in (60, 72, 96):
            run, _ = cadence.decide(now, now - dt.timedelta(hours=hours))
            self.assertTrue(run, "should run after %d h" % hours)

    def test_three_day_cadence_on_daily_checks(self):
        # Simulate daily checks at 02:00 UTC starting from the first run.
        t = self.utc(2026, 12, 1, 2, 0)
        last_success = None
        runs = []
        for day in range(15):
            now = t + dt.timedelta(days=day)
            run, _ = cadence.decide(now, last_success)
            if run:
                runs.append(day)
                last_success = now
        self.assertEqual(runs, [0, 3, 6, 9, 12])


class AuditHelperTests(unittest.TestCase):
    def test_classify_http_status(self):
        self.assertEqual(scheduled_audit.classify_http_status(200), "pass")
        self.assertEqual(scheduled_audit.classify_http_status(302), "pass")
        self.assertEqual(scheduled_audit.classify_http_status(404), "fail")
        self.assertEqual(scheduled_audit.classify_http_status(410), "fail")
        self.assertEqual(scheduled_audit.classify_http_status(429), "warn")
        self.assertEqual(scheduled_audit.classify_http_status(503), "warn")
        self.assertEqual(scheduled_audit.classify_http_status(0), "warn")

    def test_extract_readme_targets(self):
        markdown = "\n".join(
            [
                "[![CI](https://github.com/o/r/actions/workflows/ci.yml/badge.svg)](https://github.com/o/r/actions/workflows/ci.yml)",
                "![Python](https://img.shields.io/badge/python-3.13-blue)",
                "<img src=\"docs/screenshot.png\" alt=\"demo\">",
                "[Quick start](#quick-start) · [License](LICENSE) · [mail](mailto:a@b.c)",
                "[badge link](https://github.com/o/r/actions/workflows/ci.yml)",
                "[nested relative](docs/demo-report.html#top)",
            ]
        )
        external, relative = scheduled_audit.extract_readme_targets(markdown)
        self.assertEqual(
            external,
            [
                "https://github.com/o/r/actions/workflows/ci.yml/badge.svg",
                "https://github.com/o/r/actions/workflows/ci.yml",
                "https://img.shields.io/badge/python-3.13-blue",
            ],
        )
        # Markdown targets are collected first, then HTML attributes.
        self.assertEqual(relative, ["LICENSE", "docs/demo-report.html", "docs/screenshot.png"])

    def test_parse_unittest_count(self):
        self.assertEqual(scheduled_audit.parse_unittest_count("Ran 129 tests in 5.4s\n\nOK"), 129)
        self.assertEqual(scheduled_audit.parse_unittest_count("Ran 1 test in 0.1s"), 1)
        self.assertEqual(scheduled_audit.parse_unittest_count("no summary"), 0)

    @unittest.skipUnless(hasattr(sys, "stdlib_module_names"), "stdlib_module_names requires Python 3.10+")
    def test_find_nonstdlib_imports(self):
        source = "\n".join(
            [
                "from __future__ import annotations",
                "import os, json",
                "from typing import List",
                "from . import sibling",
                "from .xlsx import Cell",
                "import requests",
                "from yaml import safe_load",
            ]
        )
        self.assertEqual(scheduled_audit.find_nonstdlib_imports(source), ["requests", "yaml"])

    @unittest.skipUnless(hasattr(sys, "stdlib_module_names"), "stdlib_module_names requires Python 3.10+")
    def test_package_has_only_stdlib_imports(self):
        offenders = {}
        for path in sorted((ROOT / "sheetdiff").glob("*.py")):
            bad = scheduled_audit.find_nonstdlib_imports(path.read_text(encoding="utf-8"), path.name)
            if bad:
                offenders[path.name] = bad
        self.assertEqual(offenders, {})

    def test_summarise(self):
        def check(status):
            return scheduled_audit.CheckResult("id", "title", status, "detail")

        self.assertEqual(scheduled_audit.summarise([check("pass"), check("pass")])[0], "passed")
        self.assertEqual(scheduled_audit.summarise([check("pass"), check("warn")])[0], "passed_with_warnings")
        self.assertEqual(scheduled_audit.summarise([check("pass"), check("warn"), check("fail")])[0], "failed")
        status, summary = scheduled_audit.summarise([check("pass"), check("warn"), check("fail")])
        self.assertEqual(summary, {"total": 3, "passed": 1, "warnings": 1, "failed": 1})

    def test_render_markdown_escapes_table_cells(self):
        report = {
            "status": "failed",
            "generated_at": "2026-12-19T07:00:00Z",
            "commit": "abc1234",
            "run_url": "https://github.com/o/r/actions/runs/1",
            "python": "3.13.1",
            "summary": {"total": 2, "passed": 1, "warnings": 0, "failed": 1},
            "snapshot": {"stars": 0, "ci": {"conclusion": "success", "head_sha": "abc1234"}},
            "checks": [
                {"id": "a", "title": "Unit tests", "status": "pass", "detail": "all good"},
                {"id": "b", "title": "Links", "status": "fail", "detail": "a|b\nsecond line"},
            ],
        }
        markdown = scheduled_audit.render_markdown(report)
        self.assertIn("# sheetdiff scheduled audit: failed", markdown)
        self.assertIn("| Unit tests | PASS | all good |", markdown)
        self.assertIn("| Links | FAIL | a\\|b second line |", markdown)
        self.assertIn("**Summary: 1 passed, 0 warnings, 1 failed (of 2 checks).**", markdown)
        self.assertIn("ci: success (abc1234)", markdown)


class NotifyIssueTests(unittest.TestCase):
    def sample_report(self):
        return {
            "generated_at": "2026-12-19T07:00:00Z",
            "commit": "abc1234",
            "checks": [
                {"id": "tests", "title": "Unit tests", "status": "pass", "detail": "ok"},
                {"id": "pages_live", "title": "GitHub Pages demo is live", "status": "fail", "detail": "HTTP 404"},
                {"id": "readme_links", "title": "README links", "status": "warn", "detail": "rate limited"},
            ],
        }

    def test_failure_body_mentions_owner_and_failed_checks(self):
        with mock.patch.dict(os.environ, {"GH_REPO": "kamicuir/sheetdiff"}):
            body = notify_issue.failure_body(self.sample_report(), "https://github.com/kamicuir/sheetdiff/actions/runs/9")
        self.assertIn("@kamicuir", body)
        self.assertIn("https://github.com/kamicuir/sheetdiff/actions/runs/9", body)
        self.assertIn("**GitHub Pages demo is live** — HTTP 404", body)
        self.assertIn("- README links — rate limited", body)
        self.assertNotIn("Unit tests", body)

    def test_failure_body_without_report(self):
        with mock.patch.dict(os.environ, {"GH_REPO": "kamicuir/sheetdiff"}):
            body = notify_issue.failure_body(None, "")
        self.assertIn("No audit report was produced", body)

    def test_failure_comment_lists_failed_checks(self):
        comment = notify_issue.failure_comment(self.sample_report(), "https://run")
        self.assertIn("Another scheduled audit failure: https://run", comment)
        self.assertIn("**GitHub Pages demo is live** — HTTP 404", comment)
        self.assertNotIn("README links", comment)

    def test_load_report_handles_missing_and_invalid(self):
        self.assertIsNone(notify_issue.load_report(None))
        self.assertIsNone(notify_issue.load_report(str(ROOT / "does-not-exist.json")))


if __name__ == "__main__":
    unittest.main()
