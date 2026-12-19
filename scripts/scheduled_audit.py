#!/usr/bin/env python3
"""Scheduled cloud audit for the sheetdiff repository.

Runs inside GitHub Actions on Python 3.13 with the standard library only.
It re-runs the project's existing verification logic (unit tests, bundled
example in every output format, textconv determinism, wheel packaging,
zero-dependency guarantee) and checks the public footprint of the repository
(metadata, CI status, latest release, live Pages demo, README links).

A JSON and a Markdown report are written to ``--report-dir``.  Exit code 0
means no failed checks (warnings are allowed); exit code 1 means at least one
check failed.  Network checks retry transient failures with backoff; the
workflow retries the whole script up to three times.
"""

from __future__ import annotations

import argparse
import ast
import datetime as dt
import json
import os
import re
import subprocess
import sys
import tempfile
import time
import urllib.error
import urllib.request
import zipfile
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Callable, Dict, List, Optional, Sequence, Tuple

ROOT = Path(__file__).resolve().parent.parent
DEFAULT_REPO = "kamicuir/sheetdiff"
DEFAULT_HOMEPAGE = "https://kamicuir.github.io/sheetdiff/"
# Baseline for the test suite; adding tests is fine, removing them is a failure.
DEFAULT_MIN_TESTS = 130

EXPECTED_EXAMPLE_SUMMARY = {
    "sheets_total": 5,
    "sheets_changed": 4,
    "sheets_added": 1,
    "sheets_removed": 0,
    "sheets_renamed": 1,
    "sheets_modified": 2,
    "sheets_unchanged": 1,
    "cells_added": 6,
    "cells_removed": 0,
    "cells_modified": 8,
    "formula_changes": 1,
    "rows_added": 1,
    "rows_removed": 1,
}

_MD_TARGET_RE = re.compile(r"\]\(([^)\s]+)(?:\s+\"[^\"]*\")?\)")
_HTML_ATTR_RE = re.compile(r"""(?:src|href)=["']([^"']+)["']""")
_TEST_COUNT_RE = re.compile(r"Ran (\d+) tests?")


@dataclass
class CheckResult:
    id: str
    title: str
    status: str  # "pass" | "warn" | "fail"
    detail: str


# ---------------------------------------------------------------------------
# Pure helpers (covered by tests/test_automation.py)
# ---------------------------------------------------------------------------


def classify_http_status(code: int) -> str:
    """Map an HTTP status to pass / warn / fail."""
    if 200 <= code < 400:
        return "pass"
    if code in (404, 410):
        return "fail"
    # 0 (network error), 429 (rate limit), 5xx and other codes are transient.
    return "warn"


def extract_readme_targets(markdown: str) -> Tuple[List[str], List[str]]:
    """Return ``(external_urls, relative_paths)`` referenced by a README."""
    targets = _MD_TARGET_RE.findall(markdown) + _HTML_ATTR_RE.findall(markdown)
    external: List[str] = []
    relative: List[str] = []
    for raw in targets:
        target = raw.strip().strip("<>")
        if not target or target.startswith("#") or target.startswith(("mailto:", "tel:")):
            continue
        if target.startswith(("http://", "https://")):
            if target not in external:
                external.append(target)
            continue
        path = target.split("#", 1)[0].split("?", 1)[0]
        if path and path not in relative:
            relative.append(path)
    return external, relative


def parse_unittest_count(output: str) -> int:
    match = _TEST_COUNT_RE.search(output or "")
    return int(match.group(1)) if match else 0


def find_nonstdlib_imports(source: str, filename: str = "<string>") -> List[str]:
    """Return third-party top-level imports found in *source*.

    Requires ``sys.stdlib_module_names`` (Python 3.10+); returns an empty list
    on older interpreters where the check cannot be performed.
    """
    stdlib = getattr(sys, "stdlib_module_names", None)
    if stdlib is None:
        return []
    tree = ast.parse(source, filename=filename)
    bad = set()
    for node in ast.walk(tree):
        if isinstance(node, ast.Import):
            for alias in node.names:
                top = alias.name.split(".")[0]
                if top not in stdlib and top != "sheetdiff":
                    bad.add(top)
        elif isinstance(node, ast.ImportFrom):
            if node.level:
                continue
            top = (node.module or "").split(".")[0]
            if top and top not in stdlib and top != "sheetdiff":
                bad.add(top)
    return sorted(bad)


def summarise(checks: Sequence[CheckResult]) -> Tuple[str, Dict[str, int]]:
    passed = sum(1 for c in checks if c.status == "pass")
    warnings = sum(1 for c in checks if c.status == "warn")
    failed = sum(1 for c in checks if c.status == "fail")
    summary = {"total": len(checks), "passed": passed, "warnings": warnings, "failed": failed}
    if failed:
        status = "failed"
    elif warnings:
        status = "passed_with_warnings"
    else:
        status = "passed"
    return status, summary


def render_markdown(report: dict) -> str:
    summary = report["summary"]
    lines = ["# sheetdiff scheduled audit: %s" % report["status"].replace("_", " "), ""]
    lines.append("- Generated: %s" % report["generated_at"])
    lines.append("- Commit: `%s`" % report.get("commit", "unknown"))
    if report.get("run_url"):
        lines.append("- Workflow run: %s" % report["run_url"])
    lines.append("- Python: %s" % report.get("python", ""))
    snapshot = report.get("snapshot") or {}
    if snapshot:
        bits = []
        for key in ("stars", "forks", "open_issues", "topics", "latest_release", "ci"):
            if key not in snapshot:
                continue
            value = snapshot[key]
            if key == "ci" and isinstance(value, dict):
                value = "%s (%s)" % (value.get("conclusion") or value.get("status"), value.get("head_sha", ""))
            bits.append("%s: %s" % (key, value))
        lines.append("- Snapshot: " + ", ".join(bits))
    lines += ["", "| Check | Result | Detail |", "|---|---|---|"]
    for check in report["checks"]:
        lines.append(
            "| %s | %s | %s |"
            % (_md_cell(check["title"]), check["status"].upper(), _md_cell(check["detail"]))
        )
    lines += [
        "",
        "**Summary: %d passed, %d warnings, %d failed (of %d checks).**"
        % (summary["passed"], summary["warnings"], summary["failed"], summary["total"]),
        "",
    ]
    return "\n".join(lines)


def _md_cell(text: object) -> str:
    return str(text).replace("|", "\\|").replace("\n", " ")


# ---------------------------------------------------------------------------
# Subprocess / HTTP helpers
# ---------------------------------------------------------------------------


def run_cmd(args: Sequence[object], cwd: Path = ROOT, timeout: int = 300) -> subprocess.CompletedProcess:
    cmd = [str(a) for a in args]
    try:
        return subprocess.run(
            cmd,
            cwd=str(cwd),
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=timeout,
        )
    except subprocess.TimeoutExpired as exc:
        raise RuntimeError("command timed out after %ss: %s" % (timeout, " ".join(cmd))) from exc


def _tail(text: str, lines: int = 4) -> str:
    rows = [row for row in (text or "").strip().splitlines() if row.strip()]
    return " / ".join(rows[-lines:])[:400]


def http_get(
    url: str,
    token: Optional[str] = None,
    attempts: int = 3,
    timeout: float = 25.0,
) -> Tuple[int, bytes, Dict[str, str]]:
    """GET *url*, retrying network errors, 429 and 5xx with short backoff.

    The token is only ever sent to ``api.github.com``.
    """
    headers = {"User-Agent": "sheetdiff-scheduled-audit", "Accept": "*/*"}
    if url.startswith("https://api.github.com/"):
        headers["Accept"] = "application/vnd.github+json"
        headers["X-GitHub-Api-Version"] = "2022-11-28"
        if token:
            headers["Authorization"] = "Bearer " + token
    last: Tuple[int, bytes, Dict[str, str]] = (0, b"", {})
    for attempt in range(1, attempts + 1):
        request = urllib.request.Request(url, headers=headers, method="GET")
        try:
            with urllib.request.urlopen(request, timeout=timeout) as response:
                return response.status, response.read(), {k.lower(): v for k, v in response.headers.items()}
        except urllib.error.HTTPError as exc:
            try:
                body = exc.read()
            except Exception:
                body = b""
            last = (exc.code, body, {k.lower(): v for k, v in (exc.headers or {}).items()})
            if exc.code not in (429, 500, 502, 503, 504):
                return last
        except (urllib.error.URLError, TimeoutError, OSError) as exc:
            last = (0, str(exc).encode("utf-8", "replace"), {})
        if attempt < attempts:
            delay = 1.5 * attempt
            retry_after = last[2].get("retry-after")
            if retry_after and retry_after.isdigit():
                delay = max(delay, min(float(retry_after), 10.0))
            time.sleep(delay)
    return last


# ---------------------------------------------------------------------------
# Audit
# ---------------------------------------------------------------------------


class Audit:
    def __init__(self, repo: str, homepage: str, token: Optional[str], min_tests: int) -> None:
        self.repo = repo
        self.homepage = homepage.rstrip("/") + "/"
        self.token = token
        self.min_tests = min_tests
        self.checks: List[CheckResult] = []
        self.snapshot: Dict[str, object] = {}

    # -- infrastructure -----------------------------------------------------

    def _run(self, check_id: str, title: str, func: Callable[[], Tuple[str, str]]) -> None:
        try:
            status, detail = func()
        except Exception as exc:  # a crashing check is a failed check, not a crashed audit
            status, detail = "fail", "check crashed: %s: %s" % (type(exc).__name__, exc)
        self.checks.append(CheckResult(id=check_id, title=title, status=status, detail=detail))
        print("[%s] %s: %s" % (status.upper(), check_id, detail), flush=True)

    def _api(self, path: str) -> dict:
        code, body, _ = http_get("https://api.github.com" + path, token=self.token)
        if code != 200:
            raise RuntimeError("GitHub API %s returned HTTP %d" % (path, code))
        return json.loads(body.decode("utf-8"))

    # -- local checks: existing project verification logic -------------------

    def check_tests(self) -> Tuple[str, str]:
        proc = run_cmd([sys.executable, "-m", "unittest", "discover"], timeout=300)
        output = (proc.stdout or "") + (proc.stderr or "")
        count = parse_unittest_count(output)
        if proc.returncode != 0:
            return "fail", "unit tests failed (exit %d): %s" % (proc.returncode, _tail(output))
        if count < self.min_tests:
            return "fail", "only %d tests ran (expected at least %d)" % (count, self.min_tests)
        return "pass", "%d unit tests passed (baseline %d)" % (count, self.min_tests)

    def check_readme_example(self) -> Tuple[str, str]:
        proc = run_cmd(
            [sys.executable, "-m", "sheetdiff", "examples/before.xlsx", "examples/after.xlsx", "--color", "never"]
        )
        readme = (ROOT / "README.md").read_text(encoding="utf-8")
        match = re.search(r"```text\n(.*?)```", readme, re.S)
        if not match:
            return "fail", "no ```text example block found in README.md"
        if proc.returncode != 1:
            return "fail", "expected exit code 1 for the bundled example, got %d" % proc.returncode
        if proc.stdout != match.group(1):
            return "fail", "README example output drifted from the real CLI output: %s" % _first_line_diff(
                match.group(1), proc.stdout
            )
        return "pass", "README example output matches the CLI output line for line"

    def check_example_json(self) -> Tuple[str, str]:
        proc = run_cmd(
            [sys.executable, "-m", "sheetdiff", "examples/before.xlsx", "examples/after.xlsx", "--format", "json"]
        )
        if proc.returncode != 1:
            return "fail", "expected exit code 1 for --format json, got %d" % proc.returncode
        payload = json.loads(proc.stdout)
        summary = payload.get("summary") or {}
        diffs = [
            "%s: %r != %r" % (key, summary.get(key), expected)
            for key, expected in EXPECTED_EXAMPLE_SUMMARY.items()
            if summary.get(key) != expected
        ]
        if diffs:
            return "fail", "JSON summary changed: " + "; ".join(diffs)
        if payload.get("identical") is not False:
            return "fail", "JSON payload reports identical=%r for different workbooks" % payload.get("identical")
        sheets = {sheet.get("name"): sheet for sheet in payload.get("sheets", [])}
        orders = sheets.get("Orders") or {}
        if orders.get("alignment") != "key" or orders.get("key_column") != "A" or orders.get("status") != "modified":
            return "fail", "Orders sheet no longer matches the key-aligned regression baseline"
        notes = sheets.get("Notes") or {}
        if notes.get("status") != "renamed" or notes.get("renamed_from") != "Readme":
            return "fail", "Notes sheet rename is no longer detected"
        if (sheets.get("Changelog") or {}).get("status") != "added":
            return "fail", "Changelog sheet is no longer reported as added"
        return "pass", "JSON summary and sheet events match the regression baseline (8 cells modified, 1 formula change, 1 row added, 1 row removed)"

    def check_example_html(self) -> Tuple[str, str]:
        with tempfile.TemporaryDirectory(prefix="sheetdiff-audit-") as tmp:
            report = Path(tmp) / "report.html"
            proc = run_cmd(
                [
                    sys.executable, "-m", "sheetdiff", "examples/before.xlsx", "examples/after.xlsx",
                    "--format", "html", "--output", str(report),
                ]
            )
            if proc.returncode != 1:
                return "fail", "expected exit code 1 for --format html, got %d" % proc.returncode
            if not report.exists():
                return "fail", "HTML report file was not written"
            size_bytes = report.stat().st_size
            html = report.read_text(encoding="utf-8")
        problems = []
        if not html.startswith("<!DOCTYPE html>"):
            problems.append("missing doctype")
        if "cell-modified" not in html or "row-added" not in html:
            problems.append("diff markers missing")
        if "<script" in html.lower():
            problems.append("contains scripts")
        if "http://" in html or "https://" in html:
            problems.append("contains external URLs")
        if size_bytes < 10000:
            problems.append("suspiciously small (%d bytes)" % size_bytes)
        if problems:
            return "fail", "HTML report regression: " + "; ".join(problems)
        return "pass", "HTML report is self-contained (no scripts, no external URLs, %d bytes)" % size_bytes

    def check_textconv(self) -> Tuple[str, str]:
        first = run_cmd([sys.executable, "-m", "sheetdiff", "--textconv", "examples/before.xlsx"])
        second = run_cmd([sys.executable, "-m", "sheetdiff", "--textconv", "examples/before.xlsx"])
        if first.returncode != 0:
            return "fail", "--textconv exited %d: %s" % (first.returncode, _tail(first.stderr))
        if first.stdout != second.stdout:
            return "fail", "--textconv output is not deterministic"
        if not first.stdout.startswith("[Orders]\n") or 'A1: "id"' not in first.stdout:
            return "fail", "--textconv output does not start with the expected [Orders] section"
        return "pass", "--textconv output is deterministic and matches the expected format (%d lines)" % len(first.stdout.splitlines())

    def check_packaging(self) -> Tuple[str, str]:
        with tempfile.TemporaryDirectory(prefix="sheetdiff-wheel-") as tmp:
            proc = run_cmd(
                [
                    sys.executable, "-m", "pip", "wheel", "--no-deps", "--disable-pip-version-check",
                    "--wheel-dir", tmp, str(ROOT),
                ],
                timeout=300,
            )
            if proc.returncode != 0:
                return "fail", "pip wheel failed: " + _tail((proc.stderr or "") + (proc.stdout or ""))
            wheels = sorted(Path(tmp).glob("sheetdiff-*.whl"))
            if not wheels:
                return "fail", "pip wheel produced no sheetdiff wheel"
            wheel = wheels[0]
            with zipfile.ZipFile(wheel) as archive:
                names = archive.namelist()
                metadata = next((n for n in names if n.endswith(".dist-info/METADATA")), None)
                entry_points = next((n for n in names if n.endswith(".dist-info/entry_points.txt")), None)
                if metadata is None:
                    return "fail", "wheel has no METADATA"
                meta_text = archive.read(metadata).decode("utf-8", "replace")
                ep_text = archive.read(entry_points).decode("utf-8", "replace") if entry_points else ""
        if "Requires-Dist:" in meta_text:
            return "fail", "wheel declares runtime dependencies"
        if "sheetdiff = sheetdiff.cli:main" not in ep_text:
            return "fail", "wheel does not expose the sheetdiff console script"
        if "sheetdiff/cli.py" not in names:
            return "fail", "wheel does not contain sheetdiff/cli.py"
        return "pass", "wheel %s builds without dependencies and exposes the sheetdiff console script" % wheel.name

    def check_zero_dependencies(self) -> Tuple[str, str]:
        import tomllib  # Python 3.11+; the audit workflow runs on 3.13

        pyproject = (ROOT / "pyproject.toml").read_text(encoding="utf-8")
        data = tomllib.loads(pyproject)
        dependencies = data.get("project", {}).get("dependencies", [])
        if dependencies:
            return "fail", "pyproject.toml declares dependencies: %r" % (dependencies,)
        offenders: List[str] = []
        for path in sorted((ROOT / "sheetdiff").glob("*.py")):
            for module in find_nonstdlib_imports(path.read_text(encoding="utf-8"), path.name):
                offenders.append("%s: %s" % (path.name, module))
        if offenders:
            return "fail", "non-stdlib imports found: " + ", ".join(offenders)
        return "pass", "no dependencies declared and every package import is part of the standard library"

    # -- remote checks: public footprint ------------------------------------

    def check_repo_metadata(self) -> Tuple[str, str]:
        repo = self._api("/repos/" + self.repo)
        topics = repo.get("topics") or []
        self.snapshot.update(
            {
                "stars": repo.get("stargazers_count"),
                "forks": repo.get("forks_count"),
                "open_issues": repo.get("open_issues_count"),
                "topics": len(topics),
            }
        )
        problems: List[str] = []
        if not repo.get("description"):
            problems.append("description is empty")
        if (repo.get("homepage") or "").rstrip("/") != self.homepage.rstrip("/"):
            problems.append("homepage is %r, expected %r" % (repo.get("homepage"), self.homepage))
        if len(topics) < 10:
            problems.append("only %d topics" % len(topics))
        license_id = (repo.get("license") or {}).get("spdx_id")
        if license_id != "MIT":
            problems.append("license is %r, expected MIT" % license_id)
        if repo.get("default_branch") != "main":
            problems.append("default branch is %r, expected main" % repo.get("default_branch"))
        if repo.get("private"):
            problems.append("repository is private")
        if not repo.get("has_issues"):
            problems.append("issues are disabled")
        if problems:
            return "fail", "; ".join(problems)
        return "pass", "description, homepage, %d topics, MIT license and issues are configured (stars: %s, forks: %s)" % (
            len(topics),
            repo.get("stargazers_count"),
            repo.get("forks_count"),
        )

    def check_ci_status(self) -> Tuple[str, str]:
        data = self._api("/repos/%s/actions/workflows/ci.yml/runs?branch=main&per_page=1" % self.repo)
        runs = data.get("workflow_runs") or []
        if not runs:
            return "fail", "no CI runs found for ci.yml on main"
        run = runs[0]
        status = run.get("status")
        conclusion = run.get("conclusion")
        sha = (run.get("head_sha") or "")[:7]
        self.snapshot["ci"] = {"status": status, "conclusion": conclusion, "head_sha": sha, "url": run.get("html_url")}
        if conclusion == "success":
            return "pass", "latest CI run on main passed (%s, %s)" % (sha, (run.get("created_at") or "")[:10])
        if status in ("in_progress", "queued", "waiting", "pending", "requested"):
            return "warn", "latest CI run on main is still %s (%s)" % (status, sha)
        return "fail", "latest CI run on main concluded %r (%s)" % (conclusion, run.get("html_url"))

    def check_release(self) -> Tuple[str, str]:
        release = self._api("/repos/%s/releases/latest" % self.repo)
        tag = release.get("tag_name") or ""
        if not tag:
            return "fail", "latest release has no tag"
        if release.get("draft") or release.get("prerelease"):
            return "fail", "latest release %s is a draft or prerelease" % tag
        self.snapshot["latest_release"] = tag
        return "pass", "latest published release is %s" % tag

    def check_pages_live(self) -> Tuple[str, str]:
        code, body, _ = http_get(self.homepage, token=None, attempts=3)
        if code != 200:
            return "fail", "homepage %s returned HTTP %d" % (self.homepage, code)
        html = body.decode("utf-8", "replace")
        problems = []
        if "<title>sheetdiff report:" not in html:
            problems.append("unexpected page title")
        if "<script" in html.lower():
            problems.append("demo page contains scripts")
        if "cell-modified" not in html:
            problems.append("demo page has no diff cells")
        if problems:
            return "fail", "Pages demo regression: " + "; ".join(problems)
        return "pass", "Pages demo is live at %s (%d bytes)" % (self.homepage, len(body))

    def check_readme_links(self) -> Tuple[str, str]:
        readme = (ROOT / "README.md").read_text(encoding="utf-8")
        external, relative = extract_readme_targets(readme)
        missing = [path for path in relative if not (ROOT / path).exists()]
        failures: List[str] = []
        warnings: List[str] = []
        for url in external:
            code, _, _ = http_get(url, token=None, attempts=2)
            result = classify_http_status(code)
            if result == "fail":
                failures.append("%s (HTTP %d)" % (url, code))
            elif result == "warn":
                warnings.append("%s (HTTP %d)" % (url, code))
        if missing:
            failures.append("missing local files: " + ", ".join(missing))
        if failures:
            return "fail", "; ".join(failures + warnings)
        if warnings:
            return "warn", "%d external links checked; transient issues: %s" % (len(external), "; ".join(warnings))
        return "pass", "%d external links and %d local paths in README.md are reachable" % (len(external), len(relative))

    # -- orchestration ------------------------------------------------------

    def run_all(self) -> None:
        self._run("tests", "Unit tests", self.check_tests)
        self._run("readme_example", "README example matches CLI output", self.check_readme_example)
        self._run("example_json", "Bundled example JSON regression baseline", self.check_example_json)
        self._run("example_html", "HTML report is self-contained", self.check_example_html)
        self._run("textconv", "git textconv output is deterministic", self.check_textconv)
        self._run("packaging", "Wheel builds with console script", self.check_packaging)
        self._run("zero_dependencies", "Zero third-party dependencies", self.check_zero_dependencies)
        self._run("repo_metadata", "Repository metadata and discoverability", self.check_repo_metadata)
        self._run("ci_status", "Latest CI run on main is green", self.check_ci_status)
        self._run("release", "Latest release is published", self.check_release)
        self._run("pages_live", "GitHub Pages demo is live and script-free", self.check_pages_live)
        self._run("readme_links", "README links and local assets resolve", self.check_readme_links)

    def build_report(self) -> dict:
        status, summary = summarise(self.checks)
        commit = os.environ.get("GITHUB_SHA") or ""
        if not commit:
            try:
                commit = run_cmd(["git", "rev-parse", "HEAD"], timeout=15).stdout.strip()
            except Exception:
                commit = "unknown"
        run_url = ""
        server = os.environ.get("GITHUB_SERVER_URL")
        repo = os.environ.get("GITHUB_REPOSITORY")
        run_id = os.environ.get("GITHUB_RUN_ID")
        if server and repo and run_id:
            run_url = "%s/%s/actions/runs/%s" % (server.rstrip("/"), repo, run_id)
        return {
            "schema": 1,
            "generated_at": dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
            "repo": self.repo,
            "commit": commit or "unknown",
            "run_url": run_url or None,
            "python": sys.version.split()[0],
            "status": status,
            "summary": summary,
            "snapshot": self.snapshot,
            "checks": [asdict(check) for check in self.checks],
        }


def _first_line_diff(expected: str, actual: str) -> str:
    expected_lines = expected.splitlines()
    actual_lines = actual.splitlines()
    for index in range(max(len(expected_lines), len(actual_lines))):
        left = expected_lines[index] if index < len(expected_lines) else "<missing>"
        right = actual_lines[index] if index < len(actual_lines) else "<missing>"
        if left != right:
            return "line %d expected %r, got %r" % (index + 1, left[:80], right[:80])
    return "outputs differ in trailing whitespace"


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Scheduled cloud audit for sheetdiff")
    parser.add_argument("--report-dir", default="audit-report", help="directory for report.json and report.md")
    parser.add_argument("--repo", default=os.environ.get("GITHUB_REPOSITORY") or DEFAULT_REPO, help="owner/name on GitHub")
    parser.add_argument("--homepage", default=DEFAULT_HOMEPAGE, help="expected homepage / Pages URL")
    parser.add_argument("--min-tests", type=int, default=DEFAULT_MIN_TESTS, help="minimum number of tests that must run")
    return parser


def main(argv: Optional[Sequence[str]] = None) -> int:
    args = build_parser().parse_args(argv)
    token = os.environ.get("GITHUB_TOKEN") or os.environ.get("GH_TOKEN")
    audit = Audit(repo=args.repo, homepage=args.homepage, token=token, min_tests=args.min_tests)
    audit.run_all()
    report = audit.build_report()

    report_dir = Path(args.report_dir)
    report_dir.mkdir(parents=True, exist_ok=True)
    (report_dir / "report.json").write_text(json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    markdown = render_markdown(report)
    (report_dir / "report.md").write_text(markdown, encoding="utf-8")

    summary = report["summary"]
    print(
        "\nAudit %s: %d passed, %d warnings, %d failed (of %d checks)"
        % (report["status"], summary["passed"], summary["warnings"], summary["failed"], summary["total"])
    )
    return 0 if summary["failed"] == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
