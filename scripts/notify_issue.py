#!/usr/bin/env python3
"""Create, update and close the GitHub issue used for scheduled-audit alerts.

Modes:
  failure   open a new issue labelled ``audit-alert`` (assigned to and mentioning
            the repository owner) or comment on the existing open alert issue
  recovery  comment on every open alert issue and close it

The script shells out to the GitHub CLI (``gh``), which is preinstalled on
GitHub-hosted runners.  ``GH_TOKEN`` and ``GH_REPO`` are provided by the
workflow; ``GH_BIN`` can override the gh executable.
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import os
import subprocess
import sys
from pathlib import Path
from typing import List, Optional

LABEL = "audit-alert"
LABEL_COLOR = "B60205"
LABEL_DESCRIPTION = "Scheduled audit failure"


def _gh(*args: str, check: bool = True) -> subprocess.CompletedProcess:
    gh_bin = os.environ.get("GH_BIN", "gh")
    proc = subprocess.run(
        [gh_bin, *args],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
    )
    if check and proc.returncode != 0:
        raise RuntimeError(
            "gh %s failed (exit %d): %s"
            % (" ".join(args), proc.returncode, (proc.stderr or proc.stdout).strip())
        )
    return proc


def _owner() -> str:
    repo = os.environ.get("GH_REPO") or os.environ.get("GITHUB_REPOSITORY") or "kamicuir/sheetdiff"
    return repo.split("/", 1)[0]


def load_report(path: Optional[str]) -> Optional[dict]:
    if not path:
        return None
    report_path = Path(path)
    if not report_path.exists():
        return None
    try:
        return json.loads(report_path.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return None


def ensure_label() -> None:
    _gh(
        "label", "create", LABEL,
        "--color", LABEL_COLOR,
        "--description", LABEL_DESCRIPTION,
        "--force",
        check=False,
    )


def open_alerts() -> List[dict]:
    proc = _gh("issue", "list", "--label", LABEL, "--state", "open", "--limit", "10", "--json", "number,url,title")
    return json.loads(proc.stdout or "[]")


def _failed_checks(report: Optional[dict]) -> List[dict]:
    if not report:
        return []
    return [check for check in report.get("checks", []) if check.get("status") == "fail"]


def failure_body(report: Optional[dict], run_url: str) -> str:
    owner = _owner()
    lines = ["@%s the scheduled cloud audit failed." % owner, ""]
    if run_url:
        lines.append("- Workflow run: %s" % run_url)
    if report:
        lines.append("- Generated: %s" % report.get("generated_at", "unknown"))
        lines.append("- Commit: `%s`" % report.get("commit", "unknown"))
        failed = _failed_checks(report)
        warnings = [c for c in report.get("checks", []) if c.get("status") == "warn"]
        if failed:
            lines += ["", "### Failed checks", ""]
            for check in failed:
                lines.append("- **%s** — %s" % (check.get("title", check.get("id")), check.get("detail", "")))
        if warnings:
            lines += ["", "### Warnings", ""]
            for check in warnings:
                lines.append("- %s — %s" % (check.get("title", check.get("id")), check.get("detail", "")))
    else:
        lines += [
            "",
            "No audit report was produced (the run failed before or during reporting, or a drill failure was injected). Check the workflow log above.",
        ]
    lines += [
        "",
        "The full report is attached to the workflow run as the `audit-report-<run id>` artifact (kept for 90 days). "
        "Further failures add a comment here; the next passing audit closes this issue automatically.",
    ]
    return "\n".join(lines)


def failure_comment(report: Optional[dict], run_url: str) -> str:
    lines = ["Another scheduled audit failure: %s" % run_url if run_url else "Another scheduled audit failure."]
    failed = _failed_checks(report)
    if failed:
        lines.append("")
        for check in failed:
            lines.append("- **%s** — %s" % (check.get("title", check.get("id")), check.get("detail", "")))
    return "\n".join(lines)


def notify_failure(report_path: Optional[str], run_url: str) -> None:
    report = load_report(report_path)
    ensure_label()
    existing = open_alerts()
    if existing:
        issue = existing[0]
        _gh("issue", "comment", str(issue["number"]), "--body", failure_comment(report, run_url))
        print("Updated existing alert issue #%s (%s)" % (issue["number"], issue.get("url", "")))
        return
    date = (report or {}).get("generated_at", "")[:10] or dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%d")
    title = "[Scheduled audit] Failure on %s" % date
    proc = _gh(
        "issue", "create",
        "--title", title,
        "--body", failure_body(report, run_url),
        "--label", LABEL,
        "--assignee", _owner(),
    )
    print("Created alert issue: %s" % proc.stdout.strip())


def notify_recovery(run_url: str) -> None:
    alerts = open_alerts()
    if not alerts:
        print("No open alert issue to close.")
        return
    for issue in alerts:
        body = "Recovered: the scheduled audit passed%s. Closing this alert." % (
            (" (%s)" % run_url) if run_url else ""
        )
        _gh("issue", "comment", str(issue["number"]), "--body", body)
        _gh("issue", "close", str(issue["number"]), "--reason", "completed")
        print("Closed alert issue #%s" % issue["number"])


def main(argv: Optional[List[str]] = None) -> int:
    parser = argparse.ArgumentParser(description="Scheduled-audit issue notifications")
    parser.add_argument("--mode", choices=("failure", "recovery"), required=True)
    parser.add_argument("--report", help="path to audit-report/report.json (failure mode)")
    parser.add_argument("--run-url", default="")
    args = parser.parse_args(argv)
    if args.mode == "failure":
        notify_failure(args.report, args.run_url)
    else:
        notify_recovery(args.run_url)
    return 0


if __name__ == "__main__":
    sys.exit(main())
