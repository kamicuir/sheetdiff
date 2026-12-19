#!/usr/bin/env python3
"""Decide whether a scheduled audit run should execute.

GitHub Actions cron expressions cannot express "every 72 hours" directly, and
month-based expressions such as ``*/3`` drift at month boundaries.  The
workflow therefore checks once a day and runs the audit only when enough time
has passed since the last successful *scheduled* run.  A failed run does not
reset the timer, so the next daily check retries automatically, and manual
dispatches never shift the schedule.

Inputs (environment):
  EVENT_NAME           workflow event name (workflow_dispatch forces a run)
  GITHUB_REPOSITORY    owner/name of the repository
  MIN_INTERVAL_HOURS   minimum hours between successful runs (default 60,
                       i.e. three daily slots = roughly every 3 days)
  GITHUB_OUTPUT        file to append ``run=true|false`` to (GitHub Actions)
  GH_BIN               gh executable (default: gh)
"""

from __future__ import annotations

import datetime as dt
import json
import os
import subprocess
import sys
from typing import Optional, Tuple

WORKFLOW_FILE = "scheduled-audit.yml"
DEFAULT_MIN_INTERVAL_HOURS = 60.0


def parse_time(value: str) -> dt.datetime:
    text = value.strip()
    if text.endswith("Z"):
        text = text[:-1] + "+00:00"
    parsed = dt.datetime.fromisoformat(text)
    if parsed.tzinfo is None:
        parsed = parsed.replace(tzinfo=dt.timezone.utc)
    return parsed.astimezone(dt.timezone.utc)


def decide(
    now: dt.datetime,
    last_success: Optional[dt.datetime],
    force: bool = False,
    min_interval_hours: float = DEFAULT_MIN_INTERVAL_HOURS,
) -> Tuple[bool, str]:
    """Return ``(should_run, human_reason)``."""
    if force:
        return True, "manual dispatch: cadence check skipped"
    if last_success is None:
        return True, "no previous successful scheduled run: running the first audit"
    elapsed = (now - last_success).total_seconds() / 3600.0
    if elapsed >= min_interval_hours:
        return True, "%.1f h since last successful scheduled run (>= %.0f h): running" % (elapsed, min_interval_hours)
    return False, "%.1f h since last successful scheduled run (< %.0f h): skipping until the next daily check" % (
        elapsed,
        min_interval_hours,
    )


def last_successful_run(repo: str, gh: str = "gh") -> Optional[dt.datetime]:
    cmd = [
        gh,
        "run",
        "list",
        "--repo",
        repo,
        "--workflow",
        WORKFLOW_FILE,
        "--event",
        "schedule",
        "--status",
        "success",
        "--limit",
        "1",
        "--json",
        "createdAt",
    ]
    proc = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace")
    if proc.returncode != 0:
        raise RuntimeError("gh run list failed: %s" % ((proc.stderr or proc.stdout).strip() or "exit %d" % proc.returncode))
    runs = json.loads(proc.stdout or "[]")
    if not runs:
        return None
    return parse_time(runs[0]["createdAt"])


def main() -> int:
    repo = os.environ.get("GITHUB_REPOSITORY") or "kamicuir/sheetdiff"
    event = os.environ.get("EVENT_NAME") or os.environ.get("GITHUB_EVENT_NAME", "")
    force = event == "workflow_dispatch"
    min_hours = float(os.environ.get("MIN_INTERVAL_HOURS", DEFAULT_MIN_INTERVAL_HOURS))
    gh = os.environ.get("GH_BIN", "gh")
    try:
        last = None if force else last_successful_run(repo, gh)
        should_run, reason = decide(dt.datetime.now(dt.timezone.utc), last, force=force, min_interval_hours=min_hours)
    except Exception as exc:  # fail open: a broken lookup must not silently stop audits
        should_run, reason = True, "cadence lookup failed (%s): running anyway" % exc
    print(reason)
    output = os.environ.get("GITHUB_OUTPUT")
    if output:
        with open(output, "a", encoding="utf-8") as handle:
            handle.write("run=%s\n" % ("true" if should_run else "false"))
    return 0


if __name__ == "__main__":
    sys.exit(main())
