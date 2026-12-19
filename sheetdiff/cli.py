"""Command-line interface for sheetdiff."""

from __future__ import annotations

import argparse
import json
import os
import re
import sys
from typing import List, Optional

from . import __version__
from .diff import DiffError, diff_workbooks
from .formula import letters_to_col
from .render_html import render_html
from .render_text import render_text
from .textconv import render_textconv
from .xlsx import XlsxError, load_workbook

_EPILOG = """\
examples:
  sheetdiff before.xlsx after.xlsx
  sheetdiff before.xlsx after.xlsx --key B
  sheetdiff before.xlsx after.xlsx --format html --output report.html
  sheetdiff before.xlsx after.xlsx --format json > diff.json
  sheetdiff --textconv workbook.xlsx

exit status: 0 = identical, 1 = differences found, 2 = error
"""


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="sheetdiff",
        description="Semantic diff for Excel (.xlsx/.xlsm) workbooks: values, formulas, rows and sheets.",
        epilog=_EPILOG,
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    parser.add_argument("files", nargs="*", metavar="FILE", help="OLD.xlsx and NEW.xlsx")
    parser.add_argument(
        "--textconv",
        metavar="FILE",
        help="print a canonical text form of FILE (for git diff textconv drivers) and exit",
    )
    parser.add_argument(
        "-f",
        "--format",
        choices=("text", "json", "html"),
        default="text",
        help="output format (default: text)",
    )
    parser.add_argument("-o", "--output", metavar="PATH", help="write the report to PATH instead of stdout")
    parser.add_argument(
        "--key",
        metavar="COL",
        help="match rows by this key column (letter, e.g. B) in every matched sheet; row 1 is the header",
    )
    parser.add_argument(
        "--no-align",
        action="store_true",
        help="disable automatic key-column detection and compare cells by position",
    )
    parser.add_argument("--color", choices=("auto", "always", "never"), default="auto", help="colourise text output (default: auto)")
    parser.add_argument("-q", "--quiet", action="store_true", help="print nothing; rely on the exit code")
    parser.add_argument("--version", action="version", version="sheetdiff " + __version__)
    return parser


def _configure_streams() -> None:
    # Make Unicode output (arrows, quotes, CJK text) safe on pipes and on
    # terminals whose locale encoding is not UTF-8 (common on Windows).
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except (AttributeError, ValueError):
            pass


def main(argv: Optional[List[str]] = None) -> int:
    _configure_streams()
    parser = build_parser()
    args = parser.parse_args(argv)

    if args.textconv:
        if args.files:
            parser.error("--textconv takes a single FILE and cannot be combined with OLD NEW")
        try:
            workbook = load_workbook(args.textconv)
        except XlsxError as exc:
            print("sheetdiff: error: %s" % exc, file=sys.stderr)
            return 2
        sys.stdout.write(render_textconv(workbook))
        return 0

    if len(args.files) != 2:
        parser.error("expected exactly two workbooks: OLD.xlsx NEW.xlsx")

    key_col = None
    if args.key is not None:
        if not re.fullmatch(r"[A-Za-z]{1,3}", args.key):
            parser.error("--key expects a column letter such as B (got %r)" % args.key)
        try:
            key_col = letters_to_col(args.key)
        except ValueError as exc:
            parser.error(str(exc))

    old_path, new_path = args.files
    try:
        old_workbook = load_workbook(old_path)
        new_workbook = load_workbook(new_path)
        result = diff_workbooks(
            old_workbook,
            new_workbook,
            key_col=key_col,
            auto_align=not args.no_align,
        )
    except (XlsxError, DiffError) as exc:
        print("sheetdiff: error: %s" % exc, file=sys.stderr)
        return 2

    if args.format == "json":
        payload = json.dumps(result.to_dict(), ensure_ascii=False, indent=2) + "\n"
    elif args.format == "html":
        payload = render_html(result)
    else:
        use_color = args.color == "always" or (
            args.color == "auto"
            and sys.stdout.isatty()
            and not args.output
            and not os.environ.get("NO_COLOR")
        )
        payload = render_text(result, color=use_color)

    if args.output:
        try:
            with open(args.output, "w", encoding="utf-8", newline="\n") as fh:
                fh.write(payload)
        except OSError as exc:
            print("sheetdiff: error: cannot write %s: %s" % (args.output, exc), file=sys.stderr)
            return 2
    elif not args.quiet:
        sys.stdout.write(payload)

    return 0 if result.identical else 1
