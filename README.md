<div align="center">

# sheetdiff

**Semantic diff for Excel workbooks — see exactly which cells, formulas and rows changed.**

[![CI](https://github.com/kamicuir/sheetdiff/actions/workflows/ci.yml/badge.svg)](https://github.com/kamicuir/sheetdiff/actions/workflows/ci.yml)
[![Scheduled audit](https://github.com/kamicuir/sheetdiff/actions/workflows/scheduled-audit.yml/badge.svg)](https://github.com/kamicuir/sheetdiff/actions/workflows/scheduled-audit.yml)
![Python](https://img.shields.io/badge/python-3.9%20%7C%203.10%20%7C%203.11%20%7C%203.12%20%7C%203.13-3776AB?logo=python&logoColor=white)
![Dependencies](https://img.shields.io/badge/dependencies-0-brightgreen)
![License](https://img.shields.io/badge/license-MIT-blue)

[Quick start](#quick-start) · [Row matching](#how-rows-are-matched) · [HTML report](#html-report) · [JSON for CI](#json-output-for-ci) · [`git diff` integration](#make-git-diff-human-readable) · [How it works](#how-it-works) · [Live demo](https://kamicuir.github.io/sheetdiff/)

<img src="docs/screenshot.png" alt="sheetdiff HTML report: cell-level diff with key-aligned rows, old values inline and added/removed rows" width="860">

</div>

---

`sheetdiff` compares two Excel workbooks by what they **mean**, not by how they are stored.

Git treats an `.xlsx` file as an opaque binary blob. Excel's own compare view highlights every cell that differs — so inserting one row makes every row below it light up, and saving a file after changing a column width or a fill colour is enough to produce a wall of noise. `sheetdiff` solves both problems:

- **Values, formulas and sheet structure are compared; formatting is ignored.**
- **Tables are matched by a key column**, so inserted, deleted or reordered rows are reported as rows — not as hundreds of shifted cells.
- **Formulas are compared in canonical R1C1 form**, so a formula that merely moved with its row (`=D6*E6` → `=D5*E5`) is still recognised as the same formula.
- **Results go where you need them**: coloured terminal output, a self-contained HTML report, JSON for CI, or inside `git diff` itself.

Zero runtime dependencies. Python 3.9+. Windows, macOS and Linux.

## Features

| | |
|---|---|
| **Cell-level semantic diff** | Added, removed and modified cells with old and new values side by side. Numbers compare numerically (`1` = `1.0`), booleans are not numbers, cached formula results are ignored. |
| **Key-aligned row matching** | Automatic for clean tables, explicit with `--key B`, or disabled with `--no-align`. Reordered rows are not changes; moved rows keep their identity. |
| **Formula-aware** | Formula changes are highlighted; cached values that only differ because Excel recalculated are not reported. Shared formulas and array spill cells are handled correctly. |
| **Sheet lifecycle** | Added, removed and renamed sheets (matched by Excel's internal `sheetId`). |
| **Three outputs** | Terminal (`text`), machine-readable (`json`) and a single-file `html` report with no JavaScript, no external assets and no network requests. |
| **`git diff` integration** | `sheetdiff --textconv` turns a workbook into stable `REF: value` lines, so `git diff` / `git show` show cell changes directly. |
| **CI-ready** | Exit code `0` = identical, `1` = differences found, `2` = error. `--quiet` prints nothing. |
| **Robust OOXML reader** | Shared strings, inline strings, rich text (phonetic runs excluded), shared formulas, array formulas, 1900/1904 date systems, built-in and custom date/time number formats. |

## Install

Requires **Python 3.9 or newer**. No third-party packages.

```bash
# straight from GitHub
pip install git+https://github.com/kamicuir/sheetdiff.git

# or from a clone
git clone https://github.com/kamicuir/sheetdiff.git
cd sheetdiff
pip install .

# or run it without installing anything
python -m sheetdiff --help
```

## Quick start

Two example workbooks are bundled, so you can try it immediately after cloning:

```bash
sheetdiff examples/before.xlsx examples/after.xlsx
```

```text
examples/before.xlsx → examples/after.xlsx

  Orders  (rows matched by key column A ("id"))
  ~ Row 2 [id=1041]
      D2  12 → 15
  ~ Row 3 [id=1042]
      G3  "paid" → "shipped"
  ~ Row 5 [id=1045]
      D5  30 → 25
      E5  47 → 45
      F5  =D6*E6 → =D5*E5*0.95
      G5  "pending" → "paid"
  + Row 7 [id=1047]  customer="Northwind Traders"  product="Sensor Kit"  qty=4  unit_price=125  total =D7*E7  status="pending"  order_date=2026-11-22
  - Row 4 [id=1043]  customer="Initech"  product="Gadget Mini"  qty=20  unit_price=19.5  total =D4*E4  status="pending"  order_date=2026-11-09

  Summary
  ~ Row 1
      A1  "Q4 Order Summary" → "Q4 Order Summary (revised)"
  ~ Row 10
      B10  2026-11-20 → 2026-11-27

  Notes  (renamed from "Readme")

  Changelog  (new sheet, 6 non-empty cells)

Summary: 4 of 5 sheets changed · 8 cells modified · 6 cells added · 1 formula changed · 1 row added · 1 row removed
```

The example deliberately contains noise that `sheetdiff` ignores: header colours, column widths and fills were changed in `after.xlsx`, row 1044 moved from row 5 to row 4 with its formula rewritten from `=D5*E5` to `=D4*E4`, and the summary formulas were recalculated. None of that is reported as a change.

### Common invocations

```bash
# HTML report (self-contained, opens offline)
sheetdiff before.xlsx after.xlsx --format html --output report.html

# JSON for scripts and CI
sheetdiff before.xlsx after.xlsx --format json > diff.json

# Only the exit code (0 same, 1 different, 2 error)
sheetdiff before.xlsx after.xlsx --quiet

# Force a key column, or disable automatic row matching
sheetdiff before.xlsx after.xlsx --key B
sheetdiff before.xlsx after.xlsx --no-align

# Colour control: auto (TTY only, honours NO_COLOR), always, never
sheetdiff before.xlsx after.xlsx --color always
```

## How rows are matched

A spreadsheet is not a bag of cells; most of the time it is a table. When a row is inserted at the top, a coordinate-only diff reports every cell below it as changed. `sheetdiff` therefore supports two modes per sheet:

- **Positional** — cells are compared by coordinate (`A1` with `A1`). Best for dashboards, forms and free-form layouts.
- **Key** — row 1 is treated as the header and rows below are matched by a key column. Inserted rows become `rows_added`, deleted rows become `rows_removed`, and a modified record shows only its changed cells — even if it moved to a different row number. Reordering rows is not a change.

**Choosing the mode:**

1. `--key B` forces key alignment on column B for every matched sheet. Key values must be non-empty and unique in each sheet; otherwise `sheetdiff` stops with a clear error instead of guessing.
2. Without `--key`, key alignment is detected conservatively. Row 1 must be a text header in both sheets, a candidate column must have a non-empty, unique value in every data row of both sheets, and at least half of the larger key set must be shared. The leftmost qualifying column wins. If nothing qualifies, the sheet is compared positionally.
3. `--no-align` disables detection and always compares by position.

Column renames in the header row are reported as changes in key mode. The key column itself is the row identity, so a changed key shows up as one removed row plus one added row.

## What counts as a change

| Item | Behaviour |
|---|---|
| Numbers | Compared by numeric value. `1`, `1.0` and `1E0` are equal. |
| Text | Compared exactly (whitespace and case matter). An empty string equals a blank cell. |
| Booleans / errors | Compared by type and value; `TRUE` is not `1`. |
| Formulas | Compared by formula, not by cached result. `=A2*2` with cached `4` equals `=A2*2` with cached `999`. |
| Moved formulas | Compared in canonical R1C1 form, so `=D6*E6` in row 6 equals `=D5*E5` in row 5. Letter case of references and function names is normalised; string literals are preserved. |
| Formatting | Ignored: fonts, fills, borders, number formats (they only affect how dates are *displayed*), column widths, row heights, merged ranges, conditional formatting, comments, hidden state. |
| Sheets | Added, removed and renamed sheets are reported. Sheet order changes are ignored. |

### What is intentionally out of scope

- Legacy `.xls` and encrypted/password-protected workbooks (convert to `.xlsx` first; a clear error is printed).
- Charts, pivot tables, macros (`vbaProject.bin`), defined names, data validation and cell comments.
- Moving a cell from one coordinate to another is reported as one removal plus one addition; `sheetdiff` does not attempt to infer that the value "moved".
- Absolute references (`$B$2`) are compared by position. If rows were inserted or deleted so that the same absolute reference now points at a different record, the formula text alone cannot reveal that.
- An explicit `--key` treats row 1 as the header even if it does not look like one; use `--no-align` for sheets without a header.

## HTML report

```bash
sheetdiff before.xlsx after.xlsx --format html --output report.html
```

The report is one self-contained HTML file:

- inline CSS, **no JavaScript**, no external fonts, images or network requests — safe to attach to a ticket or open offline;
- summary header with the counts that matter, plus navigation chips per changed sheet;
- key-aligned sheets rendered as tables: modified cells show the new value with the old value underneath, added rows are green, removed rows are red, formulas carry a `fx` style;
- positional sheets show the changed rows with one row of context above and below;
- added sheets get a preview of the first 60 rows / 20 columns, unchanged sheets are listed in a collapsed section;
- all cell content is HTML-escaped;
- tables are capped at 400 changed rows per sheet with a note; `--format json` always contains the complete diff.

The screenshot at the top of this README is the actual report for `examples/before.xlsx` vs `examples/after.xlsx`.

## JSON output for CI

```bash
sheetdiff before.xlsx after.xlsx --format json --output diff.json
```

Abridged example (one modified cell and one added row shown):

```json
{
  "old": "examples/before.xlsx",
  "new": "examples/after.xlsx",
  "identical": false,
  "summary": {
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
    "rows_removed": 1
  },
  "sheets": [
    {
      "name": "Orders",
      "old_name": "Orders",
      "status": "modified",
      "renamed_from": null,
      "alignment": "key",
      "key_column": "A",
      "key_label": "id",
      "cells": [
        {
          "ref": "D2",
          "row": 2,
          "col": 4,
          "kind": "modified",
          "old": { "kind": "number", "value": 12, "formula": null, "display": "12" },
          "new": { "kind": "number", "value": 15, "formula": null, "display": "15" }
        }
      ],
      "rows_added": [
        {
          "row": 7,
          "key": "1047",
          "cells": {
            "A": { "kind": "number", "value": 1047, "formula": null, "display": "1047" }
          }
        }
      ],
      "rows_removed": []
    }
  ]
}
```

- `status` is one of `added`, `removed`, `modified`, `renamed`, `unchanged`. A renamed sheet whose contents also changed has `status: "modified"` and a non-null `renamed_from`.
- `alignment` is `key` or `positional` for matched sheets, `null` for added/removed sheets.
- Cell `kind` is `number`, `text`, `bool`, `error`, `empty` (formula without a cached value) or `derived` (spill result of an array formula).
- In key mode `cells` holds header changes (row 1) and cell changes inside matched rows; `rows_added` / `rows_removed` hold whole records keyed by column letters.
- In positional mode every added, removed and modified cell is listed in `cells`; `rows_added` / `rows_removed` are empty.
- For an added or removed sheet, `cells` lists every non-empty cell with kind `added` or `removed`.

### GitHub Actions example

```yaml
name: Spreadsheet diff
on: [pull_request]

jobs:
  sheetdiff:
    runs-on: ubuntu-latest
    steps:
      - uses: actions/checkout@v7
        with:
          fetch-depth: 0
      - uses: actions/setup-python@v7
        with:
          python-version: "3.13"
      - run: pip install git+https://github.com/kamicuir/sheetdiff.git
      - name: Compare against the base branch
        run: |
          git show origin/${{ github.base_ref }}:reports/forecast.xlsx > /tmp/base.xlsx
          sheetdiff /tmp/base.xlsx reports/forecast.xlsx --format html --output sheetdiff-report.html || true
      - uses: actions/upload-artifact@v7
        with:
          name: sheetdiff-report
          path: sheetdiff-report.html
```

Exit codes make `sheetdiff` usable as a gate: `0` identical, `1` differences, `2` error (bad file, invalid key column, duplicate keys).

## Make `git diff` human-readable

`sheetdiff` can act as a git textconv driver. Add a `.gitattributes` file:

```gitattributes
*.xlsx diff=sheetdiff
*.xlsm diff=sheetdiff
```

and register the driver once per clone:

```bash
git config diff.sheetdiff.textconv "sheetdiff --textconv"
```

Now `git diff`, `git show` and `git log -p` print cell changes instead of `Binary files differ`:

```diff
-D2: 12
+D2: 15
...
-G3: "paid"
+G3: "shipped"
```

`--textconv` prints one deterministic line per non-empty cell (`REF: value`), grouped under `[SheetName]` headings. Text is JSON-quoted, booleans are `TRUE`/`FALSE`, formulas are printed as their formula, and array spill cells are omitted because they are derived from the master formula. Because git's diff is line-based, an inserted row appears as shifted lines here; use `sheetdiff old.xlsx new.xlsx` for the key-aligned, human-friendly view.

## Scheduled cloud audit

The repository audits itself in the cloud. A GitHub Actions workflow (`.github/workflows/scheduled-audit.yml`) runs entirely on GitHub-hosted runners — nothing depends on a local machine being switched on or online — and reuses the project's own verification logic:

| Check | What it verifies |
|---|---|
| Unit tests | `python -m unittest discover` passes and runs at least 130 tests |
| README example | the terminal example above matches the real CLI output line for line |
| Example JSON | the bundled example keeps its regression baseline (5 sheets, 8 cells modified, 1 formula change, 1 row added, 1 row removed, rename and add events) |
| HTML report | the generated report is self-contained: no `<script>`, no external URLs, diff markers present |
| textconv | `--textconv` output is deterministic and starts with the expected section |
| Packaging | `pip wheel` builds a dependency-free wheel that exposes the `sheetdiff` console script |
| Zero dependencies | `pyproject.toml` declares none and every import in `sheetdiff/` is standard library |
| Repository metadata | description, homepage, at least 10 topics, MIT license, issues enabled, `main` branch |
| CI status | the latest `CI` run on `main` is green (a run still in progress is a warning) |
| Release | a published, non-prerelease release exists |
| Pages demo | the homepage responds 200 with the expected report and no scripts |
| README links | every external link resolves and every local asset exists (404/410 fail; 429/5xx are warnings) |

**Cadence.** GitHub cron cannot express "every 72 hours" and month-based expressions drift at month boundaries. The workflow therefore runs a cheap daily check at 02:00 UTC, and `scripts/cadence.py` lets the audit proceed only when at least 60 hours have passed since the last successful *scheduled* run. On daily slots that yields one audit every 3 days. A failed scheduled run does not reset the timer, so the next daily check retries automatically; manual dispatches always run and never shift the schedule.

**Retries.** The audit step makes up to 3 attempts with 15 s / 30 s backoff. Inside an attempt, network calls retry transient errors (network failures, 429, 5xx) with backoff.

**Logs.** Each run writes its log to the Actions run, a Markdown summary to the job summary page, and `report.md` + `report.json` to the `audit-report-<run id>` artifact (kept for 90 days). The report also records a snapshot of stars, forks, open issues, the latest release and the latest CI state.

**Failure alerts.** When a run fails, `scripts/notify_issue.py` opens an issue labelled `audit-alert`, assigned to and mentioning the repository owner, listing the failed checks and the run link; later failures append a comment to the same issue. GitHub's own workflow-failure notification is sent as well. The next passing run comments "Recovered" and closes the issue automatically.

**Running it by hand.**

```bash
gh workflow run scheduled-audit.yml                         # manual run (cadence bypassed)
gh workflow run scheduled-audit.yml -f drill_failure=true   # alert drill: injects a failure to verify retries and the issue alert
```

> Note: GitHub automatically pauses scheduled workflows in repositories that have had no activity for 60 days. This audit is read-only and does not commit, so if the repository stays completely idle for two months, re-enable the schedule from the Actions tab (or push any commit).

## How it works

```
sheetdiff/
├── formula.py      A1 reference shifting (shared formulas) and R1C1 canonicalisation
├── xlsx.py         streaming OOXML reader: package, rels, styles, shared strings, worksheets
├── diff.py         sheet matching, key detection, positional and key-aligned diff, JSON model
├── render_text.py  coloured terminal report
├── render_html.py  self-contained HTML report
├── textconv.py     canonical text form for git
└── cli.py          argument parsing, exit codes, output routing
scripts/
├── cadence.py            3-day cadence gate for scheduled runs
├── scheduled_audit.py    cloud audit: local regression checks + public footprint checks
└── notify_issue.py       failure and recovery issue notifications
.github/workflows/
├── ci.yml                unit tests on Python 3.9-3.13 and the CLI smoke test
└── scheduled-audit.yml   cloud scheduled audit (logs, retries, alerts)
```

A few details that matter for correctness:

- **Streaming parser.** Worksheets are read with `xml.etree.ElementTree.iterparse`; elements are cleared as soon as their cell is processed. Tag matching uses local names, so strict OOXML namespace variants and prefixed namespaces both work. Parts are located through `_rels/.rels` and the workbook relationships rather than hard-coded paths.
- **Shared formulas.** Excel stores a formula shared by a column only once on a master cell; the other cells reference it by index. `sheetdiff` expands every dependent cell by shifting relative references while leaving `$` anchors, string literals, sheet names, function names and structured references untouched. References pushed off the sheet become `#REF!`.
- **Array formulas.** Cells covered by an array formula's `ref` range (other than the master cell) are marked `derived`; their cached values are ignored so recalculated spill ranges do not create false changes.
- **Dates.** Built-in date/time format ids and custom format codes (quotes, escapes, colours and locale brackets stripped) are classified as date, time or elapsed time. Serial numbers are converted with the 1900 system (including Excel's fake 1900-02-29) or the 1904 system, and rendered as ISO-like text for humans while the raw serial stays the compared value.
- **Sheet identity.** Unmatched sheets that share a unique internal `sheetId` are reported as renamed, mirroring how Excel preserves `sheetId` across renames.
- **Key detection.** Conservative by design: a wrong key match is worse than a positional diff, so detection requires a text header in row 1, unique non-empty keys in every data row of both sheets and at least 50% key overlap.

## Development

```bash
git clone https://github.com/kamicuir/sheetdiff.git
cd sheetdiff
python -m unittest discover -v
```

- 130 tests cover the reader (dates, shared strings, shared/array formulas, malformed files), the diff engine (positional, key, auto-detection, renames, R1C1 formula comparison), all three renderers, HTML escaping, the CLI exit codes and the scheduled-audit helpers (cadence decisions, link extraction, import scanning, alert issue bodies).
- Tests build their own `.xlsx` fixtures in temporary directories; the example workbooks were generated with `openpyxl` and cross-checked with `sheetdiff`.
- CI runs the suite on Python 3.9–3.13 on Ubuntu, plus Windows and macOS.
- No build step and no dependencies: clone, run the tests, run `python -m sheetdiff`.

## License

[MIT](LICENSE)
