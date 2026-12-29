<div align="center">

# Blood Sheet

**A native spreadsheet app for macOS, written entirely in [Blood](https://blood-lang.org).**

![Platform: macOS](https://img.shields.io/badge/platform-macOS-000000?logo=apple&logoColor=white)
![Language: Blood](https://img.shields.io/badge/language-Blood-c0392b)
![License: MIT](https://img.shields.io/badge/license-MIT-blue)
![Status: pre-alpha fun project](https://img.shields.io/badge/status-pre--alpha%20%C2%B7%20fun%20project-orange)
![Tests: 56 passing](https://img.shields.io/badge/tests-56%20passing-brightgreen)

<img src="docs/images/stage4-formatting-1400.png" alt="Blood Sheet showing number formats, fills, borders, a merged title and a frozen header" width="900">

</div>

## What it is

Blood Sheet is a small spreadsheet for macOS: a grid, a formula bar, formulas, and `.xlsx` files you can open, edit and save.
It is one native binary that draws its own window on the GPU through Blood's `ui` package, with no web view.
It is a **fun project built on a pre-alpha language**: expect rough edges, and do not trust it with data you cannot lose.

## Features

| Area | What works today |
|---|---|
| **Grid and editing** | Columns A to XFD, rows 1 to 1,048,576 (the `.xlsx` limits), only visible cells drawn. Name box, formula bar, range selection, in-cell edit (F2 / double-click), copy / cut / paste through the system clipboard as tab-separated text, scrolling, column resize by dragging the header edge |
| **Formulas** | 63 functions, `$` references, ranges, cross-sheet references (`=Data!A1`), defined names, error values (`#DIV/0!`, `#REF!`, `#N/A`, ... and `#CIRC!`), recalculation through a dependency graph, relative references move on paste |
| **Files (`.xlsx`)** | Open, Save, Save As (Cmd+O / Cmd+S / Cmd+Shift+S), several sheets with tabs, shared and inline strings, shared formulas, merged ranges, frozen panes, hidden rows and columns. Saving keeps every part the app does not model |
| **Formatting** | Bold, italic, underline, strike, font size and colour, solid fills, borders per side, alignment, wrap, merge, number formats (`General`, currency, percent, dates, times, scientific, fractions, `[Red]` sections), freeze panes |
| **Stage 5 (in progress)** | 🚧 sheet operations (add / rename / delete), undo and redo, find, sort and filter, conditional formatting, data validation, a double-clickable `.app` bundle, more functions |

<details>
<summary>The 63 functions</summary>

`SUM AVERAGE MIN MAX COUNT COUNTA COUNTBLANK PRODUCT ROUND ROUNDUP ROUNDDOWN INT ABS MOD POWER SQRT PI IF IFS IFERROR AND OR NOT XOR SUMIF COUNTIF AVERAGEIF SUMIFS COUNTIFS SUMPRODUCT VLOOKUP HLOOKUP INDEX MATCH XLOOKUP LEN LEFT RIGHT MID UPPER LOWER TRIM CONCAT CONCATENATE TEXTJOIN SUBSTITUTE FIND SEARCH VALUE TEXT TODAY NOW DATE YEAR MONTH DAY ISBLANK ISNUMBER ISTEXT ISERROR ISERR ISNA NA`

Criteria (`">10"`, `"<>x"`, `"B*"`) and wildcard lookups work as in other spreadsheets. List taken from `known()` in [formula_eval.blood](formula_eval.blood).

</details>

## Screenshots

<table>
  <tr>
    <td width="50%"><img src="docs/images/stage1-grid-1400.png" alt="Stage 1: the grid"><br><sub><b>Stage 1.</b> Native grid, name box, formula bar.</sub></td>
    <td width="50%"><img src="docs/images/stage2-formulas-1400.png" alt="Stage 2: formulas"><br><sub><b>Stage 2.</b> Formulas and live recalculation.</sub></td>
  </tr>
  <tr>
    <td width="50%"><img src="docs/images/stage3-xlsx-sheets-1400.png" alt="Stage 3: an opened .xlsx with two sheet tabs"><br><sub><b>Stage 3.</b> Open and save <code>.xlsx</code>, sheet tabs, custom widths.</sub></td>
    <td width="50%"><img src="docs/images/stage4-formatting-1400.png" alt="Stage 4: formatting"><br><sub><b>Stage 4.</b> Number formats, fills, borders, merges, frozen header.</sub></td>
  </tr>
</table>

Screenshot mode: `BLOOD_SHEET_SHOT=out.png ./sheet [file.xlsx]` types a short demo, saves the window as a PNG and quits. Full-size originals are next to the 1400 px versions in [docs/images](docs/images).

## How it compares to Excel

✅ works · 🟡 partly, or kept on save but not drawn · ❌ not there

| Feature | Blood Sheet | Notes |
|---|:---:|---|
| Cell grid, formula bar, name box, clipboard | ✅ | Full `.xlsx` size limits |
| Formulas and recalculation | ✅ | 63 functions, dependency graph. Excel has hundreds |
| Array formulas, dynamic arrays | 🟡 | Array formulas kept as text, not evaluated |
| Open and save `.xlsx` | ✅ | Unmodelled parts are written back unchanged |
| Several sheets | ✅ | Tabs, cross-sheet references. Add / rename / delete is stage 5 |
| Number formats | ✅ | Built-ins and custom codes, 1900 date system |
| Fonts, fills, borders, alignment, merge | ✅ | Solid fills only; gradient fills, diagonal borders, rotated text, rich text runs are kept but not drawn |
| Freeze panes, hidden rows and columns, autofilter arrows | ✅ | Filtering itself is stage 5 |
| Undo / redo, find | 🚧 | Stage 5 |
| Sort and filter | 🚧 | Stage 5 |
| Conditional formatting | 🟡 | Kept on save, not drawn. Drawing is stage 5 |
| Data validation | 🟡 | Kept on save. Stage 5 |
| Charts, images | 🟡 | Kept on save, not shown |
| Pivot tables | ❌ | Kept on save, not shown |
| Macros (VBA) | ❌ | Not supported |
| Comments, hyperlinks | ❌ | Ideas list |
| Collaboration, cloud sync | ❌ | Out of scope |

## Size and speed

Measured on the stage-4 build (Apple silicon Mac, `blood 0.0.26`). Stage 5 is being built now, so these are a snapshot.

| What | Number | Command |
|---|---|---|
| Binary `./sheet` | **2.6 MB** | `du -h sheet` |
| `Blood Sheet.app` bundle | **2.6 MB** | `du -h "build/Blood Sheet.app"` |
| Source, app modules (16 files) | **6,925 lines** | `wc -l $(ls *.blood \| grep -v _tests)` |
| Source, tests (5 files) | **997 lines** | `wc -l *_tests.blood` |
| Open a 100,000-cell sheet (headless) | **0.05 s** | `time ./sheet --headless open big.xlsx out.json` [^1] |
| Save the same sheet (headless) | **0.08 s** | `time ./sheet --headless save big.xlsx out.xlsx` [^1] |
| Memory use of the running app | *updated after stage 5* | not measured yet |
| `.app` size after stage 5 | *updated after stage 5* | |

Lines per module:

| Module | Lines | Module | Lines |
|---|---:|---|---:|
| `formula_eval.blood` | 1,058 | `xlsx_write.blood` | 522 |
| `number_format.blood` | 877 | `view.blood` | 486 |
| `styles.blood` | 813 | `model.blood` | 428 |
| `input.blood` | 680 | `xlsx_read.blood` | 387 |
| `formula_parse.blood` | 527 | `main.blood` | 251 |
| `formula_value.blood` | 247 | `xlsx_xml.blood` | 211 |
| `headless.blood` | 213 | `xlsx_zip.blood` | 129 |
| `formula_engine.blood` | 90 | `package.blood` | 6 |

[^1]: Generated file: one sheet, 10 columns by 10,000 rows of numbers (100,000 cells, 536 KB zipped), made with a short Python `zipfile` script. Single run, wall-clock time of the headless mode, which uses the same open and save code as the app but draws nothing.

## How Blood apps are made

Blood is a pre-alpha, memory-safe language with no garbage collector. It ships a native UI library, [`ui`](https://github.com/anomalyco/blood/tree/dev/pkg/ui), that draws desktop windows **on the GPU**. It is not a web view (the browser version is a separate package, `ui.web`).

So Blood Sheet is simply:

1. Blood source files in this folder, one module per file.
2. `blood build -o sheet` compiles them into **one native executable**.
3. The `ui` package opens the window and draws every cell, toolbar button and menu itself. Only visible cells are drawn, which is why a million-row grid stays light.
4. `scripts/make-app.sh` wraps that executable into `build/Blood Sheet.app`.

The `ui` package contains native code, so the project manifest allows it ([package.blood](package.blood)).

Learn more:
- [blood-lang.org](https://blood-lang.org) and its machine-readable summary, [llms.txt](https://blood-lang.org/llms.txt)
- [The Blood repository](https://github.com/anomalyco/blood)
- [UI package docs](https://github.com/anomalyco/blood/tree/dev/pkg/ui)
- [The language guide](https://github.com/anomalyco/blood/tree/dev/docs/guide)

## Quick start

Needs macOS 15 or newer on Apple silicon and the Xcode Command Line Tools. Blood is pinned to **0.0.26** (see [BLOOD_VERSION](BLOOD_VERSION)).

```sh
# 1. Install Blood (read the script first; it installs to ~/.blood)
curl -fsSL https://blood-lang.org/install.sh -o install.sh
sh install.sh --version 0.0.26
export PATH="$HOME/.blood/bin:$PATH"

# 2. Test, build, run
blood test                  # 56 tests
blood build -o sheet
./sheet                     # or: ./sheet testdata/public/layout.xlsx

# 3. Optional: a double-clickable app at build/Blood Sheet.app
./scripts/make-app.sh

# 4. Fidelity harness on the public fixtures (open, formulas, edit, save, reopen)
BLOOD_SHEET_ENGINE="$PWD/sheet --headless" python3 -I scripts/real_xlsx_check.py testdata/public --phase all
python3 scripts/style_check.py testdata/public --engine ./sheet --edits
```

Headless mode for scripts: `./sheet --headless open|recalc|edit|save in.xlsx out [edits.json]`.

## Test scorecard

`blood test`: **56 of 56 pass**. The harness reads each `.xlsx`, recalculates, edits, saves and reopens it, and compares with the original (definitions in [docs/SPEC.md](docs/SPEC.md)).

| Check | Result |
|---|---|
| Public fixtures (7 files): open, formulas, edit, save, reopen | 100% on every file; nothing lost; every saved package passes the structure check |
| Public fixtures: cell styles re-read by openpyxl | 243 of 243 equal |
| Real-world files (5, kept private; aggregates only): cells matching stored values | 1,558 of 1,558 (100%) |
| Real-world files: styles re-read by openpyxl | 1,558 of 1,558 equal |
| Real-world files: lost features / lost zip parts | 0 / 0 |

Not proven: that Excel or Numbers open saved files without a repair prompt (neither was run), and toolbar clicks by hand. Details, per-file table and the allowed loss (`calcChain.xml`) are in [docs/SCORECARD.md](docs/SCORECARD.md).

## Project layout

| Path | What it holds |
|---|---|
| `model.blood` | the workbook: sheets and their layout, cell names, copy / paste text |
| `formula_parse.blood` | formula lexer and parser, references, shifting references on paste |
| `formula_value.blood` | values and error values, conversions, comparison, "General" number display |
| `formula_eval.blood` | evaluation, dependency graph, recalculation, circular checks, the functions |
| `formula_engine.blood` | the engine the sheet talks to: set raw text, read shown values |
| `number_format.blood` | number-format codes: sections, colours, digits, dates and times |
| `styles.blood` | the style model: parse `styles.xml` and the theme, apply edits, write back |
| `xlsx_zip.blood`, `xlsx_xml.blood` | zip archives and a small XML reader / escaper |
| `xlsx_read.blood`, `xlsx_write.blood` | opening and saving `.xlsx` |
| `input.blood` | app state and the pure update function: selection, editing, keys, scrolling |
| `view.blood` | drawing: toolbar, menus, name box, formula bar, headers, styled cells, borders |
| `main.blood` | the window, event loop and system clipboard |
| `headless.blood` | the `--headless` command line used by the test harness |
| `*_tests.blood` | unit tests, run by `blood test` |
| `scripts/` | `make-app.sh`, fixture generator, fidelity harness, style check |
| `testdata/public/` | synthetic fixtures and their expected values |
| `docs/` | [SPEC](docs/SPEC.md), [SCORECARD](docs/SCORECARD.md), [images](docs/images) |

## Roadmap

| Stage | Scope | |
|---|---|:---:|
| 1 | Grid and editing | ✅ |
| 2 | Formulas: references, functions, recalculation | ✅ |
| 3 | Open and save `.xlsx` | ✅ |
| 4 | Formatting: number formats, fonts, fills, borders | ✅ |
| 5 | Sheet operations, undo, find, sort and filter, conditional formatting, validation, `.app` bundle, more functions | 🚧 |

Ideas after that: charts, pivots, full conditional formatting, comments, hyperlinks.

## License

[MIT](LICENSE)

## Acknowledgements

Built with [Blood](https://blood-lang.org) by anomaly. Thanks to the Blood team for a language that can draw a spreadsheet in a few thousand lines.
