<div align="center">

# Blood Sheet

**A native spreadsheet app for macOS, written entirely in [Blood](https://blood-lang.org).**

![Platform: macOS](https://img.shields.io/badge/platform-macOS-000000?logo=apple&logoColor=white)
![Language: Blood](https://img.shields.io/badge/language-Blood-c0392b)
![License: MIT](https://img.shields.io/badge/license-MIT-blue)
![Status: pre-alpha fun project](https://img.shields.io/badge/status-pre--alpha%20%C2%B7%20fun%20project-orange)
![Tests: 65 passing](https://img.shields.io/badge/tests-65%20passing-brightgreen)
![Functions: 301](https://img.shields.io/badge/functions-301-informational)

<img src="docs/images/stage5-sheets-find-cf-1400.png" alt="Blood Sheet with sheet tabs, the find bar, conditional formatting and a dropdown list" width="900">

</div>

## What it is

Blood Sheet is a small spreadsheet for macOS: a grid, a formula bar, 301 functions, and `.xlsx` files you can open, edit and save.
It is one native binary that draws its own window on the GPU through Blood's `ui` package, with no web view. The whole app is a **3.0 MB** download.
It is a **fun project built on a pre-alpha language**: expect rough edges, and do not trust it with data you cannot lose.

## Features

| Area | What works today |
|---|---|
| **Grid and editing** | Columns A to XFD, rows 1 to 1,048,576 (the `.xlsx` limits), only visible cells drawn. Name box, formula bar, range selection, in-cell edit (F2 / double-click), copy / cut / paste through the system clipboard as tab-separated text, scrolling, column resize by dragging the header edge |
| **Formulas** | **301 functions** in 8 groups ([full list](docs/FUNCTIONS.md)), `$` references, ranges, cross-sheet references (`=Data!A1`), defined names, error values (`#DIV/0!`, `#REF!`, `#N/A`, ... and `#CIRC!`), recalculation through a dependency graph, relative references move on paste |
| **Files (`.xlsx`)** | Open, Save, Save As (Cmd+O / Cmd+S / Cmd+Shift+S), shared and inline strings, shared formulas, merged ranges, frozen panes, hidden rows and columns. Saving keeps every part the app does not model |
| **Sheets** | Add, rename (references follow), delete (references become `#REF!`), move, tab colours |
| **Undo / redo** | 200 levels, covering edits, paste, formatting, column resize and sheet operations |
| **Find and replace** | Across all sheets; case, whole cell, formulas or values; next / previous; replace and replace all with a count |
| **Sort and filter** | Stable sort (numbers before text, blanks last) and filter by value, both undoable |
| **Conditional formatting** | `cellIs` rules load, draw and save (other rule types are kept on save, not drawn yet) |
| **Data validation** | List dropdowns: a ▼ beside the cell, other input is rejected |
| **Formatting** | Bold, italic, underline, strike, font size and colour, solid fills, borders per side, alignment, wrap, merge, number formats (`General`, currency, percent, dates, times, scientific, fractions, `[Red]` sections), freeze panes |
| **App bundle** | `Blood Sheet.app` with an icon and the `.xlsx` document type (see the [double-click note](#double-click-to-open)) |

<details>
<summary>The 301 functions, by group</summary>

| Group | Count | Examples |
|---|---:|---|
| Maths and trigonometry | 74 | `SUM ROUND MOD SUMIFS SUMPRODUCT SIN LOG GCD RANDBETWEEN SUBTOTAL` |
| Statistics | 85 | `AVERAGE MEDIAN STDEV.S LARGE RANK PERCENTILE CORREL SLOPE NORM.DIST` |
| Text | 32 | `LEN LEFT MID TEXTJOIN SUBSTITUTE TEXT PROPER REPLACE TEXTBEFORE` |
| Date and time | 25 | |
| Lookup and reference | 16 | `VLOOKUP XLOOKUP INDEX MATCH` |
| Financial | 24 | |
| Logical and information | 26 | `IF IFS IFERROR AND OR ISNUMBER` |
| Engineering | 19 | |

Every function name is listed in [docs/FUNCTIONS.md](docs/FUNCTIONS.md), generated from the engine sources. Criteria (`">10"`, `"<>x"`, `"B*"`) and wildcard lookups work as in other spreadsheets. Dynamic arrays that spill (`FILTER`, `SORT`, `UNIQUE`, `SEQUENCE`) are not implemented yet and show `#NAME?`.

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
  <tr>
    <td width="50%"><img src="docs/images/stage5-sheets-find-cf-1400.png" alt="Stage 5: sheets, find bar, conditional formatting, dropdown"><br><sub><b>Stage 5.</b> Sheet tabs, find bar, conditional formatting, dropdown list.</sub></td>
    <td width="50%"></td>
  </tr>
</table>

Screenshot mode: `BLOOD_SHEET_SHOT=out.png ./sheet [file.xlsx]` types a short demo, saves the window as a PNG and quits. Full-size originals are next to the 1400 px versions in [docs/images](docs/images).

## How it compares to Excel

✅ works · 🟡 partly, or kept on save but not drawn · ❌ not there

| Feature | Blood Sheet | Notes |
|---|:---:|---|
| Cell grid, formula bar, name box, clipboard | ✅ | Full `.xlsx` size limits |
| Formulas and recalculation | ✅ | 301 functions, dependency graph |
| Dynamic arrays (`FILTER`, `SORT`, `UNIQUE`, `SEQUENCE`) | ❌ | Show `#NAME?`. Array formulas are kept as text, not evaluated |
| Open and save `.xlsx` | ✅ | Unmodelled parts are written back unchanged |
| Several sheets: add, rename, delete, move, tab colours | ✅ | |
| Undo / redo | ✅ | 200 levels |
| Find and replace | ✅ | All sheets |
| Sort and filter | ✅ | By value |
| Number formats | ✅ | Built-ins and custom codes, 1900 date system |
| Fonts, fills, borders, alignment, merge | ✅ | Solid fills only; gradient fills, diagonal borders, rotated text, rich text runs are kept but not drawn |
| Freeze panes, hidden rows and columns | ✅ | |
| Conditional formatting | 🟡 | `cellIs` rules drawn; other types (data bars, colour scales, ...) kept on save. Full support is stage 8 |
| Data validation | 🟡 | List dropdowns; other types kept on save |
| Fill handle, formula autocomplete, insert / delete rows and columns | ❌ | Stage 7 |
| Ribbon tabs, right-click menu, Format Cells dialog | ❌ | Stage 6 (there is a single toolbar today) |
| Comments, hyperlinks, CSV, remove duplicates, text to columns | ❌ | Stage 9 |
| Charts | 🟡 | Kept on save, not shown. Basic charts are stage 10 |
| Images | 🟡 | Kept on save, not shown |
| Pivot tables | ❌ | Kept on save, not shown |
| Macros (VBA) | ❌ | Not supported |
| Collaboration, cloud sync | ❌ | Out of scope |

## Size and speed

Measured on a Mac Studio (Apple silicon) with `/usr/bin/time -l`, release build of Blood 0.0.26. The 100k-cell file is 10,000 rows by 10 columns: 9 numbers and one `=SUM(A1:I1)` per row (10,000 formulas), saved without cached values, so opening computes every formula. Method and numbers: [docs/SCORECARD.md](docs/SCORECARD.md#size-and-speed).

| What | Value |
|---|---|
| `Blood Sheet.app` on disk | **3.0 MB** |
| Zip to share | **1.5 MB** |
| Binary | **2.95 MB** (2,952,016 bytes) |
| Startup to first frame | about 0.3 s |
| Startup with the 100k-cell file | about 0.5 s |
| Memory (max RSS), empty sheet | 136 MB |
| Memory (max RSS), 100k-cell file | 213 MB |
| Memory (max RSS), headless, 100k-cell file | 81 MB |
| Open 100k cells (headless, computes 10,000 formulas) | 0.27 s |
| Open + full recalc of 10,000 formulas | 0.47 s |
| Open + save 100k cells | 0.30 s |

Source size (Blood, including comments; `wc -l *.blood`): **11,469 lines in 27 files**, plus 1,237 lines of Python and shell scripts.

| Module | Lines |
|---|---:|
| Formula engine: `formula_parse`, `formula_eval`, `formula_more`, `formula_value`, `formula_engine` | 3,739 |
| xlsx read and write: `xlsx_zip`, `xlsx_xml`, `xlsx_read`, `xlsx_write`, `xlsx_sheets`, `styles` | 2,330 |
| UI: `input`, `view`, `main` | 1,850 |
| Workbook model, sheet operations, undo, find, sort, filter: `model`, `sheet_ops` | 1,129 |
| Number formats: `number_format` | 877 |
| Headless harness entry: `headless` | 213 |
| Tests: 8 `*_tests.blood` files | 1,325 |

## How Blood apps are made

Blood is a pre-alpha, memory-safe language with no garbage collector. It ships a native UI library, [`ui`](https://github.com/anomalyco/blood/tree/dev/pkg/ui), that draws desktop windows **on the GPU**. It is not a web view (the browser version is a separate package, `ui.web`).

So Blood Sheet is simply:

1. Blood source files in this folder, one module per file.
2. `blood build -o sheet` compiles them into **one native executable**.
3. The `ui` package opens the window and draws every cell, toolbar button and menu itself. Only visible cells are drawn.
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
blood test                  # 65 tests
blood build -o sheet
./sheet                     # or: ./sheet testdata/public/layout.xlsx

# 3. Optional: the app bundle at build/Blood Sheet.app
./scripts/make-app.sh

# 4. Fidelity harness on the public fixtures (open, formulas, edit, save, reopen)
BLOOD_SHEET_ENGINE="$PWD/sheet --headless" python3 -I scripts/real_xlsx_check.py testdata/public --phase all
python3 scripts/style_check.py testdata/public --engine ./sheet --edits
```

Headless mode for scripts: `./sheet --headless open|recalc|edit|save in.xlsx out [edits.json]`.

### Double-click to open

Double-clicking an `.xlsx` in Finder is **not proven yet**. Blood's UI shell does not receive the macOS "open documents" event, so the app bundle is an AppleScript launcher (`scripts/launcher.applescript`) that receives the event and starts the Blood binary with the file path. The bundle, its `Info.plist` and its signature were checked, but the double-click itself was not run. Workaround: right-click an `.xlsx`, Open With, Blood Sheet, or run `./sheet file.xlsx`.

## Test scorecard

`blood test`: **65 of 65 pass**. The harness reads each `.xlsx`, recalculates, edits, saves and reopens it, and compares with the original (definitions in [docs/SPEC.md](docs/SPEC.md)).

| Check | Result |
|---|---|
| Public fixtures (8 files): open, formulas, edit, save, reopen | 100% on every file; nothing lost; every saved package passes the structure check |
| Public fixtures: cell styles re-read by openpyxl | 301 of 301 equal |
| Real-world files (5, kept private; aggregates only): cells matching stored values | 1,558 of 1,558 (100%) |
| Real-world files: styles re-read by openpyxl | 1,558 of 1,558 equal |
| Real-world files: lost features / lost zip parts | 0 / 0 |

Not proven: that Excel or Numbers open saved files without a repair prompt (neither was run), clicks by hand on the new tabs, menus and find bar, and 60 fps scrolling. Details, per-file table and the allowed loss (`calcChain.xml`) are in [docs/SCORECARD.md](docs/SCORECARD.md).

## Project layout

| Path | What it holds |
|---|---|
| `model.blood`, `sheet_ops.blood` | the workbook and its sheets; sheet operations, undo, find, sort, filter |
| `formula_parse.blood` | formula lexer and parser, references, shifting references on paste |
| `formula_value.blood` | values and error values, conversions, comparison, "General" number display |
| `formula_eval.blood`, `formula_more.blood` | evaluation, dependency graph, recalculation; the functions |
| `formula_engine.blood` | the engine the sheet talks to: set raw text, read shown values |
| `number_format.blood` | number-format codes: sections, colours, digits, dates and times |
| `styles.blood` | the style model: parse `styles.xml` and the theme, apply edits, write back |
| `xlsx_zip.blood`, `xlsx_xml.blood` | zip archives and a small XML reader / escaper |
| `xlsx_read.blood`, `xlsx_write.blood`, `xlsx_sheets.blood` | opening and saving `.xlsx`, sheet-level parts |
| `input.blood` | app state and the pure update function: selection, editing, keys, scrolling |
| `view.blood` | drawing: toolbar, menus, name box, formula bar, headers, styled cells, borders |
| `main.blood` | the window, event loop and system clipboard |
| `headless.blood` | the `--headless` command line used by the test harness |
| `*_tests.blood` | unit tests, run by `blood test` |
| `scripts/` | app bundle and icon, AppleScript launcher, fixture generator, fidelity harness, style check, function list |
| `testdata/public/` | synthetic fixtures and their expected values |
| `docs/` | [SPEC](docs/SPEC.md), [SCORECARD](docs/SCORECARD.md), [FUNCTIONS](docs/FUNCTIONS.md), [images](docs/images) |

## Roadmap

| Stage | Scope | |
|---|---|:---:|
| 1 | Grid and editing | ✅ |
| 2 | Formulas: references, functions, recalculation | ✅ |
| 3 | Open and save `.xlsx` | ✅ |
| 4 | Formatting: number formats, fonts, fills, borders | ✅ |
| 5 | Sheet operations, undo, find, sort and filter, `cellIs` conditional formatting, list dropdowns, 301 functions, `.app` bundle with icon | ✅ |
| 6 | Toolbar tabs, right-click menu, Format Cells dialog | planned |
| 7 | Fill handle, formula autocomplete, insert / delete / hide rows and columns | planned |
| 8 | Full conditional formatting | planned |
| 9 | Comments, hyperlinks, CSV, remove duplicates, text to columns | planned |
| 10 | Basic charts | planned |

Ideas after that: pivots, dynamic arrays. More functions will land along the way.

## License

[MIT](LICENSE)

## Acknowledgements

Built with [Blood](https://blood-lang.org) by anomaly. Thanks to the Blood team for a language that can draw a spreadsheet in a few thousand lines.
