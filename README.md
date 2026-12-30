<div align="center">

# Blood Sheet

**A native spreadsheet app for macOS, written entirely in [Blood](https://blood-lang.org).**

![Platform: macOS](https://img.shields.io/badge/platform-macOS-000000?logo=apple&logoColor=white)
![Language: Blood](https://img.shields.io/badge/language-Blood-c0392b)
![License: MIT](https://img.shields.io/badge/license-MIT-blue)
![Status: pre-alpha fun project](https://img.shields.io/badge/status-pre--alpha%20%C2%B7%20fun%20project-orange)
![Tests: 118 passing](https://img.shields.io/badge/tests-118%20passing-brightgreen)
![Functions: 301](https://img.shields.io/badge/functions-301-informational)
[![Contributors](https://img.shields.io/github/contributors/ayushlodhi11/blood-sheet)](https://github.com/ayushlodhi11/blood-sheet/graphs/contributors)
[![Release](https://img.shields.io/github/v/release/ayushlodhi11/blood-sheet?include_prereleases)](https://github.com/ayushlodhi11/blood-sheet/releases/latest)

<img src="docs/images/stage10-charts-1400.png" alt="Blood Sheet with column, bar, line and pie charts drawn over the grid" width="900">

</div>

## Download

<div align="center">

[![Download Blood Sheet](https://img.shields.io/badge/%E2%AC%87%20Download-Blood%20Sheet%201.0.0--beta.1-2ea44f?style=for-the-badge&logo=apple&logoColor=white)](https://github.com/ayushlodhi11/blood-sheet/releases/latest)

**Blood Sheet 1.0.0-beta.1** · macOS 15+ on Apple Silicon · about 2 MB download (1.9 MB zip), 3.8 MB app

</div>

The app is signed ad hoc, not with a paid Apple Developer account, and it is not notarized, so macOS warns the first time you open it:

1. Unzip the download and move **Blood Sheet.app** to Applications (optional).
2. Right-click (or Control-click) **Blood Sheet.app**, choose **Open**, then **Open** again in the dialog. You only do this once.
3. If macOS still refuses: open **System Settings ▸ Privacy & Security**, scroll to the message about Blood Sheet and click **Open Anyway**.

Check the download with `shasum -a 256` against the `.sha256` file on the release page. There is no Intel build. Full notes: [docs/RELEASE_NOTES.md](docs/RELEASE_NOTES.md).

## What it is

Blood Sheet is a small spreadsheet for macOS: a grid, tool tabs, 301 functions, conditional formatting, charts, and `.xlsx` and `.csv` files you can open, edit and save.
It is one native binary that draws its own window on the GPU through Blood's `ui` package, with no web view. The whole app is a **3.8 MB** folder and a **1.9 MB** zip.
It is a **fun project built on a pre-alpha language**: expect rough edges, and do not trust it with data you cannot lose.

## Features

| Area | What works today |
|---|---|
| **Grid and editing** | Columns A to XFD, rows 1 to 1,048,576 (the `.xlsx` limits), only visible cells drawn. Name box, formula bar, range selection, in-cell edit (F2 / double-click), copy / cut / paste through the system clipboard as tab-separated text, scrolling, column resize by dragging the header edge |
| **Formulas** | **301 functions** in 8 groups ([full list](docs/FUNCTIONS.md)), `$` references, ranges, cross-sheet references (`=Data!A1`), defined names, error values (`#DIV/0!`, `#REF!`, `#N/A`, ... and `#CIRC!`), recalculation through a dependency graph, relative references move on paste |
| **Files** | `.xlsx`, `.csv` and `.tsv`: Open, Save, Save As (Cmd+O / Cmd+S / Cmd+Shift+S), shared and inline strings, shared formulas, merged ranges, frozen panes, hidden rows and columns. Saving keeps every part the app does not model |
| **Drag and drop** | Drop `.xlsx`, `.csv` or `.tsv` files on the window, on the app in Finder, or on its Dock icon. A legacy `.xls` shows a message to save it as `.xlsx` first |
| **Save flow and autosave** | Save As for new files; closing, quitting, New or Open with unsaved changes asks Save / Don't save / Cancel. A file you opened or saved is saved by itself a few seconds after you stop typing, with a "Saved" status (File ▸ Autosave turns it off) |
| **Version history** | Before a save writes over a file, the old one is kept. File ▸ Browse versions: preview read-only, restore, or save a copy (50 versions per file, 200 MB in all) |
| **Sheets** | Add, rename (references follow), delete (references become `#REF!`), move, tab colours |
| **Undo / redo** | 200 levels, covering edits, paste, formatting, column resize and sheet operations |
| **Find and replace** | Across all sheets; case, whole cell, formulas or values; next / previous; replace and replace all with a count |
| **Sort and filter** | Stable sort (numbers before text, blanks last) and filter by value, both undoable |
| **Tool tabs and menus** | Home, Insert, Formulas, Data and View tabs; right-click menus on cells, headers and sheet tabs; a Format Cells dialog |
| **Rows and columns** | Insert, delete, hide and unhide; autofit; fill handle (drag to copy or extend a series); paste special |
| **Formula help** | Autocomplete with function hints; references picked with the mouse show in matching colours |
| **Conditional formatting** | Full set: cell rules, top/bottom, colour scales, data bars, icon sets and formula rules, drawn and saved |
| **Data validation** | List dropdowns: a ▼ beside the cell, other input is rejected |
| **Notes and links** | Notes (red corner marker), web / mail / in-workbook hyperlinks, `HYPERLINK` formulas |
| **CSV and data tools** | Open and save `.csv` / `.tsv`, remove duplicates, text to columns |
| **Charts** | Clustered and stacked column and bar, line and pie: draw, insert, move, resize, edit and save |
| **Formatting** | Bold, italic, underline, strike, font size and colour, solid fills, borders per side, alignment, wrap, merge, number formats (`General`, currency, percent, dates, times, scientific, fractions, `[Red]` sections), freeze panes |
| **App bundle** | `Blood Sheet.app` with an icon and the `.xlsx` document type (see [drag and drop](#drag-and-drop)); [limits](#honest-limits) |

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
    <td width="50%"><img src="docs/images/stage1-grid-1400.png" alt="Stage 1: Native grid, name box, formula bar."><br><sub><b>Stage 1.</b> Native grid, name box, formula bar.</sub></td>
    <td width="50%"><img src="docs/images/stage2-formulas-1400.png" alt="Stage 2: Formulas and live recalculation."><br><sub><b>Stage 2.</b> Formulas and live recalculation.</sub></td>
  </tr>
  <tr>
    <td width="50%"><img src="docs/images/stage3-xlsx-sheets-1400.png" alt="Stage 3: Open and save <code>.xlsx</code>, sheet tabs, custom widths."><br><sub><b>Stage 3.</b> Open and save <code>.xlsx</code>, sheet tabs, custom widths.</sub></td>
    <td width="50%"><img src="docs/images/stage4-formatting-1400.png" alt="Stage 4: Number formats, fills, borders, merges, frozen header."><br><sub><b>Stage 4.</b> Number formats, fills, borders, merges, frozen header.</sub></td>
  </tr>
  <tr>
    <td width="50%"><img src="docs/images/stage5-sheets-find-cf-1400.png" alt="Stage 5: Sheet tabs, find bar, conditional formatting, dropdown list."><br><sub><b>Stage 5.</b> Sheet tabs, find bar, conditional formatting, dropdown list.</sub></td>
    <td width="50%"><img src="docs/images/stage6-tool-tabs-1400.png" alt="Stage 6: Tool tabs, right-click menus, Format Cells."><br><sub><b>Stage 6.</b> Tool tabs, right-click menus, Format Cells.</sub></td>
  </tr>
  <tr>
    <td width="50%"><img src="docs/images/stage7-fill-autocomplete-1400.png" alt="Stage 7: Fill handle, formula autocomplete, insert / delete rows and columns."><br><sub><b>Stage 7.</b> Fill handle, formula autocomplete, insert / delete rows and columns.</sub></td>
    <td width="50%"><img src="docs/images/stage8-conditional-formats-1400.png" alt="Stage 8: Colour scales, data bars, icon sets and rules."><br><sub><b>Stage 8.</b> Colour scales, data bars, icon sets and rules.</sub></td>
  </tr>
  <tr>
    <td width="50%"><img src="docs/images/stage9-notes-links-data-1400.png" alt="Stage 9: Notes, links, CSV, remove duplicates, text to columns."><br><sub><b>Stage 9.</b> Notes, links, CSV, remove duplicates, text to columns.</sub></td>
    <td width="50%"><img src="docs/images/stage10-charts-1400.png" alt="Stage 10: Column, bar, line and pie charts."><br><sub><b>Stage 10.</b> Column, bar, line and pie charts.</sub></td>
  </tr>
  <tr>
    <td width="50%"><img src="docs/images/stage11-versions-1400.png" alt="Stage 11: version history dialog"><br><sub><b>Stage 11.</b> Version history: preview, restore, save a copy.</sub></td>
    <td width="50%"></td>
  </tr>
</table>

Screenshot mode: `BLOOD_SHEET_SHOT=out.png ./sheet [file.xlsx]` types a short demo, saves the window as a PNG and quits. Full-size originals are next to the 1400 px versions in [docs/images](docs/images).

## How it compares to Excel

✅ works · 🟡 partly, or kept on save but not drawn · ❌ not there

| Feature | Blood Sheet | Notes |
|---|:---:|---|
| Cell grid, formula bar, name box, clipboard, paste special | ✅ | Full `.xlsx` size limits |
| Formulas and recalculation | ✅ | 301 functions, dependency graph, autocomplete |
| Dynamic arrays (`FILTER`, `SORT`, `UNIQUE`, `SEQUENCE`) | ❌ | Show `#NAME?`. Array formulas are kept as text, not evaluated |
| Open and save `.xlsx`, `.csv`, `.tsv` | ✅ | Unmodelled parts are written back unchanged. Legacy `.xls` is not opened |
| Drag and drop, autosave, version history | ✅ | Drops need the app started from the bundle |
| Sheets: add, rename, delete, move, tab colours | ✅ | |
| Undo / redo | ✅ | 200 levels |
| Find and replace, sort, filter | ✅ | All sheets; filter by value |
| Tool tabs, right-click menus, Format Cells | ✅ | Home, Insert, Formulas, Data, View. No native macOS File / Format / Data menus: the Blood shell cannot add them |
| Insert / delete / hide rows and columns, autofit, fill handle | ✅ | Autofit estimates text width, so it can be a little off |
| Number formats, fonts, fills, borders, alignment, merge | ✅ | Solid fills only; gradient fills, diagonal borders, rotated text, rich text runs are kept but not drawn |
| Conditional formatting | ✅ | Colour scales, data bars, icon sets, rules. Edit a rule in place: not yet |
| Data validation | 🟡 | List dropdowns; other types kept on save |
| Notes and hyperlinks | ✅ | Plain notes; threaded comments are not supported |
| Remove duplicates, text to columns | ✅ | |
| Charts | 🟡 | Column, bar, stacked, line, pie. Area, scatter, doughnut, 3-D kept but shown as a labelled frame. No data labels, trendlines or fixed axis limits |
| Images | 🟡 | Kept on save, not shown |
| Pivot tables | ❌ | Kept on save, not shown |
| Printing / PDF, sheet protection | ❌ | Not built |
| Macros (VBA) | ❌ | Not supported |
| Collaboration, cloud sync | ❌ | Out of scope |

## Size and speed

Sizes are for the 1.0.0-beta.1 build (stage 11); speed and memory were measured for the stage 10 build on a Mac Studio (Apple silicon) with `/usr/bin/time -l`, release build of Blood 0.0.26, best of three runs. The 100k-cell file is 10,000 rows by 10 columns: 9 numbers and one `=SUM(A1:I1)` per row (10,000 formulas), saved without cached values, so opening computes every formula. Method and numbers: [docs/SCORECARD.md](docs/SCORECARD.md#size-and-speed).

| What | Value |
|---|---|
| `Blood Sheet.app` on disk | **3.8 MB** |
| Zip to share | **1.9 MB** (1,976,201 bytes) |
| Binary | **3.73 MB** (3,725,984 bytes) |
| Startup to first frame | about 0.3 s |
| Startup with the 100k-cell file | about 0.6 s |
| Startup with a 7-chart file | about 0.3 s |
| Memory (max RSS), empty sheet | 129 MB |
| Memory (max RSS), 100k-cell file | 198 MB |
| Memory (max RSS), 7-chart file | 132 MB |
| Memory (max RSS), headless, 100k-cell file | 78 MB |
| Open 100k cells (headless, computes 10,000 formulas) | 0.31 s |
| Open + full recalc of 10,000 formulas | 0.57 s |
| Open + save 100k cells | 0.35 s |

Source size (Blood, including comments; `wc -l *.blood`): **21,178 lines in 49 files**, plus 1,682 lines in `scripts/` (Python, shell, Objective-C, AppleScript).

| Module | Lines |
|---|---:|
| UI: `input`, `input_charts`, `input_files`, `view`, `main` | 5,349 |
| Formula engine: `formula_parse`, `formula_eval`, `formula_more`, `formula_value`, `formula_engine`, `formula_names` | 3,992 |
| xlsx read and write: `xlsx_zip`, `xlsx_xml`, `xlsx_read`, `xlsx_write`, `xlsx_sheets`, `styles`, `xlsx_cf`, `xlsx_notes`, `xlsx_charts` | 3,611 |
| Workbook model and features: `model`, `sheet_ops`, `sheet_lines`, `sheet_fill`, `cf`, `notes`, `charts` | 3,275 |
| Tests: 18 `*_tests.blood` files | 3,275 |
| Files, autosave, versions: `files` | 573 |
| Number formats: `number_format` | 884 |
| Headless harness entry and `package.blood` | 219 |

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
blood test                  # 118 tests
blood build -o sheet
./sheet                     # or: ./sheet testdata/public/layout.xlsx

# 3. Optional: the app bundle at build/Blood Sheet.app
./scripts/make-app.sh

# 4. Fidelity harness on the public fixtures (open, formulas, edit, save, reopen)
BLOOD_SHEET_ENGINE="$PWD/sheet --headless" python3 -I scripts/real_xlsx_check.py testdata/public --phase all
python3 scripts/style_check.py testdata/public --engine ./sheet --edits
```

Headless mode for scripts: `./sheet --headless open|recalc|edit|save in.xlsx out [edits.json]`.

### Drag and drop

Blood's window shell has no file-drop or open-document event yet. The app bundle works around it: a small launcher (`scripts/launcher.applescript`) receives files dropped on the Finder or Dock icon, and a helper library of ours (`scripts/drop_shim.m`) catches drops on the window. Drops therefore work when the app is started from **Blood Sheet.app**; running the binary inside the bundle directly, or `./sheet`, has no drops. Pass a file instead: `./sheet file.xlsx`.

## Test scorecard

`blood test`: **118 of 118 pass**. The harness reads each `.xlsx`, recalculates, edits, saves and reopens it, and compares with the original (definitions in [docs/SPEC.md](docs/SPEC.md)).

| Check | Result |
|---|---|
| Public fixtures (11 files): open, formulas, edit, save, reopen | 100% on every file; nothing lost; every saved package passes the structure check |
| Public fixtures: cell styles re-read by openpyxl | 624 of 624 equal |
| Real-world files (5, kept private; aggregates only): cells matching stored values | 1,558 of 1,558 (100%) |
| Real-world files: styles re-read by openpyxl | 1,558 of 1,558 equal |
| Real-world files: lost features / lost zip parts | 0 / 0 |

### Honest limits

- Not proven: that Excel or Numbers open saved files without a repair prompt (neither was run).
- Mouse work and menus were tested through the same messages the view sends, not by a person: fill-handle drag, range picking, chart drag, right-click menus and dialogs.
- Autofit estimates text width from the character count (Blood's `ui` package has no text-measuring call).
- Charts: series always come from columns; editing a chart that came from a file rewrites its part, so its own colours are lost (moving and resizing keep them); line and pie shapes hide while a menu or dialog covers them.
- Custom macOS menu-bar menus (File, Format, Data) are blocked: the Blood shell builds a fixed menu bar.
- Dropping a file from Finder onto the window, and double-clicking an `.xlsx`, have not been tried by hand (the drop code is tested through its messages). 60 fps scrolling was not measured.

Details, per-file table and the allowed loss (`calcChain.xml`) are in [docs/SCORECARD.md](docs/SCORECARD.md) and [HANDOFF.md](HANDOFF.md).

## Project layout

| Path | What it holds |
|---|---|
| `model.blood`, `sheet_ops.blood`, `sheet_lines.blood`, `sheet_fill.blood` | the workbook and its sheets; sheet operations, undo, find, sort, filter; insert / delete / hide lines, fill |
| `cf.blood`, `notes.blood`, `charts.blood` | conditional formats, notes and links, charts (model side) |
| `formula_parse.blood` | formula lexer and parser, references, shifting references on paste |
| `formula_value.blood` | values and error values, conversions, comparison, "General" number display |
| `formula_eval.blood`, `formula_more.blood`, `formula_names.blood` | evaluation, dependency graph, recalculation; the functions |
| `formula_engine.blood` | the engine the sheet talks to: set raw text, read shown values |
| `number_format.blood` | number-format codes: sections, colours, digits, dates and times |
| `styles.blood` | the style model: parse `styles.xml` and the theme, apply edits, write back |
| `xlsx_zip.blood`, `xlsx_xml.blood` | zip archives and a small XML reader / escaper |
| `xlsx_read.blood`, `xlsx_write.blood`, `xlsx_sheets.blood` | opening and saving `.xlsx`, sheet-level parts |
| `xlsx_cf.blood`, `xlsx_notes.blood`, `xlsx_charts.blood` | reading and writing conditional formats, notes and links, charts |
| `input.blood`, `input_charts.blood` | app state and the pure update function: selection, editing, keys, scrolling |
| `view.blood` | drawing: tool tabs, menus, dialogs, name box, formula bar, headers, styled cells, borders |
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
| 5 | Sheet operations, undo, find, sort and filter, list dropdowns, 301 functions, `.app` bundle | ✅ |
| 6 | Tool tabs, right-click menus, Format Cells dialog | ✅ |
| 7 | Fill handle, formula autocomplete, insert / delete / hide rows and columns | ✅ |
| 8 | Full conditional formatting | ✅ |
| 9 | Notes, hyperlinks, CSV, remove duplicates, text to columns | ✅ |
| 10 | Basic charts | ✅ |
| 11 | Drag and drop, save flow, autosave, version history, first release | ✅ |

Ideas next: pivot tables, printing / PDF, sheet protection, dynamic arrays (`FILTER`, `SORT`, `UNIQUE`), editing a conditional-format rule in place, more chart types, threaded comments, native drop events once Blood supports them, Intel and signed builds.

## Contributing

Bug reports, fixes, new functions and tests are welcome.

- Read [CONTRIBUTING.md](CONTRIBUTING.md) and the [Code of Conduct](CODE_OF_CONDUCT.md).
- Open an issue with the [bug report](.github/ISSUE_TEMPLATE/bug_report.md) or [feature request](.github/ISSUE_TEMPLATE/feature_request.md) template, and attach only small **public** sample files.
- Run everything before a pull request (tests, lint, build, fidelity harness): `./scripts/test-all.sh`
- Pull requests use the [pull request template](.github/pull_request_template.md).

## License

[MIT](LICENSE)

## Acknowledgements

Built with [Blood](https://blood-lang.org) by anomaly. Thanks to the Blood team for a language that can draw a spreadsheet in a few thousand lines.
