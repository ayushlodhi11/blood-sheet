# Blood Sheet

A small spreadsheet app for macOS, written in [Blood](https://blood-lang.org).
It opens a native window (GPU-drawn through Blood's `ui` package), with a
layout you will know from other spreadsheets and its own clean style.

This is a fun project and an early stage. Stage 4 draws and edits formatting.

![Blood Sheet, stage 4: number formats, fills, borders, a merged title and a frozen header](docs/stage4.png)

## Formatting (stage 4)

- Reads `styles.xml` into a style model: fonts (bold, italic, underline, strike, size, colour),
  solid fills (RGB, theme colour with tint, indexed palette), borders per side (thin, medium,
  thick, dashed, dotted, double and the dash-dot kinds), alignment (horizontal, vertical, wrap,
  indent) and number formats.
- Number formats follow the documented spreadsheet rules: built-in ids, `General`, `0`, `0.00`,
  `#,##0`, `#,##0.00`, `%`, `0.00%`, currency (`$`, `₹`, `€` and `[$€-407]` style tags), dates
  (`d/m/yyyy`, `dd-mmm-yy`, `yyyy-mm-dd`, 1900 system with its leap-year bug), times (`h:mm`,
  `h:mm:ss AM/PM`, `[h]`), text `@`, sections with `[Red]` and parentheses, scientific, fractions.
- The grid draws all of it: merged ranges as one cell, wrapped text that grows its row, frozen
  rows and columns with a divider line, hidden rows and columns, autofilter arrows, tab colours.
- Toolbar: B, I, U, S, fill colour, font colour, borders, left/centre/right, wrap, merge/unmerge,
  a number-format menu and freeze panes. Cmd+B / Cmd+I / Cmd+U toggle on the selection. Drag a
  column header's right edge to resize the column.
- Saving keeps the original `styles.xml` byte for byte when nothing was formatted; edits only
  append fonts, fills, borders and cell formats, and identical styles share one entry.

## Files (stage 3)

- Cmd+O opens an `.xlsx` file, Cmd+S saves, Cmd+Shift+S saves as (macOS file dialogs);
  `./sheet file.xlsx` opens one at start. The title shows the file name, with a dot while there are unsaved edits
- Several sheets, with tabs at the bottom: click one to switch. Formulas reach other sheets (`=Data!A1`,
  `='My data'!B2`) and defined names (`=TotalValue`)
- Shared and inline strings, numbers (they round-trip exactly), booleans, errors, text that looks like a
  number (kept as text, shown with a leading `'` in the formula bar)
- Formulas keep their text; cells show the result saved in the file until something they depend on
  changes (or F9 recalculates everything). Shared formulas expand to one formula per cell
- Column widths, hidden columns, row heights and frozen rows/columns are drawn; merged ranges are kept
- Saving keeps everything the app does not model (styles, colours, borders, conditional formats, data
  validation, autofilters, charts, ...) by writing those parts back unchanged; only the cell data is
  rewritten. Saved formulas carry their results, and the file asks other apps to recalculate on open
- Fidelity scorecard: [docs/SCORECARD.md](docs/SCORECARD.md); 100% on every measured phase

![Blood Sheet, stage 2: formulas](docs/stage2.png)

## Formulas (stage 2)

- A cell that starts with `=` is a formula: the cell shows the result, the formula bar shows the formula
- Numbers, `"text"`, `TRUE`/`FALSE`; `+ - * / ^ &`, `= <> < > <= >=`, unary minus, `%`, parentheses
- References `A1`, `$A$1`, `$A1`, `A$1`, and ranges `A1:B5`
- About 60 functions: `SUM AVERAGE MIN MAX COUNT COUNTA COUNTBLANK PRODUCT ROUND ROUNDUP ROUNDDOWN
  INT ABS MOD POWER SQRT PI IF IFS IFERROR AND OR NOT XOR SUMIF COUNTIF AVERAGEIF SUMIFS COUNTIFS
  VLOOKUP HLOOKUP INDEX MATCH XLOOKUP LEN LEFT RIGHT MID UPPER LOWER TRIM CONCAT CONCATENATE
  TEXTJOIN SUBSTITUTE FIND SEARCH VALUE TEXT TODAY NOW DATE YEAR MONTH DAY ISBLANK ISNUMBER
  ISTEXT ISERROR ISERR ISNA NA`
- Criteria (`">10"`, `"<>x"`, `"B*"`, `"?????"`) and wildcard lookups work as in other spreadsheets
- Error values `#DIV/0!`, `#REF!`, `#NAME?`, `#VALUE!`, `#N/A`, `#NUM!`, and `#CIRC!` for circular references
- Recalculation follows a dependency graph: only cells that depend on a change recompute
- Copy a formula and paste it elsewhere: relative references move, `$` parts stay
- Numbers show in "General" style: `0.3`, not `0.30000000000000004`; big and tiny numbers use `1.23457E+11`
- Dates are serial numbers (`DATE(2024,1,1)` is 45292); `TEXT(x,"yyyy-mm-dd")`, `"#,##0.00"`, `"0%"` format them

## Grid (stage 1)

- Native macOS window, columns A to XFD, rows 1 to 1,048,576 (the .xlsx limits); only the visible cells are drawn
- Click a cell to select it; Shift+click or Shift+arrows select a range
- Name box (`B3`, or `B2:C4` for a range) and a formula bar with the raw cell text
- Type to edit; Enter moves down, Tab moves right (Shift goes back), Escape cancels
- Arrows, Page Up/Down, Home, Cmd+arrows jump to an edge
- Delete clears the selection; Backspace clears the cell and starts editing; F2 or double-click edits in place
- Cmd+C, Cmd+X, Cmd+V for one cell or a block, through the system clipboard as tab-separated text
  (so a block pastes into other spreadsheet apps, and back)
- Mouse wheel or trackpad scrolls

## Run it

Blood is pre-alpha. This project is pinned to **blood 0.0.26** (see [BLOOD_VERSION](BLOOD_VERSION)).
You need macOS 15 or newer on Apple silicon, plus the Xcode Command Line Tools.

```sh
# 1. Install Blood (read the script first; it installs to ~/.blood)
curl -fsSL https://blood-lang.org/install.sh -o install.sh
sh install.sh --version 0.0.26
export PATH="$HOME/.blood/bin:$PATH"

# 2. Test, build, run
blood test
blood build -o sheet
./sheet

# Or build a double-clickable app: build/Blood Sheet.app
./scripts/make-app.sh
```

Screenshot mode: `BLOOD_SHEET_SHOT=out.png ./sheet` types a short demo, saves the
window as a PNG, and quits. That is how [docs/stage2.png](docs/stage2.png) was made
([docs/stage1.png](docs/stage1.png) is the stage-1 grid). With a file,
`BLOOD_SHEET_SHOT=out.png ./sheet testdata/public/layout.xlsx` made [docs/stage3.png](docs/stage3.png).

Headless mode, for scripts and the test harness:
`./sheet --headless open|recalc|edit|save in.xlsx out [edits.json]` writes cell values as JSON
(or an `.xlsx` for `save`). The harness: `BLOOD_SHEET_ENGINE="$PWD/sheet --headless" python3 -I scripts/real_xlsx_check.py testdata/public`.

## Code

| File | What it holds |
|---|---|
| `model.blood` | the workbook: sheets (tabs) and their layout, cell names, copy/paste text |
| `formula_parse.blood` | formula lexer and parser, references, shifting references on paste |
| `formula_value.blood` | values and error values, conversions, comparison, "General" number display |
| `number_format.blood` | number-format codes: sections, colours, digits, dates and times |
| `formula_eval.blood` | evaluation, the dependency graph and recalculation, circular checks, the functions |
| `formula_engine.blood` | the engine the sheet talks to: set raw text, read shown values |
| `xlsx_zip.blood` | reading and writing zip archives (inflate/deflate from Blood's standard library) |
| `xlsx_xml.blood` | a small XML reader with byte offsets, and escaping |
| `styles.blood` | the style model: parse `styles.xml` and the theme, resolve colours, apply edits, write back |
| `xlsx_read.blood` | opening `.xlsx`: workbook, sheets, strings, cells, formulas, layout, defined names |
| `xlsx_write.blood` | saving `.xlsx`: new `sheetData` spliced into the original parts, or a fresh package |
| `headless.blood` | the `--headless` command line used by the test harness (and `style` for toolbar edits) |
| `input.blood` | app state and the pure update function: selection, editing, keys, scrolling |
| `view.blood` | drawing: toolbar and menus, name box, formula bar, headers, styled cells, merges, borders |
| `main.blood` | the window and event loop, plus the system clipboard |
| `*_tests.blood` | tests for the model, the input logic and the formula engine (`blood test`) |

## Roadmap

1. Grid and editing (done)
2. Formulas: references, about 60 functions, recalculation (done)
3. Open and save `.xlsx` (done)
4. Formatting: number formats, fonts, fills, borders (this stage)
5. More functions, undo, find, polish

## License

MIT
