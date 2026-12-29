# Fidelity scorecard: stage 5 (sheets, undo, find, sort and filter, conditional formats, lists, functions, app)

Made with `BLOOD_SHEET_ENGINE="$PWD/sheet --headless" python3 -I scripts/real_xlsx_check.py <folder> --phase all`
(definitions in [SPEC.md](./SPEC.md)) and the openpyxl style check
`python3 scripts/style_check.py <folder> --engine ./sheet --edits`. Every phase ran for real; none printed STUB.

## Public fixtures (`testdata/public/`)

| File | OPEN | FORMULA | EDIT | SAVE | REOPEN value | Formula round-trip | Format | Merges and widths | Lost |
|---|---|---|---|---|---|---|---|---|---|
| arith.xlsx | 100.0% (41/41) | 100.0% (15/15) | 100.0% (32/32) | written | 100.0% | 100.0% | 100.0% | equal | none |
| formats.xlsx | 100.0% (24/24) | 100.0% (1/1) | 100.0% (2/2) | written | 100.0% | 100.0% | 100.0% | equal | none |
| functions.xlsx | 100.0% (35/35) | 100.0% (20/20) | 100.0% (3/3), 21 dependents UNPROVEN* | written | 100.0% | 100.0% | n/a | equal | none |
| layout.xlsx | 100.0% (34/34) | 100.0% (9/9) | 100.0% (6/6) | written | 100.0% | 100.0% | 100.0% | equal | none |
| sheets.xlsx (new) | 100.0% (58/58) | 100.0% (5/5) | 100.0% (6/6) | written | 100.0% | 100.0% | 100.0% | equal | none |
| styles.xlsx | 100.0% (71/71) | 100.0% (1/1) | 100.0% (6/6) | written | 100.0% | 100.0% | 100.0% | equal | none |
| types_inline.xlsx | 100.0% (12/12) | n/a | n/a | written | 100.0% | n/a | 100.0% | equal | none |
| types_shared.xlsx | 100.0% (12/12) | n/a | n/a | written | 100.0% | n/a | 100.0% | equal | none |

`sheets.xlsx` has three sheets with tab colours, a cross-sheet `SUMIF`, a defined name, two
`cellIs` conditional formats, a data-bar rule (kept verbatim), a list validation fed from another
sheet, an autofilter and a frozen row. Every saved file passes the package check
(`structure_problems: []`).

\* The harness's small evaluator computes expected values only for SUM/AVERAGE/MIN/MAX/COUNT
and arithmetic; dependents that use other functions are counted as UNPROVEN, not as passes.
The new functions are checked by `formula_more_tests.blood` against documented examples instead.

### Style check with openpyxl (an independent reader)

- Public: 301 of 301 cell styles equal (100%); layout equal in 8 of 8 files; edits 8 of 8 correct.
- What it compares is described in the stage 4 notes: font, fill, borders, number format and
  alignment per cell; merges, widths, heights, hidden rows and columns, panes, autofilter and tab
  colour per sheet; with `--edits`, five toolbar commands on one cell.

## Real files (private, local only; aggregate numbers only)

- 5 of 5 open; 1,558 of 1,558 cells match the stored values (100%)
- 5 of 5 saved; on reopen every file is at 100% for values and format where comparable; lost
  features 0; lost zip parts 0; package problems 0
- openpyxl style check: 1,558 of 1,558 cell styles equal (100%); layout equal in 5 of 5; edits 5 of 5
- none of these files contains formulas, so FORMULA and EDIT are n/a for them

## Stage 5 checks (`blood test`, 65 tests)

| SPEC | What | How it is checked | Result |
|---|---|---|---|
| S5-1 | 301 functions (238 new) | `formula_more_tests.blood`: about 230 formulas against documented results; FORMULA phase 100% on fixtures | pass |
| S5-2 | add, rename (refs follow), delete (`#REF!`), reorder; round-trip | `sheet_ops_tests.blood`, `xlsx_tests.blood` (save, reopen, values and rules) | pass |
| S5-3 | defined names | `=TotalValue`, `SalesTotal` in fixtures | pass |
| S5-4 | undo/redo, 200 levels | edit with dependents, paste, bold, column resize, sheet add/delete, 100 undos in a row | pass |
| S5-5 | find over all sheets, case, whole cell, formulas or values, next/previous; replace and replace all with a count | `sheet_ops_tests.blood`; screenshot shows the find bar | pass |
| S5-6 | sort (stable, numbers before text, blanks last) and filter by value, both undoable | `sheet_ops_tests.blood` | pass |
| S5-7 | conditional formats `cellIs` load, render, round-trip; other types kept verbatim | test plus `docs/stage5.png` | pass |
| S5-8 | list validation: dropdown, rejects other input, round-trips | test plus screenshot (▼ beside the cell) | pass |
| S5-9 | `.app` with icon, `.xlsx` document type, launch under 2 s | Info.plist and icon checked; launch timed | pass, except double-click: UNPROVEN (see below) |
| S5-10 | full workflow at 100% | tables above | pass |
| S5-11 | TSV copy and paste | stage 3 tests | pass |
| S5-12 | recalc of 10,000 formulas under 1 s | 0.47 s for open + full recalc of 100,000 cells with 10,000 formulas | pass; 60 fps scrolling not measured (UNPROVEN) |

## Size and speed

Measured on the Mac Studio (Apple silicon) with `/usr/bin/time -l`, release build of Blood 0.0.26.
The 100k-cell file is 10,000 rows by 10 columns: 9 numbers and one `=SUM(A1:I1)` per row
(10,000 formulas), saved by openpyxl without cached values, so opening computes every formula.

| What | Value |
|---|---|
| `Blood Sheet.app` on disk | 3.0 MB |
| Zip to share (`dist/Blood-Sheet-macOS.zip`) | 1.5 MB |
| Binary (`Contents/MacOS/blood-sheet`) | 2.95 MB (2,952,016 bytes) |
| Startup to first frame | about 0.3 s (screenshot mode exits after 1.08 s, of which 0.8 s is a fixed wait before the capture) |
| Startup with the 100k-cell file | about 0.5 s to first frame (1.28 s in screenshot mode) |
| Memory (max RSS), app with an empty sheet | 136 MB |
| Memory (max RSS), app with the 100k-cell file | 213 MB |
| Memory (max RSS), headless with the 100k-cell file | 81 MB |
| Open 100k cells (headless, computes 10,000 formulas, writes JSON) | 0.27 s |
| Open + full recalc of 10,000 formulas | 0.47 s |
| Open + save 100k cells | 0.30 s (save alone about 0.03 s more than open) |

### Lines of code by module (Blood, including comments)

| Module | Files | Lines |
|---|---|---|
| Formula engine (parse, evaluate, 301 functions, engine) | formula_parse, formula_eval, formula_more, formula_value, formula_engine | 3,739 |
| Number formats | number_format | 877 |
| Workbook model, sheet operations, undo, find, sort, filter | model, sheet_ops | 1,129 |
| xlsx read and write (zip, XML, styles, sheets) | xlsx_zip, xlsx_xml, xlsx_read, xlsx_write, xlsx_sheets, styles | 2,330 |
| UI (input, view, app entry) | input, view, main | 1,850 |
| Headless harness entry | headless | 213 |
| Tests | *_tests | 1,325 |
| Total | 27 files | 11,469 |

Scripts (Python and shell, harness, fixtures, icon, bundle): 1,237 lines.

## Not proven here

- **Double-clicking an `.xlsx` in Finder.** The Blood UI shell has no handler for the macOS "open
  documents" event, so the bundle is an AppleScript droplet (`scripts/launcher.applescript`) that
  receives the event and starts the Blood binary with the file path. The bundle, its Info.plist
  (`CFBundleDocumentTypes` for `org.openxmlformats.spreadsheetml.sheet`) and its signature were
  checked, but Finder could not be driven from the build sandbox, so the double-click itself was
  not run. Try: right-click an `.xlsx`, Open With, Blood Sheet.
- That Excel and Numbers open the saved files without a repair prompt: neither app was run. The
  package check covers the usual causes.
- Clicks by hand on the new tab buttons, menus and find bar: the commands are tested through the
  same `update`/`tool` functions, and the screenshot shows the controls, but no person clicked them.
- Dynamic arrays that spill (FILTER, SORT, UNIQUE, SEQUENCE) are not implemented; they show `#NAME?`.
- Allowed losses (SPEC S3-10): `calcChain.xml` is dropped on save. Nothing else was lost.
