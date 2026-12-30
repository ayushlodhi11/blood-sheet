# Fidelity scorecard: stage 10 (charts)

Made with `BLOOD_SHEET_ENGINE="$PWD/sheet --headless" python3 -I scripts/real_xlsx_check.py <folder> --phase all`
(definitions in [SPEC.md](./SPEC.md)) and the openpyxl style check
`python3 scripts/style_check.py <folder> --engine ./sheet --edits`. Every phase ran for real; none printed STUB.

## Public fixtures (`testdata/public/`)

| File | OPEN | FORMULA | EDIT | SAVE | REOPEN value | Formula round-trip | Format | Merges and widths | Lost |
|---|---|---|---|---|---|---|---|---|---|
| charts.xlsx | 100.0% (43/43) | 100.0% (9/9) | 100.0% (6/6) | written | 100.0% | 100.0% | 100.0% | equal | none |
| notes_links.xlsx | 100.0% (40/40) | 100.0% (2/2) | n/a | written | 100.0% | 100.0% | 100.0% | equal | none |
| conditional.xlsx | 100.0% (240/240) | 100.0% (10/10) | n/a | written | 100.0% | 100.0% | 100.0% | equal | none |
| arith.xlsx | 100.0% (41/41) | 100.0% (15/15) | 100.0% (32/32) | written | 100.0% | 100.0% | 100.0% | equal | none |
| formats.xlsx | 100.0% (24/24) | 100.0% (1/1) | 100.0% (2/2) | written | 100.0% | 100.0% | 100.0% | equal | none |
| functions.xlsx | 100.0% (35/35) | 100.0% (20/20) | 100.0% (3/3), 21 dependents UNPROVEN* | written | 100.0% | 100.0% | n/a | equal | none |
| layout.xlsx | 100.0% (34/34) | 100.0% (9/9) | 100.0% (6/6) | written | 100.0% | 100.0% | 100.0% | equal | none |
| sheets.xlsx | 100.0% (58/58) | 100.0% (5/5) | 100.0% (6/6) | written | 100.0% | 100.0% | 100.0% | equal | none |
| styles.xlsx | 100.0% (71/71) | 100.0% (1/1) | 100.0% (6/6) | written | 100.0% | 100.0% | 100.0% | equal | none |
| types_inline.xlsx | 100.0% (12/12) | n/a | n/a | written | 100.0% | n/a | 100.0% | equal | none |
| types_shared.xlsx | 100.0% (12/12) | n/a | n/a | written | 100.0% | n/a | 100.0% | equal | none |

`sheets.xlsx` has three sheets with tab colours, a cross-sheet `SUMIF`, a defined name, two
`cellIs` conditional formats, a data-bar rule, a list validation fed from another
sheet, an autofilter and a frozen row. Every saved file passes the package check
(`structure_problems: []`).

`conditional.xlsx` has one column per rule type: 24 rules in the 2007 format plus an `x14` data
bar (negative colour, axis) and an `x14`-only icon set (3 stars), with 5 formats in `<dxfs>`.

`notes_links.xlsx` has notes (one with rich text runs) on two sheets, web, mail and in-workbook
links, two `HYPERLINK` formulas, rows with duplicates and a column of text to split. `people.csv`
is the CSV fixture (semicolons, quotes, a line break inside quotes, accented letters).

`charts.xlsx` has one chart of each type the app draws (clustered and stacked column, clustered
and stacked bar, line, and a pie that reads another sheet) plus an area chart, which the app keeps
as it is but does not draw. The chart parts are written the way spreadsheet apps write them
(colours, gridline lines, caches).

\* The harness's small evaluator computes expected values only for SUM/AVERAGE/MIN/MAX/COUNT
and arithmetic; dependents that use other functions are counted as UNPROVEN, not as passes.
The new functions are checked by `formula_more_tests.blood` against documented examples instead.

### Style check with openpyxl (an independent reader)

- Public: 624 of 624 cell styles equal (100%); layout equal in 11 of 11 files; edits 11 of 11 correct.
- What it compares is described in the stage 4 notes: font, fill, borders, number format and
  alignment per cell; merges, widths, heights, hidden rows and columns, panes, autofilter and tab
  colour per sheet; with `--edits`, five toolbar commands on one cell.

## Real files (private, local only; aggregate numbers only)

- 5 of 5 open; 1,558 of 1,558 cells match the stored values (100%)
- 5 of 5 saved; on reopen every file is at 100% for values and format where comparable; lost
  features 0; lost zip parts 0; package problems 0
- openpyxl style check: 1,558 of 1,558 cell styles equal (100%); layout equal in 5 of 5; edits 5 of 5
- none of these files contains formulas, so FORMULA and EDIT are n/a for them

## Stage 11 checks (`blood test`, 118 tests)

| SPEC | What | How it is checked | Result |
|---|---|---|---|
| S11-1 | drop .xlsx / .csv / .tsv on the window, the Finder or Dock icon; .xls explained, not opened; a window with unsaved changes opens the drop in a new window | `files_tests.blood` (hand-over file, .xls message, non-spreadsheet refused); the helper's log shows it loaded, registered the window and installed the open-documents handler | pass; a drag by hand from Finder UNPROVEN (no windows during tests) |
| S11-2 | untitled Cmd+S asks Save As; close, quit, New and Open with changes ask Save / Don't save / Cancel; CSV asks once (keep CSV or .xlsx) | `files_ui_tests.blood`; screenshot of Cmd+Q through the window host's quit event | pass |
| S11-3 | autosave 3 s after the last change, newest timer only, waits for dialogs and edits, atomic write, title states, toggle kept in settings | `files_ui_tests.blood` (debounce), `files_tests.blood` (atomic write, settings, titles) | pass |
| S11-4 | versions before each save (autosave: one per 2 min), 50 a file and 200 MB in all, browse, read-only preview, restore kept as a version, save a copy | `files_tests.blood` (dedupe, order, pruning per file and in all, restore); `docs/stage11.png` | pass |
| S11-5 | CONTRIBUTING.md, CODE_OF_CONDUCT.md, issue and PR templates | files present | pass |
| S11-6 | 1.0.0-beta.1 zip (ad-hoc signed), SHA-256 file, release notes | `scripts/make-app.sh`; `codesign --verify --deep --strict` | pass |
| S11-7 | no regressions | 118 tests; harness 610/610 public (11 files), 1558/1558 private (5 files), 0 reopen problems; style check 624/624 and 11/11 public, 1558/1558 and 5/5 private | pass |
| S11-8 | tests run in the background | `scripts/test-all.sh`; a window count of the process during a screenshot run found 0 windows | pass |

Release build: app 3.8 MB on disk, `BloodSheet-1.0.0-beta.1-macos-arm64.zip` 1.9 MB
(1,980,281 bytes). The SHA-256 changes with every rebuild (zip timestamps); the release's
`.sha256` file is the one to check against.

## Stage 10 checks (`blood test`, 106 tests)

| SPEC | What | How it is checked | Result |
|---|---|---|---|
| S10-1 | charts read from the drawing and chart parts: type, bar direction, grouping, title, axis titles, legend and position, series names, references and caches, anchors | `charts_tests.blood` on `charts.xlsx` (7 charts on 2 sheets, a cross-sheet pie) | pass |
| S10-2 | drawn over the grid: frame, title, bars and columns (clustered and stacked), line with markers, pie slices, value gridlines and labels, category labels, axis titles, legend; cell borders do not show through; a chart scrolled under the headers is clipped there | `charts_ui_tests.blood` (box on screen, round value scale); `docs/stage10.png` and screenshots of the stacked charts, the pie and the dialog | pass |
| S10-3 | Insert ▸ Chart… on the selection (or the data around one cell): six types, title, axis titles, legend; series by column, a text first row names them, a text first column gives the categories; one undo step; Escape changes nothing; a range with no numbers is refused | `charts_ui_tests.blood` | pass |
| S10-4 | click selects (handle shows); drag moves; the corner handle resizes; Delete removes; Edit chart… from the chart's menu or a double-click; each is one undo step; unknown types cannot be edited | `charts_ui_tests.blood` drives the same Press, Drag, Release, Key and Context messages the view sends | pass; not dragged by hand |
| S10-5 | recalc updates the chart; inserting and deleting rows moves the anchor and the references; renaming a sheet renames the references | `charts_tests.blood`, `charts_ui_tests.blood` | pass |
| S10-6 | round-trip: charts made in the app (loaded file, new sheet, new workbook) keep type, grouping, titles, legend, references and anchor; a moved chart keeps its chart part byte for byte and only the anchor changes; untouched files keep drawing and chart parts byte for byte; deleting every chart drops the drawing | `charts_tests.blood`; an edited file (moved, inserted row, added and deleted charts) and a new workbook with all six types read back in openpyxl with the right types, titles, anchors and series, and pass a package check (content types and relationship targets) | pass |
| S10-7 | unknown types (area, scatter, doughnut, 3-D, combined, 100% stacked) shown as a labelled frame, movable and deletable, written back verbatim (only their references follow inserted rows) | `charts_tests.blood` (the area chart's part keeps its length; percent-stacked and combined plots are "other") | pass |
| S10-8 | canvas caps of 256 strokes and 128 triangles: bars are boxes, not shapes; line segments go 240 to a canvas and pie triangles 120 to a canvas, over as many canvases as needed; past 4,800 line points or 200 slices the frame says "Too many points to draw" | code review of `view.blood` (`line_plot`, `pie_plot`); screenshots | pass; no chart type is blocked |
| S10-9 | no regressions | all 106 tests; harness and style check at 100% on public (11) and private (5) | pass |

Not done in stage 10: series by rows (series always come from columns); data labels, trendlines,
axis number formats and fixed axis limits from the file are not drawn (they are kept in an
unedited chart's part); editing a chart from the file rewrites its chart part from the app's
fields, so its colours and styling are lost (moving or resizing keeps them); line and pie
shapes hide while a menu or dialog is open over the chart, and while the chart is scrolled
partly under the headers (the frame and labels stay); charts anchored to one cell or to absolute
positions are kept in the drawing but not shown.

## Stage 9 checks (`blood test`, 97 tests)

| SPEC | What | How it is checked | Result |
|---|---|---|---|
| S9-1 | notes read from the comments part; red marker in the corner; the active cell's note in a box beside it | `notes_tests.blood` (text, author, rich-text runs kept); `docs/stage9.png` | pass |
| S9-2 | new, edit, delete note; Shift+Return for a new line; one undo step; Escape changes nothing | `notes_ui_tests.blood` | pass |
| S9-3 | notes and links follow inserted and deleted rows | `notes_tests.blood` | pass |
| S9-4 | links read (web and mail through relationships, places, tooltip), drawn blue and underlined; `HYPERLINK` shows its name and carries its link | `notes_tests.blood`; `docs/stage9.png` | pass |
| S9-5 | Cmd+K, Insert tab and cell menu: text, web address or place (sheet and cell); link style; remove link; one undo step | `notes_ui_tests.blood` | pass |
| S9-6 | Cmd+click or "Open link": places select their sheet and cell; only http, https and mailto addresses go to the system (`/usr/bin/open`); the status bar shows the link | `notes_ui_tests.blood` (a `file:` link is refused) | pass; opening a browser was not run by hand |
| S9-7 | notes and links round-trip (edited, added, deleted, moved; new workbook; added sheet); untouched comments, drawing and relationship parts kept byte for byte; deleting every note removes the parts | `notes_tests.blood`; an edited file and a new one also read back in openpyxl with every note and link, and pass a package check (content types and relationship targets) | pass |
| S9-8 | CSV open (byte order mark, quotes, doubled quotes, line breaks, delimiter detection) and save (shown values, byte order mark, CRLF, quoting) | `notes_tests.blood` on `people.csv`, and a save and read back | pass |
| S9-9 | remove duplicates: region around one cell, headers guessed, columns to compare, case ignored, one undo step, counts in the status | `notes_tests.blood`, `notes_ui_tests.blood` | pass |
| S9-10 | text to columns: delimited (tab, semicolon, comma, space, other, consecutive, quotes) and fixed width; preview; one undo step | `notes_tests.blood`, `notes_ui_tests.blood` | pass |
| S9-11 | View tab "Freeze ▾" menu | `notes_ui_tests.blood` | pass |
| S9-12 | no regressions | all 97 tests; harness and style check at 100% on public (10) and private (5) | pass |

Also fixed in stage 9: data bars no longer cover numbers. Bars stay left of the widest value in
their column, because the drawing layer always paints shapes over text. `docs/stage8.png` was
retaken.

Not done in stage 9: threaded comments (the newer kind) are kept but not shown, and are dropped
from a sheet's relationships when its notes are edited; a link on a range of cells is read at its
top-left cell only; when notes are edited, a sheet's VML drawing is rewritten for notes only, so
form controls drawn in the same VML part would be lost (none of the test files has any).

## Stage 8 checks (`blood test`, 87 tests)

| SPEC | What | How it is checked | Result |
|---|---|---|---|
| S8-1 | every rule type read and drawn: cell value (8 operators), colour scales with 2 and 3 stops, data bars (with negatives and axis), icon sets of 3, 4 and 5, top/bottom N and N%, above/below average, duplicates and unique, text rules, blanks, errors, dates occurring, formula rules | `cf_tests.blood` checks the drawn mark (fill, scale colour, bar, icon) of every cell of `conditional.xlsx`; `docs/stage8.png` | pass |
| S8-2 | priority order, first rule to set a property wins it, stop if true | `cf_tests.blood` | pass |
| S8-3 | Rules menu (Home) and Conditional formatting menu (Data): highlight rules, top and bottom, data bars, colour scales, icon sets, new, manage, clear from selection or sheet | `cf_ui_tests.blood` | pass |
| S8-4 | rule dialog: 16 rule types, operator, typed values (Tab, Backspace), format presets, stop if true; OK is one undo step; Cancel and Escape change nothing | `cf_ui_tests.blood` (adds one rule of every type through the dialog) | pass |
| S8-5 | manage rules: list in priority order with swatch, range and stop flag; move up and down, stop if true, delete; OK is one undo step, Cancel changes nothing | `cf_ui_tests.blood` | pass |
| S8-6 | rules recalculate with their cells | `cf_tests.blood` (edit a value, the highlight follows) | pass |
| S8-7 | save and reopen: untouched rules kept byte for byte; edited sheets rewrite every rule from its fields, new formats go to `<dxfs>`, `x14` rules kept and linked by id | `cf_tests.blood` (marks equal before and after, one `x14` extension); harness and style check | pass |
| S8-8 | insert and delete move rules from a file and rules made in the app (ranges and formula references) | `cf_tests.blood` | pass |
| S8-9 | no regressions | all 87 tests; harness and style check at 100% on public (9) and private (5) | pass |

Not done in stage 8: editing an existing rule's settings in the manage dialog (delete it and
make a new one instead); custom colours for scales and bars beyond the presets; icon sets other
than the ten 2007 sets in the menus (files with any of the 2010 sets still draw them).

## Stage 7 checks (`blood test`, 80 tests)

| SPEC | What | How it is checked | Result |
|---|---|---|---|
| S7-1 | fill handle at the selection corner; drag in any direction fills, one undo step, selects the result | `smart_tests.blood` (press on the handle, drag, release, undo) | pass |
| S7-2 | fill rules: copy one value, number steps, date +1 day, "Item 1" to "Item 2" (leading zeros kept), formula references shift, styles copied, filling up or left counts back | `smart_tests.blood` | pass |
| S7-3 | Cmd+D fills down, Cmd+R fills right (copy, formulas shift) | `smart_tests.blood` | pass |
| S7-4 | function list while typing `=SU`; up to 8 names from the 301; Up and Down; Tab inserts `SUM(`; Escape closes the list and keeps editing; Return never takes a name | `smart_tests.blood` | pass |
| S7-5 | argument hint for the innermost call with the current argument in bold | `smart_tests.blood` (`SUM`, nested `SUMIF` inside `IF`, commas inside strings); `docs/stage7.png` | pass |
| S7-6 | range picking: click inserts a reference, drag makes a range, arrows move it, Shift+arrow grows it, typing ends picking | `smart_tests.blood` | pass |
| S7-7 | coloured references in the formula bar and matching outlines on the grid | `formula_refs` tested in `smart_tests.blood`; drawing shown in `docs/stage7.png` | pass |
| S7-8 | hide and unhide rows and columns (context menus and the Insert tab); arrows skip hidden lines; undo; round-trip | `smart_tests.blood`, `xlsx_tests.blood` (file from disk and a new workbook) | pass |
| S7-9 | double-click a column header edge fits the width to the longest text; undo | `smart_tests.blood`, `xlsx_tests.blood` (width round-trip) | pass |
| S7-10 | paste special: values, formulas, formats, transposed; a plain paste of our own copy brings formats | `smart_tests.blood` (formulas shift per source cell, transposed references swap row and column offsets) | pass |
| S7-11 | no regressions | all 80 tests; harness and style check at 100% on public and private | pass |

The stray "chnel" text in the first stage 6 screenshot was real keystrokes typed while the
screenshot window had focus: typing reached the grid behind the open dialog. Fixed in stage 6
(`type_text` ignores text while a dialog is open; text with a menu open only closes the menu),
with tests; the screenshot was retaken.

## Stage 6 checks

| SPEC | What | How it is checked | Result |
|---|---|---|---|
| S6-1 | five tool tabs; every earlier toolbar command still on a tab | `ui_tests.blood` lists the ops of all tabs; `docs/stage6.png` | pass |
| S6-2 | Home: undo, redo, cut, copy, paste, paste values, B I U S, size, fill, colour, borders, alignment, wrap, merge, number format, Format Cells, clear | `ui_tests.blood` drives the same `tool` ops the buttons send | pass |
| S6-3 | insert and delete rows and columns; formulas on every sheet follow, `#REF!` for deleted cells; merges, widths, filter, conditional formats, lists and defined names move; one undo step; round-trip | `ui_tests.blood`, `formula_tests.blood` (reference rules), `xlsx_tests.blood` (`sheets.xlsx`: insert 2 rows, delete a column, save, reopen, check formulas, rules, widths, autofilter, defined name) | pass |
| S6-4 | AutoSum (Sum, Average, Count, Max, Min), insert function, show formulas, recalculate | `ui_tests.blood` | pass |
| S6-5 | Data tab: sort, filter, find, replace | stage 5 tests through the same ops | pass |
| S6-6 | View tab: freeze panes, top row, first column, unfreeze, gridlines | `ui_tests.blood` | pass |
| S6-7 | header clicks select a column, a row or the used range; shift extends | `ui_tests.blood` | pass |
| S6-8 | right-click menus on cells, row headers, column headers, sheet tabs; Escape closes | `ui_tests.blood` (Context and TabContext messages); menu checked in a screenshot | pass |
| S6-9 | Format Cells: five tabs, preview, OK applies only changes as one undo step, Cancel and Escape change nothing | `ui_tests.blood`; `docs/stage6.png` | pass |
| S6-10 | paste values | `ui_tests.blood` | pass |
| S6-11 | macOS menu bar | the shell's Edit menu sends Undo, Redo, Cut, Copy, Paste and Select All as key chords, which the app handles (Cmd+A added) | partial: custom menus BLOCKED (see below) |
| S6-12 | no regressions | all 72 tests; harness and style check at 100% on public and private | pass |

## Stage 5 checks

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

Measured for the stage 10 build on the Mac Studio (Apple silicon) with `/usr/bin/time -l`,
release build of Blood 0.0.26, best of three runs.
The 100k-cell file is 10,000 rows by 10 columns: 9 numbers and one `=SUM(A1:I1)` per row
(10,000 formulas), saved by openpyxl without cached values, so opening computes every formula.

| What | Value |
|---|---|
| `Blood Sheet.app` on disk | 3.7 MB |
| Zip to share (`dist/Blood-Sheet-macOS.zip`) | 1.9 MB (1,888,871 bytes) |
| Binary (`Contents/MacOS/blood-sheet`) | 3.59 MB (3,593,680 bytes) |
| Startup to first frame | about 0.3 s (screenshot mode exits after 1.10 s, of which 0.8 s is a fixed wait before the capture) |
| Startup with the 100k-cell file | about 0.6 s to first frame (1.39 s in screenshot mode) |
| Startup with `charts.xlsx` (7 charts) | about 0.3 s to first frame (1.10 s in screenshot mode) |
| Memory (max RSS), app with an empty sheet | 129 MB |
| Memory (max RSS), app with the 100k-cell file | 198 MB |
| Memory (max RSS), app with `charts.xlsx` | 132 MB |
| Memory (max RSS), headless with the 100k-cell file | 78 MB |
| Open 100k cells (headless, computes 10,000 formulas, writes JSON) | 0.31 s |
| Open + full recalc of 10,000 formulas | 0.57 s |
| Open + save 100k cells | 0.35 s (save alone about 0.04 s more than open) |

### Lines of code by module (Blood, including comments)

| Module | Files | Lines |
|---|---|---|
| Formula engine (parse, evaluate, 301 functions, names and hints, engine) | formula_parse, formula_eval, formula_more, formula_value, formula_engine, formula_names | 3,992 |
| Number formats | number_format | 884 |
| Workbook model, sheet operations, undo, find, sort, filter, lines, fill, hide, autofit, conditional formats, notes, links, CSV, data tools, charts | model, sheet_ops, sheet_lines, sheet_fill, cf, notes, charts | 3,270 |
| xlsx read and write (zip, XML, styles, sheets, conditional formats, notes and links, charts) | xlsx_zip, xlsx_xml, xlsx_read, xlsx_write, xlsx_sheets, styles, xlsx_cf, xlsx_notes, xlsx_charts | 3,611 |
| UI (input, chart input, view, tool tabs, menus, dialogs, charts, editing helpers, app entry) | input, input_charts, view, main | 4,985 |
| Headless harness entry | headless | 213 |
| Tests | *_tests (16 files) | 2,913 |
| Total | 45 files | 19,874 |

Scripts (Python and shell, harness, fixtures, icon, bundle, name check): 1,453 lines.

## Not proven here

- Stage 7 mouse work by a person (dragging the fill handle, picking ranges with the mouse,
  double-clicking a header edge) was not run by hand; the same Press, Drag and Release messages
  the view sends are tested, and the drawing is checked in `docs/stage7.png`.
- Autofit estimates text width from the character count and font size (Blood's ui package has
  no text measuring call), so a fitted column can be a little wider or narrower than the text.

- **Custom macOS menu bar menus (BLOCKED).** The Blood mac shell builds a fixed menu bar (app,
  Edit, View, Window) itself. `ui.Menu` in the ui package is only a menu builder and wire codec;
  nothing in the shell or `ui.app` installs one, so File, Format or Data menus cannot be added from
  Blood. The Edit menu works: its items arrive as the same key chords the app handles.
- Right-clicks and dialog clicks by a person: the menus and the dialog are tested through the
  messages the view sends (`Context`, `TabContext`, `Tool`), and the screenshots show them drawn.
- Inserting or deleting lines rewrites ranges in the sheet's own XML (merges, conditional formats,
  validations, hyperlinks, autofilter, x14 `xm:sqref`) and formulas in rules and defined names;
  charts follow too (anchors and series references, stage 10); a pivot table that points at the
  moved cells is not adjusted (pivot tables are not supported).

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
