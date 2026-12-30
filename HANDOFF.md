# Handoff: stage 11 (drops, save flow, autosave, versions, release 1.0.0-beta.1)

## Status (stage 11)

Done:
- Drops: Blood 0.0.26 has no file-drop or open-document event (its FileDrop capability is
  reserved). Our helper `scripts/drop_shim.m` is built into the bundle as
  `Contents/MacOS/libbloodsheet-drop.dylib` and loaded by the launcher (`DYLD_INSERT_LIBRARIES`,
  `BLOOD_SHEET_SHIM=1`). It registers the window for file URLs and installs an open-documents
  handler, then writes paths to `<app dir>/drops/<pid>`; the app polls it every 400 ms
  (`drop_poll`). Finder/Dock icon drops go through the launcher's `on open` (a window per file).
  Document types: .xlsx, .csv, .tsv, .xls (the last only to say it is not supported).
- Save flow (`input_files.blood`): File tab; Cmd+N/O/S, Shift+Cmd+S; close and quit ask through
  `ClosePolicy.Ask` / `QuitPolicy.Ask` and `on_close` / `on_quit`; CSV keep-or-xlsx question.
- Autosave and versions (`files.blood`): 3 s debounce by generation (`History.rev` marks
  changes), atomic writes, versions under `~/Library/Application Support/blood-sheet/versions`,
  pruning, browse / preview / restore / save a copy, settings file.
- Background testing: `BLOOD_SHEET_SHOT` renders with `Runner.open_headless` (no window); file
  dialogs, links and new windows are stubbed in that mode; `scripts/test-all.sh`.
- CONTRIBUTING.md, CODE_OF_CONDUCT.md, `.github` templates; release notes template
  `docs/RELEASE_NOTES.md` filled into `dist/` by `scripts/make-app.sh` (version 1.0.0-beta.1).

Checked: 118 tests, 0 lint findings, harness and style check 100% public and private
(aggregates in `docs/SCORECARD.md`), `codesign --verify --deep --strict`.

Open: a drag from Finder onto the window by hand was not run (tests may not show windows);
autosaves keep at most one version every 2 minutes (manual saves always keep one).

## Earlier: stage 10 (basic charts)

## Status (stage 10)

Done:
- Charts (`charts.blood`, `xlsx_charts.blood`, `input_charts.blood`, stage 10 section of
  `view.blood`): clustered and stacked column and bar charts, line charts and pie charts are read
  from the drawing and chart parts, drawn over the grid (title, gridlines, value and category
  labels, axis titles, legend) and saved. The frame covers the cells under it and cell borders do
  not show through it. A chart scrolled partly under the headers is clipped at the headers.
- Insert ▸ Chart… on the selection or the data around one cell: six types, title, both axis
  titles, legend. Series come from columns: a text first row names them and a text first column
  gives the categories.
- Click selects a chart; drag moves it; the bottom-right handle resizes it; Delete removes it;
  double-click or the chart's menu opens Edit chart…. Each of these is one undo step.
- Recalc redraws the chart (values are read from the cells on every frame). Inserting or deleting
  rows and columns moves anchors and references; renaming a sheet renames the references.
- Round-trip: untouched files keep their drawing and chart parts byte for byte. A moved chart
  changes only its anchor. An unedited chart keeps its part, with only references patched. Charts
  made in the app are written from their fields, in a loaded file, a new sheet or a new workbook.
- Unknown types (area, scatter, doughnut, 3-D, combined, 100% stacked) show as a labelled frame,
  can be moved, resized and deleted, and are written back verbatim.
- Canvas caps (256 strokes, 128 triangles a canvas): bars are boxes; line segments go 240 to a
  canvas and pie triangles 120 to a canvas. No chart type is blocked.
- Fixture `testdata/public/charts.xlsx` (one chart of each type plus an area chart); demos
  `BLOOD_SHEET_UI="insert:chart|charts|stacked|pie"`; `docs/stage10.png`. Version 0.10.0.
- Size and speed re-measured into `docs/SCORECARD.md`.

Checked:
- `blood test`: 106 pass. `blood lint`: 0 findings. Build and make-app 0.10.0 (3.7 MB app, 1.9 MB
  zip).
- Harness: public 11 files, 610/610; private 5 files, 1,558/1,558. Nothing lost.
- openpyxl style check: public 624/624, private 1,558/1,558; edits 11/11 and 5/5.
- An edited file and a new workbook with all six types read back in openpyxl with the right types,
  titles, anchors and series, and pass a package check.

Open:
- Series always come from columns. Data labels, trendlines, axis number formats and fixed axis
  limits are not drawn.
- Editing a chart that came from a file rewrites its part from the app's fields, so its own
  colours are lost. Moving or resizing keeps them.
- Line and pie shapes hide while a menu or dialog covers the chart, and while it is scrolled
  partly under the headers.
- One-cell and absolute anchors are kept but not shown.
- Charts were not dragged by hand: the same messages are tested.

## Status (stage 9)

Done:
- Notes (`notes.blood`, `xlsx_notes.blood`): read from the comments part; a red marker in the
  cell corner and the active cell's note beside it; new, edit and delete from the Insert tab and
  the cell menu (Shift+Return for a new line). Rich-text notes that were not edited are written
  back as they were.
- Links: web, mail and in-workbook links read and written (relationships and `location`);
  `HYPERLINK` formulas show their name and carry a link. Cmd+K, Insert tab or cell menu; Cmd+click
  or "Open link" follows (places select the sheet and cell; only http, https and mailto go to
  `/usr/bin/open`). The status bar shows the selected cell's link.
- CSV: open by extension (.csv, .tsv, .txt) with delimiter detection, quotes and a byte order
  mark; save when the name ends in .csv or .tsv (active sheet, shown values, UTF-8 with byte order
  mark, CRLF).
- Data tab: Remove duplicates (region around one cell, headers guessed, columns to compare, case
  ignored) and Text to columns (delimited or fixed width, with a preview). View tab: Freeze menu.
  Insert tab: Hide and unhide moved into a menu to make room for Note, Delete note and Link.
- Data bars stop short of the widest number in their column (the coordinator's stage 8 nit).
- Fixtures `testdata/public/notes_links.xlsx` and `people.csv`; demos
  `BLOOD_SHEET_UI="insert:note|link|dedup|t2c"`, `"view:freeze"`; `docs/stage9.png`.

Checked: `blood test` 97 pass; `blood lint` 0 findings; build and make-app 0.9.0 (3.5 MB app,
1.8 MB zip); harness public 10 files 567/567 and private 5 files 1,558/1,558, nothing lost;
openpyxl style check public 581/581 and private 1,558/1,558, edits 10/10 and 5/5. An edited file
and a new workbook with notes and links read back in openpyxl and pass a package check.

Open:
- Threaded comments are kept but not shown, and are dropped from a sheet's relationships when its
  notes are edited. A link on a range is read at its top-left cell.
- Editing notes rewrites the sheet's VML drawing for notes only (form controls in it would go).
- Opening a browser from a link was not run by hand (the app runs `/usr/bin/open`).
- Stage 10 next: basic charts.


## Status (stage 8)

Done:
- Every common rule type is read, drawn and saved (`cf.blood`, `xlsx_cf.blood`): cell value with 8
  operators, colour scales (2 and 3 stops), data bars (2007 bars and `x14` bars with negatives and
  an axis), icon sets of 3, 4 and 5 (drawn with Unicode glyphs), top/bottom N and N%, above/below
  average, duplicates and unique, text contains / not / begins / ends, blanks, errors, dates
  occurring, and formula rules. Priority order and stop if true.
- Home tab "Rules ▾" and Data tab "Conditional formatting ▾" menus with sub-menus for top and
  bottom, data bars, colour scales and icon sets; quick rules apply at once.
- New-rule dialog (16 types, operator, typed values with Tab between them, format presets, stop
  if true) and a manage-rules dialog (move up and down, stop if true, delete; Up and Down keys
  scroll long lists). OK is one undo step; Cancel and Escape change nothing.
- Save: sheets whose rules were not changed keep the rule XML byte for byte; changed sheets get
  every rule and the `x14` extension rewritten from fields, new formats added to `<dxfs>`.
- Fixture `testdata/public/conditional.xlsx` (one column per rule type); demos
  `BLOOD_SHEET_UI="home:cf[:<type>]"`, `"home:cfm"`, `"home:rules"`; `docs/stage8.png` shows the
  manage dialog over the fixture.

Checked: `blood test` 87 pass; `blood lint` 0 findings; build and make-app 0.8.0 (3.4 MB app,
1.7 MB zip); harness all phases public 9 files 527/527 and private 5 files 1,558/1,558, nothing
lost; openpyxl style check public 541/541 and private 1,558/1,558, edits 9/9 and 5/5.

Open:
- An existing rule's settings cannot be edited in place (delete and make a new one).
- Scale and bar colours are presets only; the menus offer the ten 2007 icon sets.
- Mouse work in the dialogs was not run by hand; the same Tool messages are tested.
- Stage 9 next: notes and comments, hyperlinks, CSV, remove duplicates, text to columns, freeze menu.


## Status (stage 7)

Done:
- Fill (`sheet_fill.blood`, `Sheet.fill`): drag the small square at the selection's corner in any
  direction, or Cmd+D / Cmd+R. Series: numbers keep their step, a single date counts days, text
  ending in a number counts up (leading zeros kept); a single plain number copies. Formulas shift
  like a paste; styles are copied. A drag is one undo step and selects what it filled.
- Formula help while typing (`input.blood`, stage 7 section; `formula_names.blood`): a list of up
  to 8 of the 301 function names; Up/Down, Tab inserts `NAME(`, Escape closes it; Return always
  finishes the edit. An argument hint shows the innermost call with the current argument in bold
  (signatures for about 110 common functions, `NAME(…)` for the rest). The name list is checked
  against `docs/FUNCTIONS.md` by `python3 -I scripts/check_function_names.py`.
- Range picking: after `=`, `(`, `,`, `:` or an operator, a click inserts a reference, a drag makes
  a range, arrows move it and Shift+arrow grows it. References are coloured in the formula bar and
  outlined on the grid in the same colours.
- Hide and unhide rows and columns (context menus, Insert tab); arrows skip hidden lines; "Unhide"
  needs the neighbours selected. Fit width: double-click a column header edge, the column menu
  or the Insert tab. All undoable; hidden lines and widths round-trip.
- Paste special (Paste menu and cell menu): values, formulas, formats, transposed. Copies made in
  the app paste from the copied cells, so a plain paste brings formats and a transposed paste swaps
  each reference's row and column offsets (`transpose_formula`). Text from other apps pastes as text.
- Demo: `BLOOD_SHEET_UI="formulas:edit"` types a SUMIF into G3 in screenshot mode
  (`docs/stage7.png`, on `sheets.xlsx`).

Checked: `blood test` 80 pass; `blood lint` 0 findings; build and make-app (3.2 MB app, 1.6 MB
zip); harness all phases on public (8 files) and private (5): 100% wherever comparable, nothing
lost; openpyxl style check public 301/301 and private 1,558/1,558, edits 8/8 and 5/5.

Open:
- Mouse work by a person was not run by hand; the same messages are tested.
- Autofit estimates width from character count (no text measuring call in Blood's ui package).
- Stage 8 next: full conditional formatting with a manage-rules dialog and x14 round-trip.


## Status (stage 6)

Done:
- Tool area (`input.blood` `ribbon_tabs`/`ribbon_tools`, `view.blood` `toolbar`): Home, Insert,
  Formulas, Data and View tabs over one row of tools. Home: undo, redo, cut, copy, paste menu
  (paste, paste values), B I U S, size menu, fill, colour, borders, left/centre/right, wrap, merge,
  number format menu, Cells… (Format Cells), clear menu (contents, formats, all). Insert: rows
  above, columns left, delete rows, delete columns, new sheet. Formulas: AutoSum (Sum, Average,
  Count, Max, Min), Functions menu (starts `=NAME(`), show formulas, recalculate. Data: sort,
  filter, find, replace. View: freeze panes, top row, first column, unfreeze, gridlines.
- Insert and delete rows and columns (`sheet_lines.blood`): all formulas on all sheets are
  rewritten (`adjust_refs` in `formula_parse.blood`, `#REF!` for deleted cells, ranges shrink or
  grow), then the engine is rebuilt and recalculated. Styles, widths, heights, hidden lines,
  merges, filter, conditional formats, list validations, defined names (model and workbook XML),
  and range attributes in the kept sheet XML move with the cells. One undo step.
- Header clicks: column, row, corner (used range); shift-click extends. Cmd+A selects the used range.
- Context menus: right-click or Ctrl-click on a cell, row header, column header or sheet tab;
  Escape or a click elsewhere closes them (`menu_list` in `input.blood`).
- Format Cells dialog (Cmd+1): Number, Alignment, Font, Border, Fill tabs; preview of the active
  cell with the pending choices; OK (or Return) applies only what changed to the selection as one
  undo step; Cancel or Escape changes nothing. The grid ignores presses while it is open.
- Demo: `BLOOD_SHEET_UI="home:format:font"` opens the dialog after a file opens in screenshot
  mode; `BLOOD_SHEET_UI="home:context"` opens the cell menu. `docs/stage6.png` is the first.

Checked: `blood test` 72 pass; `blood lint` 0 findings; build and make-app (3.1 MB app, 1.5 MB
zip); harness all phases on public (8 files) and private (5): 100% wherever comparable, nothing
lost; openpyxl style check public 301/301 and private 1,558/1,558, edits 8/8 and 5/5.

Blocked:
- Custom macOS menu bar menus: the Blood mac shell builds a fixed menu bar (app, Edit, View,
  Window) and nothing installs a `ui.Menu`. The Edit menu items reach the app as key chords.

Open:
- Right-clicks and dialog clicks by a person were not run; the same messages are tested.
- Stage 7 next: fill handle, formula autocomplete, hide/unhide rows and columns, autofit, paste special.

## Status (stage 5)

Done:
- Sheets (`sheet_ops.blood`, `xlsx_sheets.blood`): add, rename (double-click a tab or Rename),
  delete, move left/right, tab colour menu. Formulas follow a rename (quoted when needed) and
  turn into `#REF!` when their sheet is deleted; defined names follow too. Saving adds and drops
  worksheet parts, relationships and content-type overrides, and rebuilds `<sheets>` and
  `<definedNames>` (localSheetId remapped).
- Undo/redo: Cmd+Z, Cmd+Shift+Z or Cmd+Y, toolbar buttons; 200 levels. Every message that
  changes the sheet runs inside `begin`/`end`; cells and formats are recorded as before/after
  pairs, sheet operations as whole snapshots. A step that changed nothing is dropped.
- Find and replace: Cmd+F (find bar under the formula bar), Cmd+H or Cmd+Option+F (replace),
  Cmd+G / Enter next, Shift+Enter previous; match case, whole cell, in formulas or in values;
  searches every sheet; Replace all reports the count.
- Sort A→Z / Z→A on the selection by the active column: stable, numbers before text, then
  booleans and errors, blanks last; formulas in moved rows are shifted. Filter: toolbar button
  sets an autofilter on the selection; the header arrows open a menu of values ("Show all" too);
  hidden rows are written back to the file.
- Conditional formats: `cellIs` (greater/less than, equal, not equal, between, >=, <=) are read
  with their `dxf` and drawn (fill, font colour, bold, italic); every rule stays in the sheet XML
  untouched, so other types (data bars, colour scales) are kept verbatim.
- List validation: a ▼ button beside the active cell opens the values (a quoted list or a range,
  also on another sheet); typing a value not in the list is refused with a status message.
- Functions: `formula_more.blood` adds 238 (301 in all): maths, statistics, text, dates, lookup
  (OFFSET and INDIRECT return ranges), finance, information, engineering. List and counts in
  `docs/FUNCTIONS.md` (regenerate with `python3 scripts/list_functions.py > docs/FUNCTIONS.md`).
  Function names that look like cell references (LOG10, ATAN2) are now read as functions.
- App: `scripts/make-app.sh` builds `build/Blood Sheet.app` (an AppleScript droplet holding the
  Blood binary, our own icon from `scripts/make_icon.py`, `.xlsx` document type) and
  `dist/Blood-Sheet-macOS.zip`. 3.0 MB on disk, 1.5 MB zipped.

Checked: `blood test` 65 pass; `blood lint` 0 findings; build and make-app; harness all phases on
public (8 files) and private (5): 100% wherever comparable, nothing lost; openpyxl style check
public 301/301 and private 1,558/1,558, edits 8/8 and 5/5. `docs/stage5.png`: `sheets.xlsx` with
three coloured tabs, conditional formats, the list button and the find bar.

Open:
- Double-clicking an `.xlsx` in Finder was not run (sandbox). If it does not open the file, the
  fallback is Open With, or `"build/Blood Sheet.app/Contents/MacOS/blood-sheet" file.xlsx`.
  The real fix is an "open documents" handler in the Blood UI shell (a Blood feature request).
- Dynamic arrays (FILTER, SORT, UNIQUE, SEQUENCE) need a spill model; not built.
- Filter menu shows at most 14 values; no search box. Sort is by one column.
- RAND is a simple xorshift seeded from the clock, recalculated on every change.


## Status (stage 4)

Done: `styles.blood` parses `styles.xml` and `theme1.xml` (fonts, fills incl. theme + tint and the
indexed palette, borders per side, alignment, number formats) into `Look`s the view draws.
`number_format.blood` renders format codes (sections, conditions, colours, digits, grouping,
scaling, percent, scientific, fractions, currency tags, dates/times with the 1900 leap-year bug).
The view draws per-cell fill, font colour, bold, italic (Helvetica Neue italic faces registered at
start; the system faces have none), underline and strike (1pt rules), size, alignment and indent,
wrapping; merged ranges as one box; borders on canvas layers of at most 240 strokes each; frozen
panes with a divider; hidden rows/columns skipped; autofilter arrows; tab colours. Toolbar: B I U S,
fill, font colour, borders menu, left/centre/right, wrap, merge/unmerge, number-format menu,
freeze. Cmd+B/I/U. Column resize by dragging the header edge. Merged selection snaps to the range.

Saving: an unformatted file copies `styles.xml` byte for byte. Edits append fonts, fills, borders,
numFmts and xfs (deduplicated by their XML) and update the counts, so existing style ids keep
their meaning. `<cols>`, `<mergeCells>` and `<sheetView>/<pane>` are rewritten only when they
changed (`cols_dirty`, `merges_dirty`, `panes_dirty`); otherwise the sheet XML outside
`sheetData` stays byte for byte.

Checked: `blood test` 56 pass, `blood lint` 0 findings, `blood build`, `./scripts/make-app.sh`.
Harness all phases on public (7 files) and private (5): format match 100% wherever comparable,
nothing lost. openpyxl style check: public 243/243, private 1,558/1,558, edits 7/7 and 5/5.
`docs/stage4.png`: the public fixture `styles.xlsx`.

Limits (stage 4): only solid fills (patterns other than solid draw as their fg colour or none);
gradient fills, diagonal borders, rotated text, shrink-to-fit, rich text runs and conditional
formats are kept on save but not drawn. Each toolbar command adds one cell format, so a chain of
commands leaves unused intermediate entries in the table (identical results are shared).
Row heights cannot be dragged yet; freeze uses the active cell.

## Status (stage 3)

Done: Cmd+O / Cmd+S / Cmd+Shift+S with macOS file dialogs (through `osascript`), a window title
with the file name and a dot while edited, `./sheet file.xlsx` to open at start. Reading: workbook,
several sheets (tabs at the bottom, click to switch), shared and inline strings, numbers, booleans,
errors, formulas with Excel's cached values (shown until a dependency changes, or F9), shared
formulas expanded, array formulas kept as text, column widths, hidden columns, row heights,
frozen panes (drawn), merged ranges (kept as data), defined names. Cross-sheet references and
defined names now work in formulas. Writing: values, formulas with cached results, shared strings
(inline strings stay inline), sheets, and every part we do not model copied through unchanged.
Headless CLI for the harness: `./sheet --headless open|recalc|edit|save in.xlsx out [edits.json]`.

Checked:
- `blood test`: 43 tests pass (formula 19, input 10, model 6, xlsx 8). `blood check`, `blood lint`
  (0 findings) and `./scripts/make-app.sh` pass.
- Harness on `testdata/public/`: OPEN, FORMULA, EDIT, SAVE, REOPEN all 100% on every file;
  nothing lost; saved packages pass the structure check. Table: `docs/SCORECARD.md`.
- Harness on the private files (local only): 5/5 open, 1,558/1,558 cells, reopen 100%, nothing
  lost. Only these aggregates are written anywhere.
- 100,000-cell file: opens in about 0.07 s, saves in about 0.1 s (headless).
- `docs/stage3.png`: the running app with the public fixture `layout.xlsx` (two sheet tabs,
  custom widths, hidden column F, a formula in the bar).

Not checked:
- Excel or Numbers opening a saved file (neither was run here). The structure check covers
  content types, relationships and XML; `calcChain.xml` is dropped so Excel rebuilds it, and
  `fullCalcOnLoad="1"` is set.
- The file dialogs and title by hand: `osascript` cannot run inside this agent's sandbox, so the
  open/save dialog path is untested by a person. The open/save code under it is the same code the
  headless mode and tests use.
- 21 EDIT dependents in `functions.xlsx` use functions the harness cannot evaluate itself; they
  are counted UNPROVEN, not passed.

## How saving works

`xlsx_write.blood` keeps the original file's parts. For each worksheet it replaces only
`<sheetData>` (and the `<dimension>` range) and keeps everything else byte for byte: views and
frozen panes, `<cols>`, merges, conditional formats, validation, autofilter, drawings. Rows keep
their original attributes (height, style) minus `spans`. Cells keep their style index `s`. A formula
whose text has not changed is written with its original `<f>` element, so shared and array
formulas keep their form; once a shared group's master changes, its children are written in full.
Shared strings are rebuilt. A new workbook gets a complete package of its own (content types,
rels, workbook, minimal styles, shared strings, sheets with widths, heights, freeze, merges).

Allowed loss (SPEC S3-10): `calcChain.xml`. Images, pivots, chart types other than the four drawn
(stage 10) and similar parts are not shown, but they are kept; on open the status bar lists them, and the first Cmd+S over that same
file says so and asks for a second Cmd+S.

## Limits (stage 3)

- Merged ranges are not drawn merged (the data is kept and saved).
- Rich text runs in shared strings lose their per-run formatting on save (the text is kept).
- No zip64 (files over 4 GB) and no encrypted files.
- Inserting/deleting sheets or renaming them is not in the app yet.
- Formats (number formats, fonts, fills) are kept on save but not drawn: stage 4.
- Excel's `_xHHHH_` escapes in strings are kept as written, not decoded.

## Stage 2 notes (formula engine)

### How the engine works

- `formula_parse.blood`: a lexer, then a precedence parser into a flat node list
  (`Formula.nodes`, children by index). `Formula.deps` lists every cell and range a
  formula reads. `shift_formula` rewrites references token by token, so text inside
  quotes is never touched.
- `formula_eval.blood`: `Book` holds raw text and parsed formulas; `Cache` holds results.
  `recalc` takes the changed cells, walks the formulas whose deps cover them (and their
  dependents, plus TODAY/NOW), clears those results, and recomputes only them. Cells
  being computed are marked, so meeting one again gives `#CIRC!`; `mark_cycle` then
  marks every cell on the loop.
- `formula_engine.blood`: `Engine.set` (store and recalc) and `Engine.peek` (read a
  cached value without computing; the view uses this).
- `model.blood`: `Sheet.set` feeds the engine; `Sheet.shown` is the displayed text.

### Limits (stage 2)

- Finding dependents scans every formula's deps for each changed cell: fine for
  thousands of formulas, slow for very large sheets. A reverse index (cell to formulas)
  is the next step if needed.
- No array formulas or spilling; a range where one value is needed gives `#VALUE!`
  (no implicit intersection).
- `TEXT` covers basic formats only: `0`, `0.00`, `#,##0.00`, `0%`, `$` prefixes,
  `yyyy mm dd mmm mmmm hh mm ss`. No `[colors]`, sections (`;`), or fractions.
- Date serials match other spreadsheets from 1900-03-01 on (the 1900 leap-year quirk
  before that is not copied).
- Cut and paste moves the formula text unchanged; formulas elsewhere that pointed at
  the cut cells are not re-pointed. Inserting or deleting rows does not exist yet.
- No cross-sheet references, names, or `R1C1` style.
- `General` display rounds to about 10 significant digits whatever the column width.

From stage 1 (unchanged): fixed column width, no caret inside a cell while editing,
no undo, no save or load.

## Blood quirks found (blood 0.0.26)

- `blood` writes lock files under `/tmp/blood-locks-<uid>` and the package cache under
  `~/.cache/blood`. `BLOOD_CACHE_DIR` and `BLOOD_PKG_CACHE` move some of it, but the
  lock path is fixed, so a sandboxed shell has to run `blood` without the sandbox.
- `blood pkg add ui` asks for permission first: `--allow-ffi --allow-callback blood_ui_live_relayout_cb`.
- `v.text_box` (text nodes) draws text only and ignores `bg` and `border` in the style.
  Wrap the text in a `v.row` that carries the fill and border (see `put` in `view.blood`).
- A `ui.app` window holds 256 live nodes by default. A grid needs more:
  `WindowSpec { capacity: 16384 }`.
- `ui.app.run` gives `on` no window handle, so the system clipboard is out of reach. This
  app runs its own `ui.app.Runner` loop (`main.blood`) and passes
  `r.window_handle(MAIN)` to `ui.engine.host_clipboard_read` and `host_clipboard_write`.
- Key and text events reach `v.on_input` only on the node with keyboard focus. The grid
  takes focus on click, and on start through `cmds.focus` in an `Init` message.
- `on_input` closures must be written `{ move e => ... }`.
- Slicing a `str` borrows it: `s[0..n]` returned from a function needs `.clone()`.
- `ui.WindowHost.screenshot(host, path)` saves the window's last frame as a PNG without
  Screen Recording permission. `screencapture` failed from this shell for lack of it.
- `fail` is a keyword: a function cannot be called `fail`.
- `$X` inside a string interpolates `X`; a literal `$` is written `$$` (tests with `$A$1`).
- `priv` is private to the file, so tests in `*_tests.blood` cannot call `priv` functions
  of another file.
- `while x.pop() is .Ok(v)` does not bind `v` in the body; use
  `loop { let .Ok(v) = try x.pop() else { break } ... }`.
- `??` needs an Option: on a `Result` write `r.ok() ?? default`.
- `blood test` cannot read files unless the test provides the service:
  `test "x" { provide { std.sys.SystemFs } { helper()? } }` with `helper() needs { std.sys.Fs }`.
- `std.sys.Env.arg(i)` counts from the first user argument in this build; the code looks for
  `--headless` at index 0 or 1 to be safe.
- There is no file dialog in `pkg/ui`; the app runs `osascript` with `choose file` / `choose file name`.

## How to run

```sh
export PATH="$HOME/.blood/bin:$PATH"   # blood 0.0.26, see BLOOD_VERSION
cd blood-sheet
blood test                                        # 56 tests
blood build -o sheet && ./sheet                   # the app (Cmd+O to open an .xlsx)
./sheet testdata/public/layout.xlsx               # open a file at start
./scripts/make-app.sh                             # build/Blood Sheet.app
BLOOD_SHEET_ENGINE="$PWD/sheet --headless" python3 -I scripts/real_xlsx_check.py testdata/public
python3 scripts/style_check.py testdata/public --engine ./sheet --edits   # openpyxl style check
BLOOD_SHEET_SHOT="$PWD/docs/stage4.png" "build/Blood Sheet.app/Contents/MacOS/blood-sheet" "$PWD/testdata/public/styles.xlsx"   # redo the screenshot
```

## Next (stage 5: polish)

Undo/redo, find, more functions, row-height drag, insert/delete rows and sheets.
