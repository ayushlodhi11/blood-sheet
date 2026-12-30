# Blood Sheet: spec for stages 2 to 5

Stage 1 (grid) is done. This file is the acceptance spec for the rest. Every stage ends with a numbered test list; a stage is done only when each test is PROVEN by a command, not by reading code.

## Evidence base

Five real-world `.xlsx` files (private, never committed) and six synthetic fixtures (`testdata/public/`, made by `scripts/make_fixtures.py`) drive this spec. Counts below say "N of 5 real files".

What the 5 real files actually contain:

| Feature | Real files using it |
|---|---|
| Formulas (any) | **0 of 5** (all values are literal; no cached-value check is possible on real data) |
| Text cells as shared strings | 3 of 5 |
| Text cells as inline strings (`t="inlineStr"`, written by a library, not Excel) | 2 of 5 |
| Numeric cells | 5 of 5 (a minority of cells; most cells are text) |
| Multiple sheets (2 to 5) | 2 of 5 |
| Column widths | 4 of 5 |
| Frozen panes | 2 of 5 (one sheet in each is frozen; 6 sheets in total) |
| Fill colours, thin borders, wrapped text | 2 of 5 |
| Bold fonts | 2 of 5 |
| Merged cells | 1 of 5 (8 ranges) |
| Custom row heights | 1 of 5 |
| Autofilter | 1 of 5 |
| Defined names (one hidden Excel-internal filter name) | 1 of 5 |
| Custom number formats | 0 of 5 (every cell is General) |
| Conditional formatting, data validation, tables, charts, images, hyperlinks, comments, pivots, macros, external links | 0 of 5 |

Consequences:
- The real files are mostly a test of **stages 3 and 4** (open, save, look). Formula work (stage 2) must be proven on the synthetic fixtures; real files give only "open and do not corrupt".
- Rank of what to build, by real use: text cells (shared and inline) > column widths > frozen panes / fills / borders / wrap / bold (tied) > multi-sheet > merges / row heights / autofilter / defined names.

## Fidelity scorecard (definition)

Run: `python3 -I scripts/real_xlsx_check.py <folder> --phase all`. For each file:

- **Value match %** = cells whose value in the app (after OPEN, or after REOPEN of a saved file) equals the value stored in the original file, divided by all non-empty cells. Numbers compare to 1e-9 relative. Text compares exactly.
- **Formula match %** = formula cells whose recalculated value equals the Excel cached value, divided by all formula cells. "n/a" when a file has no formulas.
- **Formula round-trip %** = formula cells whose text is unchanged after save and reopen (ignoring case, spaces, a leading `=`), divided by all formula cells.
- **Format match %** = styled cells whose number format, font, fill, border and alignment are unchanged after save and reopen.
- **Merges / widths equal** = same merge ranges and same column widths per sheet.
- **Lost features** = every inventory counter (frozen panes, autofilter, defined names, row heights, charts, ...) that is non-zero in the original and different in the saved file, plus zip parts that disappeared. Printed as `lost` and `parts_lost`.

Targets: stage 3 = value 100%, formula round-trip 100%, merges and widths equal, lost features limited to a written, accepted list. Stage 4 = format match 100% on the fixtures and on the real files. Anything not measured prints `UNPROVEN`, never a pass.

## Test phases (apply to every stage and every file)

OPEN, FORMULA, EDIT, SAVE, REOPEN. The harness runs them per file:

1. OPEN: every cell value and every formula text loads; values equal the stored values.
2. FORMULA: every formula recalculates to the Excel cached value.
3. EDIT: change an input cell; the dependents update to the values recorded in `expected/<file>.edits.json` (the harness records up to 3 input to dependents sets per file, computed independently with a small evaluator for SUM/AVERAGE/MIN/MAX/COUNT and arithmetic; other formulas say `needs_engine` and are checked against a second recalculation of the original file instead).
4. SAVE: the app writes `.xlsx`.
5. REOPEN: the saved file loads; values, formulas, formats, merges, widths are unchanged; the zip XML is diffed against the original and every loss is listed.

Engine hook: `BLOOD_SHEET_ENGINE="<cmd>"` called as `<cmd> open|recalc|edit|save <in.xlsx> <out> [edits.json]`. Until the app has it, phases 1 to 4 print `STUB` and count as UNPROVEN. REOPEN needs only a saved file in `<folder>/saved/` and is already real.

---

## Stage 2: formula engine

Scope: parser, evaluator, dependency graph, recalculation. Functions: `SUM AVERAGE MIN MAX COUNT`, operators `+ - * / ^ & = <> < > <= >=` and unary minus, parentheses, cell and range refs, absolute refs (`$A$1`), cross-sheet refs (`Sheet!A1`, parsed now, resolved in stage 5), literals (number, text, TRUE/FALSE), error values.

Real-file need: **0 of 5** real files have formulas. Fixture need: `arith.xlsx`, `layout.xlsx`.

Acceptance tests:
- S2-1 `=A1+B2`, `=B2*C2`, `=-A1`, `=(A1+2)^2`, `=$D$8*2` give the values in `testdata/public/expected/arith.json`.
- S2-2 `SUM/AVERAGE/MIN/MAX/COUNT` over a range ignore text and blanks; COUNT counts numbers only.
- S2-3 Editing an input recalculates all direct and transitive dependents, each exactly once, in dependency order (every pair in `arith.edits.json` passes).
- S2-4 Circular reference shows `#REF!`-style error text in the involved cells (Excel says "circular reference" and shows 0; we show an error and never hang). 10,000-cell chain recalcs in under 1 second.
- S2-5 Division by zero shows `#DIV/0!`; a bad reference shows `#REF!`; an unknown function shows `#NAME?`. Errors propagate through dependents.
- S2-6 Formula bar shows formula text (`=A1+B2`); grid shows the value; typing `=` starts a formula; Esc cancels, Enter commits.
- S2-7 Copy-fill of a formula shifts relative refs and keeps absolute ones.
- S2-8 Number display: results use the same text as Excel General format (up to 11 significant digits; `0.1+0.2` shows `0.3`; huge and tiny values use `E+` notation).
- S2-9 FORMULA phase on every synthetic file with formulas: 100% of cached values reproduced for functions in scope; out-of-scope functions show `#NAME?` and are counted separately, never silently wrong.
- S2-10 EDIT phase passes for all recorded pairs in the fixtures.

## Stage 3: open and save .xlsx

Scope: read and write the OOXML zip (stdlib-free parser in Blood or via system `unzip`/`zip`; decide in the stage plan), sheets, cell types, formulas with cached values, shared and inline strings, shared formulas, sheet names, tab order.

Real-file need: every real file (5 of 5) must open. 3 of 5 use shared strings, 2 of 5 inline strings, 2 of 5 have several sheets.

Acceptance tests:
- S3-1 OPEN all 5 real files and all fixtures with no crash, correct sheet count and names, cell count equal to the inventory, value match 100%.
- S3-2 Both string encodings load identically (`types_shared.xlsx` equals `types_inline.xlsx` cell for cell).
- S3-3 Cell types: number, text, boolean, error (`#N/A`, `#DIV/0!`), blank-but-styled, text that looks like a number or a formula (`"123"`, `"=not a formula"` stay text).
- S3-4 Unicode, emoji, embedded newlines, leading and trailing spaces survive.
- S3-5 Numbers round-trip exactly (`0.1+0.2`, `1E+21`, `123456789012345`, `-1.234E-06`) using shortest round-trip text, not 6 digits.
- S3-6 Shared formulas (`<f t="shared">`) expand to one formula per cell on load; array formulas load as a read-only text formula with a visible notice (not lost silently).
- S3-7 SAVE writes a file Excel opens without a repair prompt. Proof: reopen in this app, plus structural check (`[Content_Types].xml` lists every part, relationships resolve, no duplicate shared strings required).
- S3-8 Saved formulas carry the cached value from our engine so viewers that do not recalc (Quick Look, previews) show numbers. `fullCalcOnLoad` is set so Excel recalcs anyway.
- S3-9 REOPEN every saved file: value match 100%, formula round-trip 100%, merges and widths equal, sheet order and names equal.
- S3-10 "What was lost" report: the scorecard prints every feature present in the original and missing in the saved file. Allowed losses (until stage 4/5): theme part, docProps author fields, calcChain. Anything else is a failing test.
- S3-11 Unsupported parts (charts, images, pivots, external links, macros) are detected on open; the app warns once ("this file has N charts; they will be dropped on save") and Save As never overwrites the original without that warning.
- S3-12 File menu: Open (Cmd+O), Save (Cmd+S), Save As, dirty-dot in title bar; a file with 1,184 cells opens in under 1 second; a 100,000-cell file opens in under 5 seconds.
- S3-13 Defined names load and save (the hidden filter-database name that Excel creates for an autofilter is preserved).

## Stage 4: formatting

Scope: number formats, fonts (bold, italic, size, colour), fills, borders, alignment (horizontal, vertical, wrap), column widths, row heights, merged cells, frozen panes, autofilter dropdown arrows (display only), tab colours, hidden rows and columns.

Real-file need (in order): column widths 4 of 5; frozen panes 2 of 5; fills, borders, wrap, bold 2 of 5 each; merges, custom row heights, autofilter 1 of 5 each; custom number formats 0 of 5 (but fixtures use them).

Acceptance tests:
- S4-1 Column widths from file render proportionally (Excel width unit = about 7 pixels per character plus padding); resize by dragging the header edge; saved width reads back identical to 2 decimals.
- S4-2 Row heights: custom heights from file honoured; wrapped cells auto-grow rows unless a custom height is set.
- S4-3 Frozen panes: frozen rows and columns stay put while scrolling; set and clear from the menu; saved and reloaded identically (`pane` state, topLeftCell).
- S4-4 Fills and thin borders render per cell and round-trip with `format_match` 100% on the real files and on `formats.xlsx`.
- S4-5 Bold, italic, font colour, font size round-trip; Cmd+B / Cmd+I toggle on the selection.
- S4-6 Wrapped text breaks at the column width and the row grows to fit it.
- S4-7 Number formats: `0.00`, `#,##0`, `#,##0.00`, `0%`, `0.00%`, currency, `yyyy-mm-dd`, `0.00;[Red]-0.00`, General. Display only changes; stored value is untouched. Dates are serial numbers (1900 system, with the 1900 leap-year bug kept) shown as dates.
- S4-8 Alignment: text left, numbers right by default; explicit left, centre, right honoured.
- S4-9 Merged ranges: display as one cell, selection snaps to the whole range, editing writes to the top-left cell, merges round-trip (`merges_equal` true).
- S4-10 Autofilter ref loads, shows arrows in the header row, and saves back (filtering itself is stage 5).
- S4-11 Hidden columns and rows stay hidden and round-trip; tab colour round-trips.
- S4-12 Style table hygiene on save: identical styles share one `cellXfs` entry; the file does not grow a new style per cell.
- S4-13 REOPEN diff for all 5 real files and all fixtures: `format_match` 100%, `lost` lists only accepted items.

## Stage 5: more functions, multiple sheets, undo, find, app bundle

Scope: wider function library, sheet tabs (add, rename, delete, reorder, cross-sheet refs), undo and redo, find and replace, conditional formatting and data validation (basic), sort and filter, `.app` bundle with icon and file association.

Real-file need: multi-sheet 2 of 5. No real file uses any function, conditional formatting or data validation, so priority inside stage 5 is: sheets, undo, find, bundle, then functions.

### Functions used by real files but not in the stage-2 list

None. 0 of 5 real files contain a formula, so no function is required by real data. Functions to add in stage 5 because real finance, logistics and reporting sheets almost always grow them (all appear in `functions.xlsx`): `IF IFERROR AND OR NOT ROUND ABS INT MOD COUNTIF SUMIF AVERAGEIF VLOOKUP HLOOKUP INDEX MATCH LEN LEFT RIGHT MID UPPER LOWER TRIM CONCAT TEXT SUMPRODUCT TODAY DATE`. Each needs a cached-value test in `functions.xlsx` before it is accepted; unknown functions must stay `#NAME?`.

Acceptance tests:
- S5-1 Every function above reproduces the cached values in `testdata/public/expected/functions.json` (FORMULA phase 100%).
- S5-2 Sheet tabs: add, rename (refs in formulas follow the rename), delete (refs become `#REF!`), reorder; cross-sheet formula `=SUM(Data!D3:D7)` computes and round-trips (`layout.xlsx`).
- S5-3 Defined names resolve in formulas (`=TotalValue`).
- S5-4 Undo and redo (Cmd+Z, Cmd+Shift+Z): at least 100 levels; covers cell edit, paste, fill, format change, sheet add/delete, column resize; undo of a formula edit restores dependents' values.
- S5-5 Find (Cmd+F) over all sheets, case option, next/previous, jump and select; Replace with Replace All reporting a count; works on formula text and displayed value (option).
- S5-6 Sort a range by one column (stable, numbers before text, blanks last) and a basic filter by value; both undoable.
- S5-7 Conditional formatting `cellIs` (greater than, less than, equal) loads, renders, round-trips (`layout.xlsx`); other rule types are preserved verbatim on save if not understood.
- S5-8 Data validation list dropdown loads, restricts input, round-trips.
- S5-9 `.app` bundle: `scripts/make-app.sh` makes `Blood Sheet.app` with icon and `Info.plist` declaring `.xlsx` document type; double-clicking an `.xlsx` in Finder opens it; app launches in under 2 seconds.
- S5-10 Full workflow on all 5 real files and all fixtures: OPEN, edit one input (fixtures), SAVE, REOPEN with scorecard: value 100%, formula round-trip 100%, format 100%, merges and widths equal, `lost` list empty or fully accepted.
- S5-11 Copy and paste between cells and out to other apps as tab-separated text; paste from a spreadsheet works.
- S5-12 Performance: 100 columns by 10,000 rows scroll at 60 fps (virtualised drawing); recalc of 10,000 formulas under 1 second.

### Stage 5 status (what was built and how it is proven)

- S5-1: 301 functions in all (238 new), listed by group in [FUNCTIONS.md](./FUNCTIONS.md). The
  harness evaluator only knows a few functions, so the new ones are checked by
  `formula_more_tests.blood` against documented results; FORMULA phase is 100% on every fixture.
- S5-2, S5-7, S5-8: `testdata/public/sheets.xlsx` (three sheets, cross-sheet `SUMIF`, `cellIs`
  rules, a data-bar rule kept verbatim, a list validation fed from another sheet); the round-trip
  test renames, adds, moves and deletes sheets, saves, reopens and checks values and rules.
- S5-4: 200 undo levels; tested for edits with dependents, paste, formats, column resize and sheet
  operations. Sort, filter and replace are undoable too.
- S5-9: the bundle is an AppleScript droplet around the Blood binary, because the Blood UI shell
  does not receive the macOS "open documents" event. Double-clicking in Finder is UNPROVEN (not
  runnable from the build sandbox).
- S5-12: open plus full recalc of 10,000 formulas over 100,000 cells takes 0.47 s; 60 fps scrolling
  was not measured. Sizes and timings: [SCORECARD.md](./SCORECARD.md), "Size and speed".
- Not built: dynamic arrays that spill (FILTER, SORT, UNIQUE, SEQUENCE).

## Stage 6: tool tabs, context menus, Format Cells dialog

Scope: replace the single toolbar with a tabbed tool area (Home, Insert, Formulas, Data, View) in
our own clean style, with our own labels (no copied icons or artwork); right-click menus on cells,
row headers, column headers and sheet tabs; a Format Cells dialog with a live preview; the macOS
menu bar items the Blood shell allows.

Acceptance tests:
- S6-1 The tool area has five tabs: Home, Insert, Formulas, Data, View. Clicking a tab shows its
  tools; the active tab is highlighted; every earlier toolbar command is still reachable from a tab.
- S6-2 Home: undo, redo, cut, copy, paste, paste values, bold, italic, underline, strike, font size,
  fill, font colour, borders, horizontal and vertical alignment, wrap, merge, number format,
  Format Cells, clear contents, clear formats.
- S6-3 Insert: insert rows above and columns to the left of the selection, delete the selected rows
  and columns, new sheet. Formulas on every sheet follow the move; references to deleted cells become
  `#REF!`; ranges grow or shrink; merges, widths, heights, filters, conditional formats, list
  validations and defined names move too; the change is one undo step and round-trips in `.xlsx`.
- S6-4 Formulas: AutoSum (Sum, Average, Count, Max, Min) writes a formula over the numbers above (or
  to the left of) the active cell; an insert-function menu starts `=NAME(` in the cell; Show
  formulas toggles raw formulas in the grid; Recalculate recomputes everything.
- S6-5 Data: sort ascending and descending, filter on and off, find, replace.
- S6-6 View: freeze panes at the cursor, freeze top row, freeze first column, unfreeze, gridlines on
  and off.
- S6-7 Clicking a column header selects the column, a row header the row, the corner the used range
  (selections cover the used cells, so commands stay fast on large sheets); shift-click extends.
- S6-8 Right-click on a cell (inside the selection keeps it; outside selects that cell): cut, copy,
  paste, paste values, insert row, insert column, delete row, delete column, clear contents, Format
  Cells, sort A to Z, sort Z to A, filter. On a row header: rows versions of the same. On a column
  header: columns versions, plus sort and filter. On a sheet tab: insert sheet, rename, delete, move
  left, move right, tab colour. Escape or a click elsewhere closes the menu.
- S6-9 Format Cells (Cmd+1, the Home button or the context menu) opens a dialog with Number,
  Alignment, Font, Border and Fill tabs, a preview of the active cell drawn with the pending choices,
  and OK and Cancel. OK applies only what changed to the whole selection as one undo step; Cancel and
  Escape change nothing; Return is OK.
- S6-10 Paste values pastes what cells show (numbers stay numbers), not their formulas.
- S6-11 macOS menu bar: the shell's Edit menu (Undo, Redo, Cut, Copy, Paste, Select All) drives the
  app's own commands; Select All (Cmd+A) selects the used range. Custom menu bar menus are built only
  if the Blood shell offers a way to add them (reported either way).
- S6-12 No regressions: all earlier tests pass; harness and style check stay at 100% on public and
  private files.

### Stage 6 status (what was built and how it is proven)

- S6-1, S6-2: the single toolbar became a tool area with Home, Insert, Formulas, Data and View
  tabs (`ribbon_tabs` and `ribbon_tools` in `input.blood`); our own word labels, no icons copied.
- S6-3: `sheet_lines.blood` rebuilds the engine with every formula rewritten by
  `adjust_refs` (`formula_parse.blood`) and moves styles, sizes, merges, filter, rules, list
  validations and defined names; ranges in the sheet's own XML are rewritten too. One undo step
  (whole snapshot). Round-trip test on `sheets.xlsx`.
- S6-7, S6-8: header clicks select up to the last used row or column, so commands stay fast on
  large sheets (the name box shows `B1:B5`, not `B:B`). Right-click or Ctrl-click opens the menu.
- S6-9: Format Cells opens with Cmd+1, the Home "Cells…" button or the context menu.
- S6-11: custom menu bar menus are BLOCKED: the Blood mac shell builds a fixed menu bar and
  offers no way to add menus. The shell's Edit menu drives the app's undo, redo, cut, copy, paste
  and select all.

## Stage 7: smart editing

Scope: fill handle and fill shortcuts, formula autocomplete with argument hints and range picking
with coloured references, hide and unhide rows and columns, autofit column width, paste special.
(Insert and delete rows and columns were built in stage 6.)

Acceptance tests:
- S7-1 Fill handle: a small square at the bottom-right corner of the selection; dragging it down
  or right fills the dragged cells, then the filled range is selected; one undo step.
- S7-2 Fill rules: one number or text copies; two or more numbers continue their step (1, 2 → 3, 4;
  10, 20 → 30); a single date continues by one day; text ending in a number counts up ("Item 1" →
  "Item 2"); formulas shift their relative references like a paste; cell styles are copied.
- S7-3 Cmd+D fills the selection down from its top row, Cmd+R right from its left column.
- S7-4 Autocomplete: typing `=SU` lists function names that start with the typed letters (up to 8),
  Up and Down move in the list, Tab inserts `SUM(` (Return still finishes the edit, so a
  formula is never changed by surprise); Escape closes the list.
- S7-5 Argument hint: inside a function call the hint shows its arguments, for example
  `SUMIF(range, criteria, [sum_range])`, with the current argument marked.
- S7-6 Range picking: while a formula is being typed and its last character is `=`, `(`, `,` or
  an operator, clicking a cell inserts its reference, dragging makes it a range, and arrow keys move
  the inserted reference; other clicks still finish the edit.
- S7-7 Coloured references: while editing a formula every reference gets its own colour, in the
  formula bar text and as a coloured outline around the cells it points to.
- S7-8 Hide and unhide rows and columns from the context menus and the Insert tab; hidden lines are
  skipped by the arrow keys and the grid, and round-trip in `.xlsx`; one undo step.
- S7-9 Double-clicking a column header's right edge sets the column width to fit its longest shown
  text (bounded); undoable; round-trips.
- S7-10 Paste special: paste values, formulas, formats only, and transposed (values and formulas
  turned with references shifted per cell); plain paste of our own copy brings formats too.
- S7-11 No regressions: all earlier tests pass; harness and style check stay at 100% on public and
  private files.

### Stage 7 status (what was built and how it is proven)

- S7-1 to S7-3: `sheet_fill.blood` (`Sheet.fill`), fill handle and Cmd+D / Cmd+R in `input.blood`;
  `smart_tests.blood`.
- S7-4 to S7-7: `ac_list`, `arg_hint`, `can_pick`, `formula_refs` in `input.blood`; names and
  signatures in `formula_names.blood`; drawing in `view.blood` (`formula_text`, `smart_overlays`).
  Return finishes the edit rather than taking a name, so a typed formula never changes by surprise.
- S7-8, S7-9: `Sheet.hide_lines`, `Sheet.show_lines`, `Sheet.autofit_col`; round-trip in
  `xlsx_tests.blood`. Autofit is an estimate from character count and font size.
- S7-10: `paste_as` and `transpose_formula`; `smart_tests.blood`.

## Stage 8: conditional formatting

Scope: every common conditional format rule type, drawn on the grid, editable from the Home tab
and a manage-rules dialog, and kept through save and reopen (including the 2010 `x14` extension
where a file uses it). New public fixture `testdata/public/conditional.xlsx` has one column per
rule type.

Acceptance tests:
- S8-1 Rule types read from a file and drawn: cell value (all eight operators), colour scale with
  2 and 3 stops (min, max, number, percent, percentile), data bar (min/max or number stops, solid
  fill, negative values drawn left of an axis when the file asks), icon sets with 3, 4 and 5
  icons (arrows, traffic lights, flags, symbols, ratings, quarters; reverse and icon-only),
  top/bottom N and N%, above/below average (and equal-or, and standard deviations), duplicate
  and unique values, text contains / does not contain / begins with / ends with, blanks and
  non-blanks, errors and no errors, dates occurring (yesterday, today, tomorrow, last 7 days,
  last/this/next week, last/this/next month), and formula rules (references relative to the top
  left cell of the range).
- S8-2 Several rules on one cell: highlight rules apply in priority order, the first rule that sets
  a property wins it, and "stop if true" stops later rules; colour scale, data bar and icon draw
  together with highlight rules.
- S8-3 Home tab "Conditional" menu: highlight cells (greater than, less than, between, equal to,
  text contains, date occurring, duplicate values), top/bottom (top 10, top 10%, bottom 10,
  bottom 10%, above average, below average), data bars (colours), colour scales (presets), icon
  sets (presets), new rule, clear rules from the selection, clear rules from the sheet, manage
  rules. Rules that need a value open the rule dialog with the value field ready.
- S8-4 Rule dialog: pick the rule type, operator, one or two values (typed), and a format preset
  (light red fill with dark red text, yellow, green, red text, bold, red border-free fill); OK adds
  the rule to the selection as one undo step; Cancel or Escape changes nothing.
- S8-5 Manage rules dialog: lists the rules of the sheet (type, summary, range, a swatch) in
  priority order; select one to delete it, move it up or down, or toggle stop if true; changes are
  one undo step on OK.
- S8-6 Rules recalculate with their cells: editing a value changes what is highlighted, the colour
  scale and the bar lengths at once.
- S8-7 Save and reopen: every rule type round-trips (type, priority, operator, formulas, text,
  rank, percent, bottom, std dev, time period, colour stops, bar colour, icon set, reverse,
  show value, stop if true, format). New formats are added to `<dxfs>`. Files whose rules were
  not changed keep their rule XML byte for byte; `x14` rules (data bar extras, icon sets the 2007
  format cannot hold) are kept and follow ranges.
- S8-8 Insert and delete rows and columns move rules made in the app as well as rules from a file.
- S8-9 No regressions: all earlier tests, harness and style check at 100% on public and private.

### Stage 8 status (what was built and how it is proven)

- S8-1, S8-2, S8-6: `cf.blood` (`Sheet.cf_marks` works out fill, scale colour, bar and icon for the
  visible cells in priority order; formula rules are evaluated for each cell with references
  moved from the range's top-left); drawn in `view.blood` (`cell`, `cf_cell`). `cf_tests.blood`.
- S8-3 to S8-5: menus, rule dialog and manage dialog in `input.blood` (stage 8 section) and
  `view.blood` (`cf_dialog`, `cfm_dialog`); `cf_ui_tests.blood`. Undo now sees rule changes
  (`same_cf` in `sheet_ops.blood`).
- S8-7: `xlsx_cf.blood` reads every rule (keeping its XML), links `x14` rules by id, and on save
  keeps untouched XML or rewrites rules and the `x14` extension from their fields; new formats go
  to `<dxfs>` (`styles.blood`). `cf_tests.blood`; harness and style check.
- S8-8: `sheet_lines.blood` moves ranges and formula references of every rule.

## Stage 9: notes, links, CSV and data tools

Scope: cell notes, hyperlinks, CSV files, remove duplicates, text to columns and a freeze panes
menu. Notes and links round-trip in .xlsx. New public fixtures `testdata/public/notes_links.xlsx`
(notes, web and in-workbook links, `HYPERLINK` formulas, rows with duplicates, text to split)
and `testdata/public/people.csv` (semicolons, quotes, a line break inside quotes, accents).

Acceptance tests:
- S9-1 Notes are read from a file (legacy comments part) and shown: a red marker in the cell's
  top-right corner, and the note's text in a box beside the selected cell.
- S9-2 New note, edit note and delete note (Insert tab, cell menu); the note dialog takes typed
  text with Shift+Return for a new line; OK is one undo step; Cancel and Escape change nothing.
- S9-3 Notes follow insert and delete of rows and columns; a deleted cell's note goes.
- S9-4 Hyperlinks are read (web addresses through the sheet's relationships, places in the
  workbook through `location`, display text and tooltip) and drawn blue and underlined.
  `HYPERLINK(link, [name])` shows the name, and its link can be followed too.
- S9-5 Insert link (Cmd+K, Insert tab, cell menu): text to show, a web address or a place in
  this workbook (sheet and cell); OK is one undo step and gives the cell the link style.
  Remove link from the cell menu or the dialog.
- S9-6 Following a link (Cmd+click, or "Open link" in the cell menu): a place in the workbook
  selects that sheet and cell; a web or mail address is handed to the system only when it starts
  with http://, https:// or mailto:. The status bar shows a selected cell's link.
- S9-7 Save and reopen: notes and links round-trip, including rich-text notes that were not
  edited (kept as they were) and links in sheets added in the app or in a new workbook; untouched
  files keep their comments, drawing and relationship parts unchanged; the saved package passes
  the package check.
- S9-8 CSV open: UTF-8 with or without a byte order mark; quoted fields with commas, doubled
  quotes and line breaks; the delimiter (comma, semicolon, tab or bar) is detected; numbers and
  dates become values. CSV save writes the active sheet as shown, UTF-8 with a byte order mark,
  CRLF line ends, quoting only where needed, and says that only the active sheet was saved.
- S9-9 Remove duplicates (Data tab): on the selection (or the data around a single cell), with
  "my data has headers" and the columns to compare; compares shown text without case; keeps the
  first row of each group, moves the rest up inside the range; one undo step; the status says
  how many rows were removed and how many remain.
- S9-10 Text to columns (Data tab): on one column; delimited (tab, semicolon, comma, space, other;
  consecutive delimiters as one; quotes keep delimiters inside) or fixed width (break positions);
  a preview of the first rows; pieces go into the column and those to its right; numbers become
  values; one undo step.
- S9-11 View tab "Freeze ▾" menu: freeze panes at the selection, top row, first column, unfreeze.
- S9-12 No regressions: all earlier tests, harness and style check at 100% on public and private.

### Stage 9 status (what was built and how it is proven)

- S9-1 to S9-6: `notes.blood` (notes, links, `HYPERLINK` links, places, safe addresses), the
  stage 9 section of `input.blood` (dialogs, menus, Cmd+K, Cmd+click, following links) and
  `view.blood` (`notes_overlay`, `s9_dialog`); `notes_tests.blood`, `notes_ui_tests.blood`.
- S9-7: `xlsx_notes.blood` reads comments and hyperlinks and, for sheets that changed them,
  rewrites `<hyperlinks>`, the comments part, its VML drawing, the sheet's relationships and the
  content types; unedited rich-text notes are written back from their XML.
- S9-8: `csv_rows`, `csv_delimiter`, `csv_sheet`, `Sheet.csv_text` in `notes.blood`; open and save
  by file extension in `main.blood`.
- S9-9 to S9-11: `Sheet.region`, `Sheet.remove_duplicates`, `split_text`,
  `Sheet.text_to_columns` in `notes.blood`; the Freeze menu in `input.blood`.

## Stage 10: basic charts

Scope: bar and column charts (clustered and stacked), line charts and pie charts made from a
selected range, drawn over the grid, moved and resized with the mouse, and round-tripped in .xlsx
(a drawing part plus a chart part per chart). Chart types the app does not draw are kept as they
were and shown as a labelled frame. New public fixture `testdata/public/charts.xlsx` (one chart of
each type plus an area chart the app does not draw).

Acceptance tests:
- S10-1 Charts are read from a file: the sheet's drawing, each anchored chart frame and its chart
  part (type, bar direction, grouping, title, axis titles, legend and position, each series' name,
  category and value references, with the cached values as a fallback).
- S10-2 Drawn over the grid at their anchors: a white frame with the title, the plot (bars,
  columns, stacked segments, line with point markers, pie slices), value gridlines with axis
  labels, category labels, axis titles and a legend. Numbers over the grid stay readable: the
  frame covers the cells under it, and cell borders do not show through it.
- S10-3 Insert ▸ Chart… on a selected range: the dialog picks one of six types (column clustered,
  column stacked, bar clustered, bar stacked, line, pie) and sets the title, both axis titles and
  the legend; series come from columns, a text first row gives series names and a text first
  column gives categories. OK is one undo step; Cancel and Escape change nothing.
- S10-4 Click a chart to select it (handles show); drag it to move it; drag the bottom-right
  handle to resize it; Delete removes it; Edit chart… (double-click or the chart's menu) reopens the
  dialog. Each move, resize, delete or edit is one undo step.
- S10-5 Recalc updates the chart: editing a cell in a series' range redraws the chart with the new
  values; inserting or deleting rows and columns moves the chart's anchor and its references.
- S10-6 Save and reopen: charts made in the app (in a loaded file, a new sheet or a new workbook)
  round-trip with type, grouping, titles, legend, references and anchor; moved charts keep their
  chart part and change only the anchor; untouched files keep their drawing and chart parts
  byte for byte; the saved package passes the package check and reads back in openpyxl.
- S10-7 Unknown chart types (area, scatter, doughnut, 3-D, combined plots) are drawn as a labelled
  frame, can be moved, resized and deleted, and are written back verbatim.
- S10-8 Canvas limits: a canvas takes at most 256 strokes and 128 triangles, so bars are drawn as
  boxes, and lines and pie slices are split over as many canvases as they need; a chart with too
  many points to draw says so in its frame instead of drawing part of it.

### Stage 10 status (what was built and how it is proven)

- S10-1, S10-6, S10-7: `xlsx_charts.blood` reads the sheet's drawing (two-cell chart anchors;
  other anchors are kept verbatim) and each chart part (`parse_chart`), and for sheets whose
  charts changed rewrites the drawing, its relationships, the chart parts (unedited ones keep
  their XML with only the references patched, `patch_refs`; new and edited ones come from
  `chart_xml`), the sheet's `<drawing>` and the content types; `charts_tests.blood`.
- S10-2, S10-8: the stage 10 section of `view.blood` (`charts_layer`, `chart_body`, `line_plot`,
  `pie_plot`, `clip_edges`); `docs/stage10.png`.
- S10-3, S10-4: `input_charts.blood` (where charts are on screen, select, move, resize, delete,
  the chart dialog) and `charts.blood` (`Sheet.chart_from`, `add_chart`, `place_chart`);
  `charts_ui_tests.blood`.
- S10-5: `Sheet.chart_data` reads the cells on every frame; `sheet_lines.blood` and
  `Sheet.permute` move anchors and rewrite references.

## Stage 11: drag and drop, save flow, autosave, version history, release

Scope: opening files by dropping them, asking before changes are lost, saving by itself, keeping
earlier versions of a file, a guide for contributors, and a release build to download.

- S11-1 Drop to open. Dropping an .xlsx, .csv or .tsv file on the window opens it. Dropping it on
  the app in Finder or on the Dock opens it in a new window; double-clicking those files opens
  them too (document types for .xlsx, .csv, .tsv and .xls). A legacy .xls file is not opened: the
  app says "Old .xls files aren't supported yet — save as .xlsx in your spreadsheet app". If the
  window has changes that would be lost, a dropped file opens in a new window. Blood's mac shell
  has no file-drop event, so a small helper library of our own (built into the app and loaded by
  the launcher) takes window drops and open-document events and hands the paths to the app.
- S11-2 Save flow. A new workbook with changes asks Save As on Cmd+S. Close (window button), quit
  (Cmd+Q), New (Cmd+N) and Open (Cmd+O) with changes that would be lost ask Save / Don't save /
  Cancel; Save on an untitled workbook asks for a name first, and Cancel keeps everything. A CSV
  file: the first Cmd+S asks once whether to keep CSV (formatting and other sheets are lost) or
  Save As .xlsx; Save As offers the name with .xlsx.
- S11-3 Autosave (on by default; a File tab toggle turns it off and the choice is kept in the
  settings file). With a file on disk, changes are saved over that file 3 s after the last change:
  only the newest change's timer saves, nothing is saved while a dialog, a cell edit or a drag is
  under way (it waits), an unchanged workbook is not written, and the write goes to a temporary
  file that is renamed over the file. The title shows "Edited", "Saving…" and "Saved".
- S11-4 Version history. Before a save writes over a file, the file on disk is copied to
  `~/Library/Application Support/blood-sheet/versions/<key of the path>/<time>.<ext>` (not when it
  equals the newest version; autosaves keep at most one every 2 minutes). At most 50 versions per
  file and 200 MB in all; the oldest go first. File ▸ Browse versions… lists them (time, size);
  Preview shows one read-only (moving, copying and finding work; edits are refused); Restore
  saves the workbook as it is, keeps it as a version, then puts the chosen version back; Save a
  copy writes the version under a new name.
- S11-5 Contributing: CONTRIBUTING.md, CODE_OF_CONDUCT.md (Contributor Covenant 2.1), issue
  templates (bug report asks for a public sample file; feature request) and a pull request
  template.
- S11-6 Release: version 1.0.0-beta.1 in Info.plist; `scripts/make-app.sh` makes
  `dist/BloodSheet-<version>-macos-arm64.zip` (ad-hoc signed, not notarized), a SHA-256 file and
  `dist/RELEASE_NOTES.md` (features, size, requirements, opening an unsigned app, limits).
- S11-7 No regressions: all earlier tests, harness and style check.
- S11-8 Background testing: `scripts/test-all.sh` runs the tests, lint, build, harness, style
  check and screenshots without showing a window, taking focus or opening a dialog. Screenshots
  (`BLOOD_SHEET_SHOT`) render on an offscreen surface; in that mode file dialogs are stubbed and
  no links or new windows are opened.

### Stage 11 status (what was built and how it is proven)

- Window drops: the helper (`scripts/drop_shim.m`, `libbloodsheet-drop.dylib` in the bundle)
  loads, registers the window for file URLs and installs an open-documents handler (checked with
  its log). The app side (the hand-over file polled every 400 ms) is tested in
  `files_tests.blood`. A drag from Finder by hand was not run in this stage, because tests must not
  show windows.
- Finder and Dock icon drops and double-clicks go through the launcher's `on open` handler (one
  window per file), now with document types for .xlsx, .csv, .tsv and .xls.
- Save flow, autosave, versions, preview, restore, pruning and atomic writes: `files_tests.blood`
  and `files_ui_tests.blood` (12 tests). Cmd+Q on an untitled workbook with changes was shown
  through the window host's own quit event (screenshot demo `file:quit`).
- Release: `dist/BloodSheet-1.0.0-beta.1-macos-arm64.zip`, its `.sha256` file and
  `dist/RELEASE_NOTES.md` (from `docs/RELEASE_NOTES.md`); `docs/stage11.png` shows the versions
  dialog on a copy of the public `sheets.xlsx` fixture.

## Regression rules

- Fixtures are regenerated by `python3 -I scripts/make_fixtures.py`; expected values by `python3 -I scripts/real_xlsx_check.py testdata/public --phase expected`. Both are deterministic and committed.
- The private folder is local only. It must never be committed, never named in any file, and never quoted in tests, logs or commit messages. Only counts like those above may appear in public files.
