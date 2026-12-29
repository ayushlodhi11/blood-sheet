# Fidelity scorecard: stage 4 (formatting)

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
| styles.xlsx (new) | 100.0% (71/71) | 100.0% (1/1) | 100.0% (6/6) | written | 100.0% | 100.0% | 100.0% | equal | none |
| types_inline.xlsx | 100.0% (12/12) | n/a | n/a | written | 100.0% | n/a | 100.0% | equal | none |
| types_shared.xlsx | 100.0% (12/12) | n/a | n/a | written | 100.0% | n/a | 100.0% | equal | none |

Every saved file also passes the package check (`structure_problems: []`).

\* The harness's small evaluator computes expected values only for SUM/AVERAGE/MIN/MAX/COUNT
and arithmetic; dependents that use other functions are counted as UNPROVEN, not as passes.

### Style check with openpyxl (an independent reader)

`scripts/style_check.py` saves each file through the app, rereads the original and the saved
file with openpyxl and compares, per cell: font (bold, italic, underline, strike, size, colour),
fill, borders (style and colour per side), number format and alignment; and per sheet: merges,
column widths (2 decimals), custom row heights, hidden rows and columns, frozen panes, autofilter
and tab colour. With `--edits` it also applies 5 toolbar commands (bold, fill, number format,
centre, all borders) to one cell through `sheet --headless style`.

- Public: 243 of 243 cell styles equal (100%); layout equal in 7 of 7 files.
- Edits: 7 of 7 files: the edited cell has exactly the new style, every other cell kept its
  style, layout unchanged, at most one new cell format per command.

## Real files (private, local only; aggregate numbers only)

- 5 of 5 open; 1,558 of 1,558 cells match the stored values (100%)
- 5 of 5 saved; on reopen, values match 100% in 5 of 5; harness format match 100% in the 2
  files the harness can compare (n/a in 3); lost features 0; lost zip parts 0; package problems 0
- openpyxl style check: 1,558 of 1,558 cell styles equal (100%); layout (merges, widths,
  heights, hidden, panes, filter, tab colour) equal in 5 of 5; edits 5 of 5 correct
- none of these files contains formulas, so FORMULA and EDIT are n/a for them

## Not proven here

- That Excel and Numbers open the saved files without a repair prompt: no copy of either app was
  run. The package check above covers the usual causes (content types, relationships, XML).
- Toolbar and menu clicks by hand: the commands are tested through the same `tool` function
  (unit tests and `--headless style`), and screenshots show the toolbar and an open colour menu,
  but no person clicked them.
- Allowed losses (SPEC S3-10): `calcChain.xml` is dropped on save. Nothing else was lost.
