# Fidelity scorecard: stage 3 (open and save .xlsx)

Made with `BLOOD_SHEET_ENGINE="$PWD/sheet --headless" python3 -I scripts/real_xlsx_check.py <folder> --phase all`
(definitions in [SPEC.md](./SPEC.md)). Every phase ran for real; none printed STUB.

## Public fixtures (`testdata/public/`)

| File | OPEN | FORMULA | EDIT | SAVE | REOPEN value | Formula round-trip | Format | Merges and widths | Lost |
|---|---|---|---|---|---|---|---|---|---|
| arith.xlsx | 100.0% (41/41) | 100.0% (15/15) | 100.0% (32/32) | written | 100.0% | 100.0% | 100.0% | equal | none |
| formats.xlsx | 100.0% (24/24) | 100.0% (1/1) | 100.0% (2/2) | written | 100.0% | 100.0% | 100.0% | equal | none |
| functions.xlsx | 100.0% (35/35) | 100.0% (20/20) | 100.0% (3/3), 21 dependents UNPROVEN* | written | 100.0% | 100.0% | n/a | equal | none |
| layout.xlsx | 100.0% (34/34) | 100.0% (9/9) | 100.0% (6/6) | written | 100.0% | 100.0% | 100.0% | equal | none |
| types_inline.xlsx | 100.0% (12/12) | n/a | n/a | written | 100.0% | n/a | 100.0% | equal | none |
| types_shared.xlsx | 100.0% (12/12) | n/a | n/a | written | 100.0% | n/a | 100.0% | equal | none |

Every saved file also passes the package check (`structure_problems: []`): each part has a
content type, every internal relationship resolves, all XML parses.

\* The harness's small evaluator computes expected values only for SUM/AVERAGE/MIN/MAX/COUNT
and arithmetic; dependents that use other functions are counted as UNPROVEN, not as passes.

## Real files (private, local only; aggregate numbers only)

- 5 of 5 open; 1,558 of 1,558 cells match the stored values (100%)
- 5 of 5 saved; on reopen, values match 100% in 5 of 5; formats unchanged in the 2 files with styled cells
- merges and column widths equal in 5 of 5; lost features 0; lost zip parts 0; package problems 0
- none of these files contains formulas, so FORMULA and EDIT are n/a for them
- slowest open: 0.02 s. A generated 100,000-cell file opens in about 0.07 s and saves in about 0.1 s.

## Not proven here

- That Excel and Numbers open the saved files without a repair prompt: no copy of either app was
  run. The package check above covers the usual causes (content types, relationships, XML).
- Allowed losses (SPEC S3-10): `calcChain.xml` is dropped on save (with its relationship and
  content type) so other apps rebuild it. Nothing else was lost on any file.
