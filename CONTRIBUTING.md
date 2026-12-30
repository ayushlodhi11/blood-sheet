# Contributing to Blood Sheet

Thanks for helping. Blood Sheet is a small, native macOS spreadsheet written entirely in
[Blood](https://blood-lang.org). Bug reports, fixes, new functions and tests are all welcome.

## Never commit private spreadsheets

Use only files you made yourself or that are clearly public. Work and personal spreadsheets
belong in `testdata/private/`, which must stay out of git: add it to `.git/info/exclude` and
check `git status` before every commit. Bug reports and pull requests may only attach public
sample files. Results from private files may be shared as counts only (for example "5 files,
1558 of 1558 cells match"), never with file names, sheet names or values.

## Set up

1. Install the pinned Blood version (see `BLOOD_VERSION`; today 0.0.26). Read the script first;
   it installs to `~/.blood`:
   ```sh
   curl -fsSL https://blood-lang.org/install.sh -o install.sh
   sh install.sh --version 0.0.26
   export PATH="$HOME/.blood/bin:$PATH"
   ```
2. You need macOS 15 or later on Apple Silicon, Python 3 with `openpyxl` (for the harness scripts: `pip3 install openpyxl`) and the Xcode
   command line tools (`clang`, for the drop helper in the app bundle).

## Build, run and test

| What | Command |
|---|---|
| Type-check | `blood check` |
| Unit and UI tests | `blood test` (or `blood test files_tests.blood` for one file) |
| Lint (must print `ok: 0 lint findings`) | `blood lint` |
| Build the binary | `blood build -o sheet` |
| Run it | `./sheet` or `./sheet path/to/book.xlsx` |
| Build the app and release zip | `./scripts/make-app.sh` (writes `build/Blood Sheet.app` and `dist/`) |
| Everything, in the background | `./scripts/test-all.sh` |

### Testing without windows popping up

`scripts/test-all.sh` runs `blood test`, `blood lint`, the build, the fidelity harness, the
style check and a few screenshots, and **never shows a window, takes focus or opens a dialog**:

- The harness and style check drive the engine with `./sheet --headless …` (no UI at all).
- Screenshots use `BLOOD_SHEET_SHOT=out.png ./sheet [file]`. In that mode the app renders one
  frame on an offscreen (headless) surface and writes the PNG; no window is created.
  `BLOOD_SHEET_UI=<tab>` or a demo name such as `file:versions` picks what is shown.
- In screenshot mode the file dialogs are stubbed (they return "cancelled"), links are not
  opened and no new windows are started.
- `BLOOD_SHEET_APPDIR` points settings, saved versions and drop files at a scratch folder
  instead of `~/Library/Application Support/blood-sheet`.

Results are in `build/test-all/`. Pass a folder to run the harness on other fixtures:
`./scripts/test-all.sh testdata/private` (keep those results to yourself, as counts).

### The fidelity harness

`scripts/real_xlsx_check.py` opens every `.xlsx` in a folder with the engine, compares cell
values with the values cached in the file, saves, reopens and compares again.
`scripts/style_check.py` does the same for styles, conditional formats, charts and toolbar edits.

```sh
BLOOD_SHEET_ENGINE="$PWD/sheet --headless" python3 -I scripts/real_xlsx_check.py testdata/public --phase all
python3 scripts/style_check.py testdata/public --engine "$PWD/sheet" --edits
```

`testdata/public/` holds small fixtures made by `scripts/make_fixtures.py`. New public fixtures
are welcome; make them with a script, never by copying a real workbook.

## Code layout

| Files | What |
|---|---|
| `model.blood`, `sheet_*.blood` | The workbook model: cells, sheets, undo history, fill, insert and delete |
| `formula_*.blood` | Formula parser, evaluator, dependency graph and the functions |
| `number_format.blood`, `styles.blood`, `cf.blood` | Number formats, cell styles, conditional formatting |
| `xlsx_*.blood` | Reading and writing `.xlsx` (zip, XML, sheets, styles, charts, notes) |
| `charts.blood`, `notes.blood` | Charts and notes and links |
| `input*.blood` | The app state and every user action (keys, mouse, tools, dialogs) |
| `view.blood` | Drawing: grid, tool tabs, dialogs |
| `files.blood` | Open, save, autosave, versions and drops (the host side) |
| `main.blood` | The window, the event loop and the screenshot demos |
| `headless.blood` | `sheet --headless` commands used by the scripts |
| `*_tests.blood` | Tests, next to the code they test |
| `scripts/` | Build, harness, fixtures, icon, the drop helper (`drop_shim.m`) and launcher |
| `docs/SPEC.md` | Acceptance tests for every stage; `docs/SCORECARD.md` the results |

## Style

- Small functions with a `///` line saying what they do and why, in plain words.
- No `std.sys` services in model or formula code; only `files.blood` and `main.blood` touch the
  file system, processes and the clock.
- Our own look: no other product's names, logos, icons or toolbar artwork.
- `blood lint` must stay at zero findings.

## Adding a function

1. Add the name (and a short argument hint) to `formula_names.blood`.
2. Implement it in `formula_eval.blood` or `formula_more.blood`, next to similar functions.
3. Add tests to `formula_more_tests.blood`, including an error case, for example
   `assert ev("=ABS(-7)") == "7"`.
4. Add it to `docs/FUNCTIONS.md` and run `python3 -I scripts/check_function_names.py`
   (it must print `ok`).

## Pull request checklist

- [ ] `./scripts/test-all.sh` passes (tests, lint, build, harness and style check on public fixtures)
- [ ] New behaviour has a test, and an acceptance line in `docs/SPEC.md` if it is user-facing
- [ ] No private spreadsheets, personal paths, names or secrets in the diff
- [ ] Screenshots, if any, were made from public fixtures
- [ ] The PR description says what changed and how you checked it

Please follow the [Code of Conduct](./CODE_OF_CONDUCT.md).
