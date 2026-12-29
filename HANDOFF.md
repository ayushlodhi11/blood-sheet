# Handoff: stage 2 (formula engine)

## Status

Done: a cell that starts with `=` is a formula. The cell shows the result, the
formula bar shows the formula. Operators with spreadsheet precedence (unary minus
binds tighter than `^`, so `=-2^2` is 4), `%`, `&`, comparisons, references with `$`
markers, ranges, about 60 functions, error values, a dependency graph with dirty-only
recalculation, `#CIRC!` for circular references, formula shifting on copy/paste,
"General" number display, numbers right-aligned and errors in red.

Checked:
- `blood test`: 33 tests pass (`formula_tests.blood` 19, `input_tests.blood` 8,
  `model_tests.blood` 6). Expected function results are the values other spreadsheets
  give for the same formulas (written from their documented behaviour, not run side by side).
- `blood check` and `blood lint`: clean (0 findings)
- `./scripts/make-app.sh` (`blood build -o sheet`): builds
- `docs/stage2.png`: a real frame of the running window in screenshot mode. D3:D4 were
  pasted from D2 (`=B2*C2` becomes `=B3*C3`); it shows SUM, IF, VLOOKUP, ROUND and `#DIV/0!`.

Not yet checked by hand: typing formulas into the live window (the demo and tests
drive the same `sheet.input.update` messages).

## How the engine works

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

## Limits (stage 2)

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

## How to run

```sh
export PATH="$HOME/.blood/bin:$PATH"   # blood 0.0.26, see BLOOD_VERSION
cd blood-sheet
blood test                              # 33 tests
blood build -o sheet && ./sheet         # the app
./scripts/make-app.sh                   # build/Blood Sheet.app
BLOOD_SHEET_SHOT="$PWD/docs/stage2.png" ./sheet   # redo the screenshot
```

## Next (stage 3: formatting)

Number formats per cell (reuse `format_text`), column widths and text overflow into
empty neighbours, bold/colour, and a reverse dependency index if sheets get large.
