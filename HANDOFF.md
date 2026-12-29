# Handoff: stage 1 (grid and editing)

## Status

Done: a native macOS window with column letters, row numbers, a 100 x 10,000 grid
(only visible cells are built), a name box, a formula bar, a status bar, selection,
editing, keyboard navigation, and copy/cut/paste through the system clipboard.

Checked:
- `blood test`: 12 tests pass (`model_tests.blood`, `input_tests.blood`)
- `blood check` and `blood lint`: clean
- `blood build -o sheet`: builds
- `docs/stage1.png`: a real frame of the running window, saved by the app itself in
  screenshot mode (`BLOOD_SHEET_SHOT=...`)

Not yet checked by hand: real keyboard, mouse, wheel and clipboard events in the live
window. The screenshot's input went through the same `sheet.input.update` messages
the window sends, and the unit tests cover the logic, but no person has typed into it
yet. First thing to try: run `./sheet`, click a cell, type, press Enter, Tab, the
arrows, Cmd+C and Cmd+V.

## Limits (by design for stage 1)

- Values are plain text; no formulas (stage 2). The cell store is `Map<Addr, str>` in
  `model.blood`, ready for a formula layer.
- Fixed column width and row height; long text is cut with "..." rather than spilling
  into the next cell.
- Cut clears the source cells at once (other apps wait until paste).
- No caret movement inside a cell while editing: the arrows commit and move, as in
  "Enter" mode elsewhere. Editing happens in the cell, not in the formula bar.
- Scrolling moves by whole rows and columns. There are no scrollbars.
- No undo. No save or load (stage 4).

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

## How to run

```sh
export PATH="$HOME/.blood/bin:$PATH"   # blood 0.0.26, see BLOOD_VERSION
cd blood-sheet
blood test                              # 12 tests
blood build -o sheet && ./sheet         # the app
./scripts/make-app.sh                   # build/Blood Sheet.app
BLOOD_SHEET_SHOT="$PWD/docs/stage1.png" ./sheet   # redo the screenshot
```

## Next (stage 2: formulas)

Add a parser and evaluator next to `model.blood` (`=A1+B2`, ranges, `SUM`/`AVERAGE`/`MIN`/`MAX`),
a dependency graph for recalculation, and show computed values in cells while the
formula bar keeps the raw text.
