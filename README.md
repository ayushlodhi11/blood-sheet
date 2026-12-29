# Blood Sheet

A small spreadsheet app for macOS, written in [Blood](https://blood-lang.org).
It opens a native window (GPU-drawn through Blood's `ui` package), with a
layout you will know from other spreadsheets and its own clean style.

This is a fun project and an early stage. Stage 1 is a grid that holds plain text.
Formulas come next.

![Blood Sheet, stage 1](docs/stage1.png)

## What works (stage 1)

- Native macOS window, columns A to CV, rows 1 to 10,000; only the visible cells are drawn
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
window as a PNG, and quits. That is how [docs/stage1.png](docs/stage1.png) was made.

## Code

| File | What it holds |
|---|---|
| `model.blood` | the sheet: a sparse map of cells keyed by (row, col), cell names, copy/paste text |
| `input.blood` | app state and the pure update function: selection, editing, keys, scrolling |
| `view.blood` | drawing: name box, formula bar, headers, the visible part of the grid |
| `main.blood` | the window and event loop, plus the system clipboard |
| `*_tests.blood` | tests for the model and the input logic (`blood test`) |

## Roadmap

1. Grid and editing (this stage)
2. Formulas: `=A1+B2`, `SUM`, references, recalculation
3. Formatting and column widths
4. Open and save files (CSV, then xlsx)
5. Charts and polish

## License

MIT
