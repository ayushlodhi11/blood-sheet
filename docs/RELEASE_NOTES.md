# Blood Sheet @VERSION@ (beta)

A native spreadsheet app for macOS, written entirely in [Blood](https://blood-lang.org).
This is the first downloadable build. It is a fun project on a pre-alpha language: keep a copy
of any file you cannot lose (the app also keeps earlier versions of the files it saves; see
below).

## Download

| File | Size | SHA-256 |
|---|---|---|
| `@ZIP@` | @ZIP_SIZE@ | `@SHA256@` |

The app is @APP_SIZE@ on disk once unzipped. Check the download with
`shasum -a 256 @ZIP@` and compare it with the line in `@ZIP@.sha256`.

## Requirements

- macOS 15 (Sequoia) or later
- A Mac with Apple Silicon (M1 or later). There is no Intel build.

## Opening the app the first time

The app is signed ad hoc, not with a paid Apple Developer account, and it is not notarized.
macOS therefore warns the first time you open it. To open it:

1. Unzip the download and move **Blood Sheet.app** to Applications (optional).
2. Right-click (or Control-click) **Blood Sheet.app** and choose **Open**, then **Open** again in
   the dialog. You only do this once.
3. If macOS still says it cannot be opened: open **System Settings ▸ Privacy & Security**, scroll
   to the message about Blood Sheet, and click **Open Anyway**.

## What is in it

- **Grid and editing**: a grid up to the `.xlsx` limits, name box, formula bar, selection, in-cell
  editing, copy, cut and paste with the system clipboard, fill handle, autocomplete.
- **301 functions** in maths, statistics, text, dates, lookup, financial, logical and engineering
  groups; cross-sheet references, defined names, recalculation through a dependency graph.
- **Files**: open and save `.xlsx` and `.csv` / `.tsv`. Parts of a workbook the app does not show
  are written back as they were.
- **Drag and drop**: drop `.xlsx`, `.csv` or `.tsv` files on the window, on the app in Finder, or on
  its Dock icon.
- **Autosave and versions**: a file you opened or saved is saved by itself a few seconds after you
  stop typing (File ▸ Autosave turns this off). Before a save writes over a file, the old file is
  kept: File ▸ Browse versions… lists them, shows one read-only, restores it or saves a copy. Kept
  in `~/Library/Application Support/blood-sheet/versions` (50 per file, 200 MB in all).
- **Save flow**: closing, quitting, New or Open with unsaved changes asks Save / Don't save / Cancel.
- **Formatting**: fonts, fills, borders, alignment, wrap, merge, number formats, freeze panes.
- **Conditional formatting**: cell rules, top and bottom, colour scales, data bars, icon sets,
  formula rules.
- **Sheets, sort, filter, find and replace, undo** (200 levels), notes and links, data validation
  lists, remove duplicates, text to columns.
- **Charts**: clustered and stacked column and bar, line and pie charts: drawn, inserted, moved,
  resized, edited and saved.

## Known limits

- Legacy `.xls` files are not opened (save them as `.xlsx` in another spreadsheet app first).
- Drag and drop works when the app is started from **Blood Sheet.app** (the launcher loads a small
  helper library of ours for it, because Blood's window shell has no drop event yet). Starting the
  binary inside the bundle directly has no drops.
- Each file dropped on the Finder or Dock icon while the app is not running opens in a new window.
- No custom menu bar menus (Blood's mac shell builds a fixed menu bar); use the tool tabs and the
  keyboard shortcuts.
- Not in this build: images, pivot tables, other chart types (they are kept, shown as a frame),
  dynamic array functions (`FILTER`, `SORT`, `UNIQUE`, `SEQUENCE`), printing, macros.
- Images, pivots and other parts the app does not show are kept in the file but not drawn.

## Feedback

Found a bug? Open an issue and attach a small **public** sample file that shows it (never a
private or work spreadsheet).
