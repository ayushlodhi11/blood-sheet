#!/bin/sh
# Runs every check in the background: no window is shown, focus is never taken, and no file
# dialog appears.
#   blood test, blood lint, the fidelity harness and the style check (headless engine), and a
#   few screenshots rendered offscreen (BLOOD_SHEET_SHOT uses a headless surface, no window).
# Usage: scripts/test-all.sh [fixtures-folder]   (default testdata/public)
# Output goes to build/test-all/; the script prints one line a step and exits non-zero on failure.
set -eu
cd "$(dirname "$0")/.."
dir="${1:-testdata/public}"
out=build/test-all
rm -rf "$out"; mkdir -p "$out"
fail=0
step() { name=$1; shift; if "$@" > "$out/$name.txt" 2>&1; then echo "ok    $name"; else echo "FAIL  $name (see $out/$name.txt)"; fail=1; fi; }

step test blood test
step lint sh -c 'blood lint | tee /dev/stderr | grep -q "ok: 0 lint findings"'
step build blood build -o sheet
step harness sh -c "BLOOD_SHEET_ENGINE='$PWD/sheet --headless' python3 -I scripts/real_xlsx_check.py '$dir' --phase all"
step style python3 scripts/style_check.py "$dir" --engine "$PWD/sheet" --edits
# Offscreen screenshots, with a scratch app folder so versions and settings stay out of ~/Library.
export BLOOD_SHEET_APPDIR="$PWD/$out/app"
step shot-grid env BLOOD_SHEET_SHOT="$PWD/$out/grid.png" ./sheet
for f in "$dir"/*.xlsx; do
  step shot-file env BLOOD_SHEET_SHOT="$PWD/$out/file.png" ./sheet "$PWD/$f"
  break
done
step shot-quit env BLOOD_SHEET_UI=file:quit BLOOD_SHEET_SHOT="$PWD/$out/quit.png" ./sheet
exit $fail
