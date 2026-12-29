#!/bin/sh
# Builds the app and wraps it in a macOS .app bundle: build/Blood Sheet.app,
# plus a zip to share: dist/Blood-Sheet-macOS.zip.
#
# The bundle is an AppleScript applet (scripts/launcher.applescript) that holds
# the Blood binary in Contents/MacOS/blood-sheet. The applet receives the
# "open documents" event when an .xlsx is double-clicked and starts the binary
# with the file's path.
set -eu
cd "$(dirname "$0")/.."
blood build -o sheet
app="build/Blood Sheet.app"
rm -rf "$app" build/icon.iconset
mkdir -p build dist
osacompile -o "$app" scripts/launcher.applescript
cp sheet "$app/Contents/MacOS/blood-sheet"

# Icon: our own design, drawn by scripts/make_icon.py.
python3 -I scripts/make_icon.py build/icon-1024.png
mkdir -p build/icon.iconset
for s in 16 32 128 256 512; do
  sips -z $s $s build/icon-1024.png --out "build/icon.iconset/icon_${s}x${s}.png" >/dev/null
  d=$((s * 2))
  sips -z $d $d build/icon-1024.png --out "build/icon.iconset/icon_${s}x${s}@2x.png" >/dev/null
done
# osacompile makes a "droplet" (it has an open handler); its icon is droplet.icns.
rm -f "$app/Contents/Resources/Assets.car"
iconutil -c icns build/icon.iconset -o "$app/Contents/Resources/droplet.icns"

# Info.plist: name, identifier, version, and the .xlsx document type.
pb=/usr/libexec/PlistBuddy
plist="$app/Contents/Info.plist"
$pb -c "Set :CFBundleName 'Blood Sheet'" "$plist"
$pb -c "Add :CFBundleDisplayName string 'Blood Sheet'" "$plist"
$pb -c "Delete :CFBundleIdentifier" "$plist" 2>/dev/null || true
$pb -c "Add :CFBundleIdentifier string dev.blood-sheet.app" "$plist"
$pb -c "Delete :CFBundleShortVersionString" "$plist" 2>/dev/null || true
$pb -c "Add :CFBundleShortVersionString string 0.10.0" "$plist"
$pb -c "Add :LSMinimumSystemVersion string 15.0" "$plist" 2>/dev/null || $pb -c "Set :LSMinimumSystemVersion 15.0" "$plist"
$pb -c "Add :NSHighResolutionCapable bool true" "$plist"
$pb -c "Delete :CFBundleIconName" "$plist" 2>/dev/null || true
# The applet only starts our binary: drop the generic privacy prompts osacompile adds.
for k in $($pb -c "Print" "$plist" | sed -n 's/^ *\(NS[A-Za-z]*UsageDescription\) = .*/\1/p'); do
  $pb -c "Delete :$k" "$plist"
done
$pb -c "Delete :CFBundleDocumentTypes" "$plist" 2>/dev/null || true
$pb -c "Add :CFBundleDocumentTypes array" "$plist"
$pb -c "Add :CFBundleDocumentTypes:0 dict" "$plist"
$pb -c "Add :CFBundleDocumentTypes:0:CFBundleTypeName string 'Excel workbook'" "$plist"
$pb -c "Add :CFBundleDocumentTypes:0:CFBundleTypeRole string Editor" "$plist"
$pb -c "Add :CFBundleDocumentTypes:0:LSHandlerRank string Alternate" "$plist"
$pb -c "Add :CFBundleDocumentTypes:0:LSItemContentTypes array" "$plist"
$pb -c "Add :CFBundleDocumentTypes:0:LSItemContentTypes:0 string org.openxmlformats.spreadsheetml.sheet" "$plist"
$pb -c "Add :CFBundleDocumentTypes:0:CFBundleTypeExtensions array" "$plist"
$pb -c "Add :CFBundleDocumentTypes:0:CFBundleTypeExtensions:0 string xlsx" "$plist"

# Re-seal the bundle after the changes (ad-hoc signature, local use).
codesign --force --deep -s - "$app" >/dev/null 2>&1 || echo "note: codesign failed; the app still runs locally"

rm -f dist/Blood-Sheet-macOS.zip
ditto -c -k --keepParent "$app" dist/Blood-Sheet-macOS.zip
echo "built $app ($(du -sh "$app" | cut -f1) on disk), dist/Blood-Sheet-macOS.zip ($(du -h dist/Blood-Sheet-macOS.zip | cut -f1))"
