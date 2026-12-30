#!/bin/sh
# Builds the app and wraps it in a macOS .app bundle: build/Blood Sheet.app,
# plus the release download: dist/BloodSheet-<version>-macos-arm64.zip, its SHA-256 file,
# and dist/RELEASE_NOTES.md (from docs/RELEASE_NOTES.md, with the size filled in).
#
# The bundle is an AppleScript applet (scripts/launcher.applescript) that holds
# the Blood binary in Contents/MacOS/blood-sheet. The applet receives the
# "open documents" event when an .xlsx is double-clicked and starts the binary
# with the file's path.
set -eu
cd "$(dirname "$0")/.."
VERSION="1.0.0-beta.1"
blood build -o sheet
app="build/Blood Sheet.app"
rm -rf "$app" build/icon.iconset
mkdir -p build dist
osacompile -o "$app" scripts/launcher.applescript
cp sheet "$app/Contents/MacOS/blood-sheet"
# The drop helper (window drops and open-document events; see scripts/drop_shim.m).
clang -dynamiclib -arch arm64 -mmacosx-version-min=15.0 -fobjc-arc -O2 -framework Cocoa \
  -o "$app/Contents/MacOS/libbloodsheet-drop.dylib" scripts/drop_shim.m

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
$pb -c "Add :CFBundleShortVersionString string $VERSION" "$plist"
$pb -c "Delete :CFBundleVersion" "$plist" 2>/dev/null || true
$pb -c "Add :CFBundleVersion string $VERSION" "$plist"
$pb -c "Add :LSMinimumSystemVersion string 15.0" "$plist" 2>/dev/null || $pb -c "Set :LSMinimumSystemVersion 15.0" "$plist"
$pb -c "Add :NSHighResolutionCapable bool true" "$plist"
$pb -c "Delete :CFBundleIconName" "$plist" 2>/dev/null || true
# The applet only starts our binary: drop the generic privacy prompts osacompile adds.
for k in $($pb -c "Print" "$plist" | sed -n 's/^ *\(NS[A-Za-z]*UsageDescription\) = .*/\1/p'); do
  $pb -c "Delete :$k" "$plist"
done
$pb -c "Delete :CFBundleDocumentTypes" "$plist" 2>/dev/null || true
$pb -c "Add :CFBundleDocumentTypes array" "$plist"
# Document types: so Finder offers the app for these files, and drops on its icon are taken.
# (.xls is listed only to explain that it is not supported yet.)
i=0
for t in "Excel workbook|Editor|org.openxmlformats.spreadsheetml.sheet|xlsx" \
         "CSV document|Editor|public.comma-separated-values-text|csv" \
         "Tab-separated text|Editor|public.tab-separated-values-text|tsv" \
         "Legacy Excel workbook|Viewer|com.microsoft.excel.xls|xls"; do
  name=${t%%|*}; rest=${t#*|}; role=${rest%%|*}; rest=${rest#*|}; uti=${rest%%|*}; ext=${rest#*|}
  $pb -c "Add :CFBundleDocumentTypes:$i dict" "$plist"
  $pb -c "Add :CFBundleDocumentTypes:$i:CFBundleTypeName string '$name'" "$plist"
  $pb -c "Add :CFBundleDocumentTypes:$i:CFBundleTypeRole string $role" "$plist"
  $pb -c "Add :CFBundleDocumentTypes:$i:LSHandlerRank string Alternate" "$plist"
  $pb -c "Add :CFBundleDocumentTypes:$i:LSItemContentTypes array" "$plist"
  $pb -c "Add :CFBundleDocumentTypes:$i:LSItemContentTypes:0 string $uti" "$plist"
  $pb -c "Add :CFBundleDocumentTypes:$i:CFBundleTypeExtensions array" "$plist"
  $pb -c "Add :CFBundleDocumentTypes:$i:CFBundleTypeExtensions:0 string $ext" "$plist"
  i=$((i + 1))
done

# Ad-hoc signature (runs on Apple Silicon; not notarized): the helper first, then the bundle.
codesign --force -s - "$app/Contents/MacOS/libbloodsheet-drop.dylib"
codesign --force -s - "$app/Contents/MacOS/blood-sheet"
codesign --force --deep -s - "$app"
codesign --verify --deep --strict "$app"

zip="dist/BloodSheet-$VERSION-macos-arm64.zip"
rm -f dist/Blood-Sheet-macOS.zip dist/BloodSheet-*-macos-arm64.zip dist/BloodSheet-*-macos-arm64.zip.sha256
xattr -cr "$app"
ditto -c -k --norsrc --noextattr --keepParent "$app" "$zip"
(cd dist && shasum -a 256 "$(basename "$zip")" > "$(basename "$zip").sha256")
size=$(du -h "$zip" | cut -f1 | tr -d ' ')
bytes=$(stat -f %z "$zip")
app_size=$(du -sh "$app" | cut -f1 | tr -d ' ')
sha=$(cut -d' ' -f1 "$zip.sha256")
sed -e "s/@VERSION@/$VERSION/g" -e "s/@ZIP_SIZE@/$size ($bytes bytes)/g" -e "s/@APP_SIZE@/$app_size/g" \
    -e "s/@SHA256@/$sha/g" -e "s|@ZIP@|$(basename "$zip")|g" docs/RELEASE_NOTES.md > dist/RELEASE_NOTES.md
echo "built $app ($app_size on disk), $zip ($size, $bytes bytes), sha256 $sha"
