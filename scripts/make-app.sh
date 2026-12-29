#!/bin/sh
# Builds the app and wraps it in a macOS .app bundle: build/Blood Sheet.app
set -eu
cd "$(dirname "$0")/.."
blood build -o sheet
app="build/Blood Sheet.app"
rm -rf "$app"
mkdir -p "$app/Contents/MacOS"
cp sheet "$app/Contents/MacOS/blood-sheet"
cat > "$app/Contents/Info.plist" <<PLIST
<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0"><dict>
  <key>CFBundleName</key><string>Blood Sheet</string>
  <key>CFBundleDisplayName</key><string>Blood Sheet</string>
  <key>CFBundleIdentifier</key><string>dev.blood-sheet.app</string>
  <key>CFBundleExecutable</key><string>blood-sheet</string>
  <key>CFBundlePackageType</key><string>APPL</string>
  <key>CFBundleShortVersionString</key><string>0.1.0</string>
  <key>LSMinimumSystemVersion</key><string>15.0</string>
  <key>NSHighResolutionCapable</key><true/>
</dict></plist>
PLIST
echo "built $app"
