#!/bin/bash
set -euo pipefail
cd "$(dirname "$0")/.."
bundle="Numbers Actions.app"
if test -e "$bundle"; then
    echo "Existing helper preserved. Move it aside before rebuilding." >&2
    exit 1
fi
test -d /Applications/Numbers.app
tmp="$(mktemp -d "${TMPDIR:-/tmp}/numbers-actions.XXXXXXXX")"
trap 'rm -rf "$tmp"' EXIT
app="$tmp/$bundle"
mkdir -p "$app/Contents/"{MacOS,Resources}
cp native/Info.plist "$app/Contents/Info.plist"
/usr/bin/plutil -lint "$app/Contents/Info.plist"
/usr/bin/osacompile -o "$app/Contents/Resources/Actions.scpt" native/Actions.applescript
/usr/bin/xcrun swiftc -module-cache-path "$tmp/mod" native/main.swift -o "$app/Contents/MacOS/NumbersActions"
/usr/bin/codesign --force --sign - "$app"
/usr/bin/codesign --verify --strict "$app"
mv "$app" "$bundle"
