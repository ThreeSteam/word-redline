#!/bin/bash
set -euo pipefail
ROOT="$(cd "$(dirname "$0")" && pwd)"
APP="$ROOT/build/Word Redline.app"
mkdir -p "$APP/Contents/MacOS" "$APP/Contents/Resources"
SDK="$(xcrun --sdk macosx --show-sdk-path)"
for ARCH in arm64 x86_64; do
  xcrun swiftc -swift-version 5 -O -parse-as-library -sdk "$SDK" -target "$ARCH-apple-macosx13.0" \
    "$ROOT/Sources/Matcher.swift" "$ROOT/Sources/WordWorker.swift" "$ROOT/Sources/App.swift" \
    -o "$ROOT/build/WordRedline-$ARCH"
done
lipo -create "$ROOT/build/WordRedline-arm64" "$ROOT/build/WordRedline-x86_64" -output "$APP/Contents/MacOS/WordRedline"
cp "$ROOT/Resources/Info.plist" "$APP/Contents/Info.plist"
cp "$ROOT/Resources/Compare.applescript" "$APP/Contents/Resources/Compare.applescript"
icons="$ROOT/build/Redline.iconset"
mkdir -p "$icons"
for size in 16 32 128 256 512; do
  for scale in 1 2; do
    pixels=$((size * scale))
    suffix=""
    if [ "$scale" = 2 ]; then suffix="@2x"; fi
    sips -z "$pixels" "$pixels" "$ROOT/../windows/assets/logo.png" --out "$icons/icon_${size}x${size}${suffix}.png"
  done
done
iconutil -c icns "$icons" -o "$APP/Contents/Resources/Redline.icns"
codesign --force --deep --sign - "$APP"
"$APP/Contents/MacOS/WordRedline" --self-test
codesign --verify --deep --strict "$APP"
ditto -c -k --sequesterRsrc --keepParent "$APP" "$ROOT/build/Word-Redline-2.3-macOS-Universal.zip"
