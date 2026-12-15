#!/bin/bash
# 由 logo-1024.png 重新生成 macOS 全尺寸图标 applet.icns
# 用法：./make-icon.sh
set -euo pipefail

ROOT="$(cd "$(dirname "$0")" && pwd)"
SOURCE="$ROOT/assets/logo-1024.png"
ICONSET="$ROOT/assets/NewMarkdown.iconset"
OUTPUT="$ROOT/assets/applet.icns"

if [ ! -f "$SOURCE" ]; then
	echo "缺少主图 $SOURCE" >&2
	exit 1
fi

rm -rf "$ICONSET"
mkdir -p "$ICONSET"
for size in 16 32 128 256 512; do
	sips -z "$size" "$size" "$SOURCE" --out "$ICONSET/icon_${size}x${size}.png" >/dev/null
	sips -z "$((size * 2))" "$((size * 2))" "$SOURCE" --out "$ICONSET/icon_${size}x${size}@2x.png" >/dev/null
done
cp "$SOURCE" "$ICONSET/icon_512x512@2x.png"

iconutil -c icns "$ICONSET" -o "$OUTPUT"
rm -rf "$ICONSET"
echo "==> 完成：$OUTPUT"
