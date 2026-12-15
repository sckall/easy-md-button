#!/bin/bash
# 安装（更新）桌面快捷按钮：把构建好的 New Markdown.app 复制到桌面
# 用法：./install.sh   或   ./install.sh --build（先构建再安装）
set -euo pipefail

ROOT="$(cd "$(dirname "$0")" && pwd)"
NAME="New Markdown"
APP="$ROOT/dist/$NAME.app"

if [ "${1:-}" = "--build" ] || [ ! -d "$APP" ]; then
	"$ROOT/build.sh"
fi

TARGET="$HOME/Desktop/$NAME.app"
if [ -d "$TARGET" ]; then
	echo "==> 移除旧版本 $TARGET"
	rm -rf "$TARGET"
fi
cp -R "$APP" "$TARGET"
codesign --verify --deep --strict "$TARGET"
touch "$TARGET"
echo "==> 已安装到 $TARGET"
