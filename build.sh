#!/bin/bash
# 从源码重建 New Markdown.app
#
# 思路：App 的「外壳」（applet 可执行文件、图标、Info.plist 骨架）来自 template/，
#       真正需要版本管理的只有 src/ 里的三个源文件：
#         - main.applescript  AppleScript 源码（编译为 Contents/Resources/Scripts/main.scpt）
#         - md2word.py        Markdown -> Word 转换器（含全部版式规则）
#         - convert.sh        依赖探测与临时文件包装
#
# 用法：./build.sh
set -euo pipefail

ROOT="$(cd "$(dirname "$0")" && pwd)"
NAME="New Markdown"
DIST="$ROOT/dist"
APP="$DIST/$NAME.app"
TEMPLATE="$ROOT/template/$NAME.app"

if [ ! -d "$TEMPLATE" ]; then
	echo "缺少模板 $TEMPLATE" >&2
	exit 1
fi

echo "==> 复制 App 外壳模板"
rm -rf "$APP"
mkdir -p "$DIST"
cp -R "$TEMPLATE" "$APP"

echo "==> 编译 AppleScript"
osacompile -o "$APP/Contents/Resources/Scripts/main.scpt" "$ROOT/src/main.applescript"

echo "==> 复制运行时脚本"
SCRIPTS="$APP/Contents/Resources/Scripts"
cp "$ROOT/src/md2word.py" "$SCRIPTS/md2word.py"
cp "$ROOT/src/word2md.py" "$SCRIPTS/word2md.py"
cp "$ROOT/src/convert.sh" "$SCRIPTS/convert.sh"
chmod +x "$SCRIPTS/convert.sh"

echo "==> 配置 Info.plist"
PLIST="$APP/Contents/Info.plist"
/usr/bin/python3 - "$PLIST" <<'PY'
import plistlib
import sys

path = sys.argv[1]
with open(path, 'rb') as handle:
    info = plistlib.load(handle)

info['CFBundleName'] = 'New Markdown'
info['CFBundleDisplayName'] = 'New Markdown'
info['CFBundleIdentifier'] = 'com.sckall.easymdbutton'
info['LSUIElement'] = True
info['NSAppleEventsUsageDescription'] = '本工具需要自动化 Finder 以新建与定位文件。'
info['CFBundleDocumentTypes'] = [{
    'CFBundleTypeName': 'Markdown Document',
    'CFBundleTypeRole': 'Viewer',
    'LSHandlerRank': 'Alternate',
    'LSItemContentTypes': ['net.daringfireball.markdown', 'public.plain-text'],
    'CFBundleTypeExtensions': ['md', 'markdown', 'mdown'],
}, {
    # Word 文档：拖进来或双击都能还原成 Markdown
    'CFBundleTypeName': 'Word Document',
    'CFBundleTypeRole': 'Viewer',
    'LSHandlerRank': 'Alternate',
    'LSItemContentTypes': ['org.openxmlformats.wordprocessingml.document',
                           'com.microsoft.word.document'],
    'CFBundleTypeExtensions': ['docx', 'doc'],
}]

with open(path, 'wb') as handle:
    plistlib.dump(info, handle, fmt=plistlib.FMT_XML)
PY
plutil -lint "$PLIST"

echo "==> 签名（ad-hoc）"
codesign --force --deep --sign - "$APP" >/dev/null
codesign --verify --deep --strict "$APP"

echo "==> 完成：$APP"
