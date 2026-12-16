#!/bin/bash
# New Markdown.app 拖拽转换：Markdown -> Word（版式规则集中于 md2word.py）
# 用法：convert.sh --input <源.md> --target <目标.docx>
set -uo pipefail

SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
export PATH="/opt/homebrew/bin:/usr/local/bin:/usr/bin:/bin:/usr/sbin:/sbin:${PATH:-}"

INPUT=""
TARGET=""
while [ $# -gt 0 ]; do
	case "$1" in
		--input) INPUT="${2:-}"; shift 2 ;;
		--target) TARGET="${2:-}"; shift 2 ;;
		*) shift ;;
	esac
done

if [ -z "$INPUT" ] || [ -z "$TARGET" ]; then
	echo "参数缺失：需要 --input 与 --target" >&2
	exit 2
fi

if [ ! -f "$INPUT" ]; then
	echo "源文件不存在：$INPUT" >&2
	exit 2
fi

PYTHON=""
for candidate in /opt/homebrew/bin/python3 /usr/local/bin/python3 "$HOME/miniconda3/bin/python3" /usr/bin/python3; do
	[ -x "$candidate" ] || continue
	if "$candidate" -c 'import docx, PIL' >/dev/null 2>&1; then
		PYTHON="$candidate"
		break
	fi
done
if [ -z "$PYTHON" ]; then
	echo "缺少依赖 python-docx 或 Pillow，无法导出 Word。" >&2
	exit 3
fi

WORK="$(mktemp -d "${TMPDIR:-/tmp}/new-markdown-word.XXXXXX")"
trap 'rm -rf "$WORK"' EXIT

"$PYTHON" "$SCRIPT_DIR/md2word.py" --input "$INPUT" --output "$WORK/output.docx" || exit 4
mv -f "$WORK/output.docx" "$TARGET" || exit 5

echo "$TARGET"
