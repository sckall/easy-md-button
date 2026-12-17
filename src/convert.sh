#!/bin/bash
# New Markdown.app 拖拽转换：Markdown <-> Word
#
#   md → Word ：pandoc 解析 + python-docx 排版（版式规则集中于 md2word.py）
#   Word → md ：docx2md 解析（word2md.py 是 MinerU scripts/docx/docx2md.py 的同步副本）
#
# 用法：convert.sh --input <源文件> --target <目标文件> [--mode md2word|word2md]
# 不给 --mode 时按扩展名推断：.md/.markdown → md2word，.doc/.docx → word2md
set -uo pipefail

SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
export PATH="/opt/homebrew/bin:/usr/local/bin:/usr/bin:/bin:/usr/sbin:/sbin:${PATH:-}"

INPUT=""
TARGET=""
MODE=""
while [ $# -gt 0 ]; do
	case "$1" in
		--input) INPUT="${2:-}"; shift 2 ;;
		--target) TARGET="${2:-}"; shift 2 ;;
		--mode) MODE="${2:-}"; shift 2 ;;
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

if [ -z "$MODE" ]; then
	case "${INPUT##*.}" in
		md|markdown) MODE="md2word" ;;
		doc|docx) MODE="word2md" ;;
		*)
			echo "暂不支持的格式：${INPUT##*.}（目前支持 md / markdown / doc / docx）" >&2
			exit 2
			;;
	esac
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
	echo "缺少依赖 python-docx 或 Pillow，无法转换。" >&2
	exit 3
fi

WORK="$(mktemp -d "${TMPDIR:-/tmp}/new-markdown-word.XXXXXX")"
trap 'rm -rf "$WORK"' EXIT

if [ "$MODE" = "word2md" ]; then
	# docx2md 的产物名固定是 <stem>.md，不接受指定文件名——先转到临时目录，
	# 再把 md 和 images/ 一起搬到目标位置。图片必须跟着搬：正文里写的是
	# ![](images/xxx.png) 相对引用，md 挪了地方而 images/ 留在原地，引用就断了。
	"$PYTHON" "$SCRIPT_DIR/word2md.py" "$INPUT" --out-dir "$WORK" || exit 4
	STEM="$(basename "${INPUT%.*}")"
	[ -f "$WORK/$STEM.md" ] || { echo "转换脚本没有产出 $STEM.md" >&2; exit 4; }
	mkdir -p "$(dirname "$TARGET")"
	mv -f "$WORK/$STEM.md" "$TARGET" || exit 5
	if [ -d "$WORK/images" ]; then
		DEST_IMAGES="$(dirname "$TARGET")/images"
		mkdir -p "$DEST_IMAGES"
		for item in "$WORK/images"/*; do
			[ -f "$item" ] || continue
			name="$(basename "$item")"
			dest="$DEST_IMAGES/$name"
			counter=2
			while [ -e "$dest" ]; do
				base="${name%.*}"
				ext="${name##*.}"
				[ "$base" = "$name" ] && ext=""
				dest="$DEST_IMAGES/$base ($counter)${ext:+.$ext}"
				counter=$((counter + 1))
			done
			mv -f "$item" "$dest"
		done
	fi
else
	"$PYTHON" "$SCRIPT_DIR/md2word.py" --input "$INPUT" --output "$WORK/output.docx" || exit 4
	mv -f "$WORK/output.docx" "$TARGET" || exit 5
fi

echo "$TARGET"
