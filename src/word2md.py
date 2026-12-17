#!/usr/bin/env python3
r"""DOCX → Markdown 转换器（纯 Python 解析版，基于 python-docx）。

能抽取：
  - 标题（Heading 1-6 → # - ######）
  - 段落正文（含 inline 加粗/斜体/行内代码等简单 inline 标记）
  - 有序 / 无序列表（基于 paragraph.style.name 包含 List 推断）
  - 表格（→ md 表格；合并单元格 → 用空字符串填充多余格）
  - 图片（→ 保存到 images/，并在**正文原位**插入 ![](images/xxx) 引用；
          inline 和浮动(wp:anchor) 都支持；文末只补列没被正文引用的图）
  - 在文档开头自动插入一个 H1 标题（取自文件名去扩展名）

不能抽取（DOCX 格式限制 / 简化实现）：
  - 复杂 SmartArt / 图表 → 仅占位提示
  - 文本框内嵌图片、页眉页脚里的图 → 不提取
  - 嵌入 OLE / 公式 / MathType → 不渲染
  - 目录 (TOC) 字段 → 不展开
  - 复杂 numbering：仅用 style 名字做粗略推断；自定义编号格式不保证 100% 还原

用法：
  python3 scripts/docx/docx2md.py <docx文件 或 文件夹> [--out-dir <输出目录>]

  单文件：
    python3 scripts/docx/docx2md.py xxx.docx                       # 默认写到 ./md/xxx.md
    python3 scripts/docx/docx2md.py xxx.docx --out-dir /tmp/out    # 自定义输出

  目录批处理：
    python3 scripts/docx/docx2md.py ./docs/                        # 默认写到 ./docs/md/<同名>.md
    python3 scripts/docx/docx2md.py ./docs/ --out-dir /tmp/out     # 自定义输出（所有 md 平铺）

退出码：0 = 至少 1 个文件成功；非零 = 全部失败 / 没找到文件 / 参数错。

设计目的：
  - 替代原 ../mdmade/docx2md.py 的能力边界（标题/列表/表格基本保留）；
    mdmade 项目已不再维护，本脚本内化进 MinerU 仓库。
  - 调用约定兼容原 mdmade 接口（接收目录），同时支持单文件 + --out-dir，
    让 GUI 不再需要 "拷单文件到 tmp + 跑目录" 的 hack。

依赖：
  - python-docx >= 1.0
"""
from __future__ import annotations

import argparse
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path
from typing import Iterable

from docx import Document
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph


# ============================================================
# 标题样式名 → Markdown 级别
# python-docx 的 paragraph.style.name 可能是 "Heading 1" / "heading 1" /
# "标题 1" / "Title" / "Subtitle" 等。这里做宽松匹配。
# ============================================================

_HEADING_RE = re.compile(r"^(?:heading|标题)\s*(\d+)$", re.IGNORECASE)
_TITLE_RE = re.compile(r"^(?:title|标题)$", re.IGNORECASE)
_SUBTITLE_RE = re.compile(r"^(?:subtitle|副标题)$", re.IGNORECASE)


def heading_level(para: Paragraph) -> int | None:
    """返回 markdown 标题级别（1-6）；非标题返回 None。"""
    name = (para.style.name or "").strip()
    m = _HEADING_RE.match(name)
    if m:
        n = int(m.group(1))
        return max(1, min(6, n))
    if _TITLE_RE.match(name):
        return 1
    if _SUBTITLE_RE.match(name):
        return 2
    return None


def is_list_item(para: Paragraph) -> tuple[bool, bool]:
    """判断段落是不是列表项。返回 (is_list, is_ordered)。"""
    name = (para.style.name or "").strip().lower()
    if "list" not in name and "列表" not in name:
        return False, False
    # 简化：含 "number" 或 "有序" 视为有序，其余视为无序
    if "number" in name or "ordered" in name or "有序" in name:
        return True, True
    return True, False


# ============================================================
# 段落正文 + inline 标记
# ============================================================

def render_inline(para: Paragraph) -> str:
    """渲染段落内的 inline 标记（粗体 / 斜体 / 行内代码）。

    简化策略（覆盖 95% 试卷/课件场景，避免 ``**1****~****10**`` 这种 run 切分错乱）：
      - 拿到段落纯文本 ``para.text``（已合并相邻 run 的纯文本）
      - 看段落里所有**非空 run** 的 bold / italic / mono 状态是否一致
        · 全部 bold → 整段加 ``**``
        · 全部 italic → 整段加 ``*``
        · 同时 bold+italic → 整段加 ``***``
        · 单调字体名 → 整段加 ```` ` ````
      - 不一致（段落里有部分加粗部分不加粗）→ 不加 inline 标记，只返回纯文本
        （极端场景下的妥协；要 100% 还原需按字符级区间合并，实现复杂度高）
    """
    text = para.text or ""
    if not text.strip():
        return text

    runs = [r for r in para.runs if (r.text or "").strip()]
    if not runs:
        return text

    all_bold = all(bool(r.bold) for r in runs)
    all_italic = all(bool(r.italic) for r in runs)
    any_mono = any(
        getattr(getattr(r.font, "name", None), "lower", lambda: "")() if r.font else False
        for r in runs
    )
    # mono 字体判定（避开 NoneType 调用 lower 的坑）
    def _is_mono(r) -> bool:
        if not r.font:
            return False
        fname = r.font.name or ""
        return any(k in fname.lower() for k in ("mono", "consolas", "courier", "menlo"))

    any_mono = any(_is_mono(r) for r in runs)

    out = text
    if all_bold and all_italic:
        out = f"***{out}***"
    elif all_bold:
        out = f"**{out}**"
    elif all_italic:
        out = f"*{out}*"

    if any_mono and not (all_bold or all_italic):
        out = f"`{out}`"
    return out


def looks_like_bold_heading(para: Paragraph, text: str, max_len: int = 60) -> bool:
    """启发式：把"短粗体段落"当作 Heading 2。

    很多 docx（尤其是试卷 / 课件）没有真正的 Heading 样式，
    只是用粗体+居中（或单独成段）模拟标题。本启发式把这类段落升级为 H2，
    让 markdown 渲染时有清晰的章节结构、目录生成器能识别。

    条件（全部满足）：
      - 段落非空 + 没有 bullet / ordered list 样式
      - 纯文字（不含图片 / 表格）
      - 长度 <= max_len（默认 60 字符，避免把长选项误判成标题）
      - 至少有一个非空 run 是 bold
      - 全部非空 run 都是 bold（避免段落里夹非粗体内容）
    """
    if not text or not text.strip():
        return False
    if len(text) > max_len:
        return False
    is_li, _ = is_list_item(para)
    if is_li:
        return False
    runs = [r for r in para.runs if (r.text or "").strip()]
    if not runs:
        return False
    if not any(bool(r.bold) for r in runs):
        return False
    if not all(bool(r.bold) for r in runs):
        return False
    # 排除以列表符号 / 编号开头（1. / A. / • 等）
    if text.lstrip()[:2] in {"1.", "2.", "3.", "4.", "5.", "6.", "7.", "8.", "9.", "0."}:
        return False
    if len(text) > 0 and text[0] in "ABCDEFGHIJKLMNOPQRSTUVWXYZ" and (len(text) < 2 or text[1] in ".、:： "):
        return False
    return True


# ============================================================
# 表格渲染
# ============================================================

def render_table(table: Table) -> str:
    """渲染一个 docx 表格 → markdown 表格。

    处理策略：
      - 第一行作为表头；其余行作为数据行
      - 每格用 | 包围；格内换行 → <br>
      - 列数对齐：不足补空字符串；超出截断（避免对齐错位）
    """
    rows: list[list[str]] = []
    max_cols = 0
    for row in table.rows:
        cells = []
        for cell in row.cells:
            # 表格 cell 内的多段 → 用 <br> 拼接
            txt = "<br>".join(
                (p.text or "").strip() for p in cell.paragraphs
            ).strip()
            cells.append(txt)
        max_cols = max(max_cols, len(cells))
        rows.append(cells)
    if not rows:
        return ""

    # 列对齐：补空
    for r in rows:
        if len(r) < max_cols:
            r.extend([""] * (max_cols - len(r)))
        elif len(r) > max_cols:
            r[:] = r[:max_cols]

    header = rows[0]
    sep = ["---"] * max_cols
    lines: list[str] = []
    lines.append("| " + " | ".join(header) + " |")
    lines.append("| " + " | ".join(sep) + " |")
    for r in rows[1:]:
        lines.append("| " + " | ".join(r) + " |")
    return "\n".join(lines)


# ============================================================
# 图片提取
# ============================================================

_IMG_EXT_BY_CT = {
    "image/png": ".png",
    "image/jpeg": ".jpg",
    "image/jpg": ".jpg",
    "image/gif": ".gif",
    "image/bmp": ".bmp",
    "image/webp": ".webp",
    "image/tiff": ".tiff",
    "image/x-emf": ".emf",
    "image/x-wmf": ".wmf",
}


def _safe_image_name(stem: str, idx: int, ext: str) -> str:
    """生成安全的图片文件名（保留 stem 前缀 + 序号 + 后缀）。"""
    safe_stem = re.sub(r"[^\w\u4e00-\u9fff\-]+", "_", stem).strip("_") or "docx"
    return f"{safe_stem}_img{idx:03d}{ext}"


def extract_images(doc: Document, out_images_dir: Path, stem: str) -> tuple[list[str], dict[str, str]]:
    """从 docx 抽取所有图片到 out_images_dir。

    覆盖 inline(<wp:inline>) 和 floating(<wp:anchor>) 两种 —— 只看
    ``a:blip/@r:embed`` 即可，浮动图片同样通过 blip 引用 rId。

    Returns:
        (写入磁盘的文件名列表, {rId: 文件名} 映射)
        映射供 render_body 在正文原位插入 ``![](images/xxx)`` 使用。
    """
    out_images_dir.mkdir(parents=True, exist_ok=True)
    saved: list[str] = []
    name_by_rid: dict[str, str] = {}

    # 1) 收集所有 image 关系（按 partname 去重，同一张图被引用多次只存一份）
    seen_partnames: set[str] = set()
    idx = 0
    for rel_id, rel in doc.part.rels.items():
        # 仅处理图片类关系
        reltype = rel.reltype or ""
        if "image" not in reltype.lower():
            continue
        part = getattr(rel, "target_part", None)
        if part is None:
            continue
        # 用 partname 去重（同一张图被引用多次只存一份）
        partname = getattr(part, "partname", None)
        if partname is None:
            continue
        partname_str = str(partname)
        if partname_str in seen_partnames:
            continue
        seen_partnames.add(partname_str)

        # 推断后缀
        ct = getattr(part, "content_type", "") or ""
        ext = _IMG_EXT_BY_CT.get(ct.lower(), "")
        if not ext:
            # 兜底：按 partname 后缀
            ext = Path(partname_str).suffix or ".png"

        idx += 1
        name = _safe_image_name(stem, idx, ext)
        out_path = out_images_dir / name
        try:
            out_path.write_bytes(part.blob)
        except Exception:
            # 单张图片失败不影响整篇
            continue
        saved.append(name)
        # 同一 part 可能被多个 rId 引用（Word 的 SVG/PNG 双胞胎就是这样：
        # 一个 rId 指 .png 栅格替身，另一个指 .svg 矢量图）
        name_by_rid[rel_id] = name

    return saved, name_by_rid


def _inline_image_rids(para_el) -> list[str]:
    """按文档顺序返回该段落内图片的 rId 列表。

    Word 2016+ 会给同一张图存两份：``a:blip/@r:embed`` 指向栅格图（PNG），
    其 ``a:extLst`` 里的 ``asvg:svgBlip/@r:embed`` 指向矢量图（SVG）。
    两者是同一张图的两种格式，只保留栅格版本 —— 兼容性最好，也避免
    正文里同一张图出现两次。

    仅当某个 blip 没有栅格 r:embed、只有 svgBlip 时，才退回用 SVG。
    """
    out: list[str] = []
    for blip in para_el.iter(qn("a:blip")):
        raster = blip.get(qn("r:embed"))
        if raster:
            out.append(raster)
            continue
        # 没有栅格替身 → 找 svgBlip 兜底
        for child in blip.iter():
            if child.tag.rsplit("}", 1)[-1] == "svgBlip":
                svg_rid = child.get(qn("r:embed"))
                if svg_rid:
                    out.append(svg_rid)
                break
    return out


# ============================================================
# 文档主体渲染：按文档顺序遍历 block（段落 / 表格）
# ============================================================

def render_body(
    doc: Document,
    md_lines: list[str],
    name_by_rid: dict[str, str],
    placed_rids: set[str],
) -> None:
    """渲染 document.body，按出现顺序处理段落和表格。

    图片在**原位**插入：段落文本渲染完后，紧接着输出该段落锚定的
    ``![](images/xxx)``。原实现把所有图片丢到文末清单里，正文里一张都没有，
    读者无法把图和上下文对应起来。

    ``placed_rids`` 记录已经在正文原位引用过的 rId，供文末清单只列「漏网的图」。
    """
    body = doc.element.body

    # 建立 element id → python-docx 对象 的映射，便于取 style / 表格 cell
    para_map = {p._element: p for p in doc.paragraphs}
    table_map = {t._element: t for t in doc.tables}

    for child in body.iterchildren():
        # 段落
        if child.tag == qn("w:p"):
            para = para_map.get(child)
            if para is None:
                # 正文里出现 python-docx 未暴露的段落：至少把里面的图捞出来
                for rid in _inline_image_rids(child):
                    name = name_by_rid.get(rid)
                    if name:
                        md_lines.append("")
                        md_lines.append(f"![](images/{name})")
                        placed_rids.add(rid)
                continue
            lvl = heading_level(para)
            is_li, ordered = is_list_item(para)
            rich_text = render_inline(para).strip()
            plain_text = (para.text or "").strip()

            # 启发式：把"短粗体段落"升级为 H2
            # 必须在渲染前判定，避免双重加粗 (**...** + # **...**)
            promoted_h2 = (
                lvl is None
                and not is_li
                and looks_like_bold_heading(para, plain_text)
            )

            emitted = False
            if lvl is not None:
                # 真 Heading 样式 → 用纯文本（去 inline 标记避免 # **...**）
                if plain_text:
                    md_lines.append("")
                    md_lines.append(f"{'#' * lvl} {plain_text}")
                    emitted = True
            elif promoted_h2:
                # 启发式升级：粗体短段落 → H2
                if plain_text:
                    md_lines.append("")
                    md_lines.append(f"## {plain_text}")
                    emitted = True
            elif is_li:
                if rich_text:
                    bullet = "1." if ordered else "-"
                    # 简化：连续列表项各自独立一行
                    md_lines.append(f"{bullet} {rich_text}")
                    emitted = True
            else:
                # 普通段落：空段跳过（避免大段空行）；多个空段保留一个作为分隔
                if rich_text:
                    md_lines.append("")
                    md_lines.append(rich_text)
                    emitted = True

            # 该段落锚定的图片 → 在段落内容之后原位输出
            # （纯图片段落没有文本，这里是它唯一的出口）
            for rid in _inline_image_rids(child):
                name = name_by_rid.get(rid)
                if not name:
                    continue
                md_lines.append("")
                md_lines.append(f"![](images/{name})")
                placed_rids.add(rid)

        # 表格
        elif child.tag == qn("w:tbl"):
            tbl = table_map.get(child)
            if tbl is None:
                continue
            md_lines.append("")
            md_lines.append(render_table(tbl))
            md_lines.append("")

        # sectPr / 其他：跳过
        else:
            pass


# ============================================================
# 旧版 .doc 自动转换（LibreOffice / textutil）
# ============================================================

#: 旧版二进制 Word 的扩展名
_LEGACY_SUFFIXES = (".doc",)

#: 转换器的探测顺序：先 LibreOffice（保真度最高），退回 macOS 自带 textutil。
_CONVERTERS = (
    ("soffice", [
        "soffice", "--headless", "--convert-to", "docx",
        "--outdir", "{outdir}", "{src}",
    ]),
    ("textutil", [
        "textutil", "-convert", "docx", "-output", "{out}", "{src}",
    ]),
)


def _legacy_to_docx(src: Path, work_dir: Path) -> Path | None:
    """把旧版 .doc 转成临时 .docx；成功返回路径，失败返回 None。

    为什么需要这一步：python-docx 只认 OOXML（.docx），打开 .doc 会直接抛
    ``PackageNotFoundError``。所以拿到 .doc 必须先过一道外部转换器。

    LibreOffice 会往 stderr 喷 Fontconfig 警告，属于正常噪音，这里丢掉以免
    污染调用方的输出；只有转换失败时才把 stderr 传回。
    """
    for name, argv_tpl in _CONVERTERS:
        exe = shutil.which(name)
        if not exe:
            continue
        argv = [exe] + [a.format(src=src, outdir=work_dir, out=work_dir / f"{src.stem}.docx")
                        for a in argv_tpl[1:]]
        try:
            proc = subprocess.run(argv, capture_output=True, text=True, timeout=180)
        except (subprocess.TimeoutExpired, OSError):
            continue
        produced = work_dir / f"{src.stem}.docx"
        if proc.returncode == 0 and produced.is_file() and produced.stat().st_size > 0:
            return produced
        # 转换器存在但这次没成功，试下一个
    return None


def ensure_docx(path: Path) -> Path:
    """返回可被 python-docx 打开的路径。

    ``.docx`` 原样返回；``.doc`` 就地转出同名 .docx（放在源文件旁边），
    这样后续 convert_one 完全不用知道自己拿到的原始扩展名是什么。

    两种情况抛 ValueError：扩展名不支持，或转换器缺失/失败。
    """
    suffix = path.suffix.lower()
    if suffix == ".docx":
        return path
    if suffix in _LEGACY_SUFFIXES:
        # 目标与源同名 .docx；已存在就直接复用，避免重复转换（soffice 也不覆盖）
        target = path.with_suffix(".docx")
        if target.is_file() and target.stat().st_size > 0:
            return target
        with tempfile.TemporaryDirectory(prefix="doc2md-") as tmp:
            produced = _legacy_to_docx(path, Path(tmp))
            if produced is None:
                raise ValueError(
                    f"无法转换旧版 .doc（缺少 LibreOffice 或 textutil）：{path.name}"
                )
            shutil.copy2(produced, target)
        return target
    raise ValueError(f"不支持的文件类型：{path.suffix or '(无扩展名)'}")


# ============================================================
# 单文件转换
# ============================================================

def convert_one(docx_path: Path, out_dir: Path) -> Path:
    """把单个 docx 转成 md，写到 out_dir/<stem>.md。

    同时把内嵌图片抽出到 out_dir/images/。

    Returns:
        产物 md 文件的 :class:`Path`。
    """
    docx_path = docx_path.resolve()
    if not docx_path.is_file():
        raise FileNotFoundError(f"找不到文件: {docx_path}")

    out_dir.mkdir(parents=True, exist_ok=True)
    md_path = out_dir / f"{docx_path.stem}.md"
    images_dir = out_dir / "images"

    doc = Document(str(docx_path))

    # 1) 先抽图片（得到稳定顺序的文件名列表 + rId 映射）
    saved_images, name_by_rid = extract_images(doc, images_dir, docx_path.stem)

    # 2) 渲染主体（图片原位插入）
    md_lines: list[str] = []
    # 文档开头放一个 H1 标题（来自文件名）
    md_lines.append(f"# {docx_path.stem}")
    md_lines.append("")
    md_lines.append(f"<!-- 由 docx2md.py 自动生成 · 源文件: {docx_path.name} -->")
    md_lines.append("")

    placed_rids: set[str] = set()
    render_body(doc, md_lines, name_by_rid, placed_rids)

    # 3) 末尾只列「没能在正文原位引用」的图（如页眉/页脚/文本框里的图），
    #    已经在正文出现过的图不再重复罗列。
    unplaced = [n for r, n in ((r, name_by_rid[r]) for r in name_by_rid) if r not in placed_rids]
    # 去重但保持抽取顺序
    seen: set[str] = set()
    unplaced = [n for n in unplaced if not (n in seen or seen.add(n))]
    if unplaced:
        md_lines.append("")
        md_lines.append("## 其他内嵌图片")
        for name in unplaced:
            md_lines.append(f"![](images/{name})")

    # 4) 落盘
    md_path.write_text("\n".join(md_lines).rstrip() + "\n", encoding="utf-8")
    return md_path


# ============================================================
# 批处理：目录
# ============================================================

def iter_docx(root: Path) -> Iterable[Path]:
    """递归枚举目录下所有 .docx / .doc（大小写不敏感），同时跳过临时文件。"""
    SUFFIXES = (".docx",) + _LEGACY_SUFFIXES
    SKIP_DIRS = {".DS_Store", "md", "images", "__pycache__"}
    for p in root.rglob("*"):
        if p.is_dir():
            # 跳过常见干扰目录
            if p.name in SKIP_DIRS:
                continue
            continue
        if p.suffix.lower() in SUFFIXES and not p.name.startswith("~$"):
            yield p


def convert_dir(in_dir: Path, out_dir: Path) -> tuple[int, int, list[Path]]:
    """批处理：转 in_dir 下所有 .docx 到 out_dir。

    Returns:
        (ok_count, fail_count, [产物 md 路径列表])
    """
    if not in_dir.is_dir():
        raise NotADirectoryError(f"不是目录: {in_dir}")

    out_dir.mkdir(parents=True, exist_ok=True)
    ok, fail = 0, 0
    produced: list[Path] = []
    files = sorted(set(iter_docx(in_dir)))
    if not files:
        return ok, fail, produced

    for f in files:
        try:
            src = ensure_docx(f)
            md = convert_one(src, out_dir)
            produced.append(md)
            ok += 1
            print(f"  [+] {f.name}  →  {md.relative_to(out_dir)}", file=sys.stderr)
        except Exception as e:
            fail += 1
            print(f"  [X] {f.name}  →  {type(e).__name__}: {e}", file=sys.stderr)
    return ok, fail, produced


# ============================================================
# CLI
# ============================================================

def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="DOCX → Markdown 转换器（python-docx 解析版）。",
    )
    parser.add_argument(
        "input",
        type=Path,
        help="DOCX/DOC 文件，或包含 .docx/.doc 的目录（旧版 .doc 会自动转换）",
    )
    parser.add_argument(
        "--out-dir",
        type=Path,
        default=None,
        help="输出目录。默认 = <输入所在目录>/md/",
    )
    args = parser.parse_args(argv)

    inp: Path = args.input.resolve()
    if not inp.exists():
        print(f"[X] 路径不存在: {inp}", file=sys.stderr)
        return 2

    # 输出目录默认 = <输入所在目录>/md/
    if args.out_dir is not None:
        out_dir = args.out_dir.resolve()
    else:
        out_dir = (inp.parent if inp.is_file() else inp) / "md"

    if inp.is_file():
        # .doc 会先自动转成同名 .docx，再走正常流程
        try:
            docx_in = ensure_docx(inp)
        except ValueError as e:
            print(f"[X] {e}: {inp}", file=sys.stderr)
            return 2
        if docx_in != inp:
            print(f"[i] .doc → .docx 自动转换: {docx_in.name}", file=sys.stderr)
        try:
            md = convert_one(docx_in, out_dir)
        except Exception as e:
            print(f"[X] 转换失败: {type(e).__name__}: {e}", file=sys.stderr)
            return 1
        print(f"[+] {inp.name} → {md}", file=sys.stderr)
        return 0
    else:
        ok, fail, _ = convert_dir(inp, out_dir)
        print(f"\n完成: 成功 {ok} / 失败 {fail} / 输出 {out_dir}", file=sys.stderr)
        return 0 if ok > 0 else 1


if __name__ == "__main__":
    raise SystemExit(main())