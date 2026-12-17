#!/usr/bin/env python3
"""将单份 Markdown 图文导出为 Word；不拼接相邻文档或未引用图片。

版式规则（A4 页面，上下 2 cm、左右 2.2 cm；正文 Times New Roman / 宋体 11 pt、1.25 倍行距、
段后 6 pt；标题 16/14/12 pt 加粗；图片宽度不超过 6.5 in 且按长宽比缩放；
表格重建为 Table Grid，跨页重复表头，行不可拆分。
"""
import argparse
import base64
from copy import deepcopy
import json
import mimetypes
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
from urllib.parse import unquote, urlsplit
import xml.etree.ElementTree as ET


def command(args, **kwargs):
    result = subprocess.run(args, capture_output=True, timeout=120, **kwargs)
    if result.returncode:
        error = result.stderr.decode('utf-8', errors='replace') if isinstance(result.stderr, bytes) else result.stderr
        raise ValueError('Word 导出失败：' + (error or '转换脚本未完成')[-900:])
    return result.stdout


def find_pandoc():
    """GUI 环境 PATH 精简，这里按常见安装位置探测 pandoc。"""
    candidates = ['/opt/homebrew/bin/pandoc', '/usr/local/bin/pandoc',
                  str(Path.home() / '.local/bin/pandoc')]
    for candidate in candidates:
        if Path(candidate).is_file():
            return candidate
    found = shutil.which('pandoc')
    if found:
        return found
    raise ValueError('缺少 pandoc，无法导出 Word。请先安装 pandoc 后重试。')


def local_image(url, base, root):
    parsed = urlsplit(url)
    if parsed.scheme or parsed.netloc:
        raise ValueError('请先将图片保存到文档目录后再导出：' + url[:180])
    path = (base / unquote(parsed.path)).resolve()
    if not path.is_relative_to(root) or not path.is_file():
        raise ValueError('图片不存在或超出文档范围：' + unquote(parsed.path))
    return path


def svg_png(path, folder, root, number):
    converter = shutil.which('rsvg-convert')
    if not converter:
        raise ValueError('导出 SVG 图片需要 rsvg-convert，请安装 librsvg 后重试。')
    text = path.read_text(encoding='utf-8')
    external_urls = any(not url.strip().strip('\'"').startswith('#')
                        for url in re.findall(r'url\(([^)]*)\)', text, re.I))
    if re.search(r'<!DOCTYPE|<!ENTITY|@import', text, re.I) or external_urls:
        raise ValueError('SVG 含外部样式或实体，请先转为本地图片：' + path.name)
    svg = ET.fromstring(text)
    # 把 SVG 内引用的电镜照片等一并嵌入，保持相对路径正确。
    for element in svg.iter():
        for key, value in list(element.attrib.items()):
            if key.split('}')[-1] != 'href' or value.startswith(('#', 'data:image/')):
                continue
            image = local_image(value, path.parent, root)
            if image.suffix.lower() == '.svg':
                raise ValueError('请将 SVG 内嵌的 SVG 转为 PNG：' + image.name)
            mime = mimetypes.guess_type(image.name)[0] or 'image/png'
            element.set(key, 'data:' + mime + ';base64,' + base64.b64encode(image.read_bytes()).decode())
    embedded = folder / f'figure-{number}.svg'
    embedded.write_bytes(ET.tostring(svg))
    png = folder / f'figure-{number}.png'
    command([converter, '--width', '1800', '--output', str(png), str(embedded)])
    return png


def set_style_fonts(style, east_asian):
    """写死西文与中文字体，并清掉主题字体属性。

    标题样式自带的 eastAsiaTheme="majorEastAsia" 优先级高于直接写的 eastAsia，
    只改直接字体不生效，所以主题属性必须一并删除。
    """
    from docx.oxml.ns import qn
    fonts = style.element.get_or_add_rPr().get_or_add_rFonts()
    for attribute in ('asciiTheme', 'hAnsiTheme', 'eastAsiaTheme', 'cstheme'):
        key = qn('w:' + attribute)
        if key in fonts.attrib:
            del fonts.attrib[key]
    fonts.set(qn('w:ascii'), 'Times New Roman')
    fonts.set(qn('w:hAnsi'), 'Times New Roman')
    fonts.set(qn('w:eastAsia'), east_asian)


def reference_document(path):
    from docx import Document
    from docx.shared import Cm, Pt, RGBColor
    doc = Document()
    section = doc.sections[0]
    section.page_width, section.page_height = Cm(21), Cm(29.7)
    section.top_margin = section.bottom_margin = Cm(2)
    section.left_margin = section.right_margin = Cm(2.2)
    for style in doc.styles:
        if style.type != 1:
            continue
        style.font.name = 'Times New Roman'
        style.font.color.rgb = RGBColor(0, 0, 0)
        set_style_fonts(style, 'Songti SC')
    normal = doc.styles['Normal']
    normal.font.size = Pt(11)
    normal.paragraph_format.line_spacing = 1.25
    normal.paragraph_format.space_after = Pt(6)
    for level, size in [(1, 16), (2, 14), (3, 12)]:
        style = doc.styles[f'Heading {level}']
        style.font.size = Pt(size)
        style.font.bold = True
        style.paragraph_format.keep_with_next = True
        set_style_fonts(style, 'SimHei')
    # 更深层级的标题与文档标题同样走黑体，避免同一篇文档出现两种标题字体。
    for level in (4, 5, 6):
        style = doc.styles[f'Heading {level}']
        style.font.bold = True
        style.paragraph_format.keep_with_next = True
        set_style_fonts(style, 'SimHei')
    for name in ('Title', 'Subtitle'):
        set_style_fonts(doc.styles[name], 'SimHei')
    doc.save(path)


def preserve_fill_blanks(content):
    """题面下划线是填空线；不让同段多处填空被配对解析成强调标记。"""
    literals = re.compile(
        r'(?P<ticks>`+).*?(?P=ticks)|\$\$.*?\$\$|(?<!\\)\$[^$\n]+\$'
        r'|!?\[[^\]\n]*\]\((?:\\.|[^)\n])*\)|<[^>\n]*>|https?://\S+')
    blanks = re.compile(r'(?<![A-Za-z0-9_\\])_{2,}(?![A-Za-z0-9_])')
    fence = None
    math_block = False
    result = []
    for line in content.splitlines(keepends=True):
        marker = re.match(r'^ {0,3}(`{3,}|~{3,})', line)
        if fence is not None:
            result.append(line)
            if marker and marker[1][0] == fence[0] and len(marker[1]) >= len(fence):
                fence = None
            continue
        if marker:
            fence = marker[1]
            result.append(line)
            continue
        if line.strip() == '$$':
            math_block = not math_block
            result.append(line)
            continue
        if math_block:
            result.append(line)
            continue
        if line.startswith(('    ', '\t')):
            result.append(line)
            continue
        start = 0
        for literal in literals.finditer(line):
            result.append(blanks.sub(lambda match: r'\_' * len(match[0]), line[start:literal.start()]))
            result.append(literal[0])
            start = literal.end()
        result.append(blanks.sub(lambda match: r'\_' * len(match[0]), line[start:]))
    return ''.join(result)


def export_markdown(content, source, output, asset_root=None):
    source, output = Path(source).resolve(), Path(output)
    root = Path(asset_root or source.parent).resolve()
    try:
        import docx  # noqa: F401
        import PIL  # noqa: F401
    except ImportError as error:
        raise ValueError('缺少 python-docx 或 Pillow，无法导出 Word。') from error
    pandoc = find_pandoc()
    with tempfile.TemporaryDirectory(prefix='bio-word-layout-') as temporary:
        folder = Path(temporary)
        reference = folder / 'reference.docx'
        reference_document(reference)
        tree = json.loads(command([pandoc, '--from=gfm+tex_math_dollars', '--to=json'],
                                  input=preserve_fill_blanks(content), text=True))
        figures = 0
        def images(value):
            nonlocal figures
            if isinstance(value, list):
                for child in value:
                    images(child)
            elif isinstance(value, dict):
                if value.get('t') == 'Image':
                    target = value['c'][2]
                    image = local_image(target[0], source.parent, root)
                    figures += 1
                    if image.suffix.lower() == '.svg':
                        image = svg_png(image, folder, root, figures)
                    elif image.suffix.lower() not in {'.png', '.jpg', '.jpeg', '.gif', '.tif', '.tiff', '.bmp'}:
                        from PIL import Image
                        converted = folder / f'figure-{figures}.png'
                        with Image.open(image) as picture:
                            picture.convert('RGB').save(converted)
                        image = converted
                    target[0] = str(image)
                    # Word 中图宽不超正文，纵向大图也留足题面空间。
                    from PIL import Image
                    with Image.open(image) as picture:
                        width, height = picture.size
                    inches = min(6.5, 5.8 * width / max(1, height))
                    value['c'][0][2] += [['width', f'{inches:.3f}in']]
                else:
                    for child in value.values():
                        images(child)
        images(tree)
        command([pandoc, '--from=json', '--to=docx', '--reference-doc', str(reference),
                 '--output', str(output)], input=json.dumps(tree), text=True)
        # 设置可编辑表格、跨页表头与稳定段距；保留所有题面及原图顺序。
        from docx import Document
        from docx.oxml import OxmlElement
        from docx.oxml.ns import qn
        from docx.shared import Cm
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        doc = Document(output)
        for paragraph in doc.paragraphs:
            paragraph.paragraph_format.widow_control = True
            text_runs = [run for run in paragraph.runs if run.text.strip()]
            if text_runs and all(run.bold for run in text_runs):
                paragraph.paragraph_format.keep_with_next = True
            if paragraph.text.startswith(('图', '表')) and len(paragraph.text) < 180:
                paragraph.paragraph_format.keep_with_next = True
            if paragraph._p.xpath('.//w:drawing'):
                paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
                paragraph.paragraph_format.keep_with_next = True
        for original in list(doc.tables):
            # 重建标准 Word 表格外壳，避免转换器表格在部分阅读器中错位。
            table = doc.add_table(rows=len(original.rows), cols=len(original.columns))
            for old_row, new_row in zip(original.rows, table.rows):
                for old_cell, cell in zip(old_row.cells, new_row.cells):
                    for index, old_paragraph in enumerate(old_cell.paragraphs):
                        paragraph = cell.paragraphs[0] if index == 0 else cell.add_paragraph()
                        paragraph.alignment = old_paragraph.alignment
                        for child in old_paragraph._p:
                            if child.tag != qn('w:pPr'):
                                paragraph._p.append(deepcopy(child))
            original._tbl.addprevious(table._tbl)
            original._tbl.getparent().remove(original._tbl)
            table.style = 'Table Grid'
            table.autofit = False
            count = len(table.columns)
            widths = [16.6 / count] * count
            if count >= 5:
                widths = [3.2] + [13.4 / (count - 1)] * (count - 1)
            for column, width in zip(table.columns, widths):
                column.width = Cm(width)
            header = table.rows[0]._tr.get_or_add_trPr()
            if header.find(qn('w:tblHeader')) is None:
                header.append(OxmlElement('w:tblHeader'))
            for row in table.rows:
                row._tr.get_or_add_trPr().append(OxmlElement('w:cantSplit'))
                for index, cell in enumerate(row.cells):
                    cell.width = Cm(widths[index])
                    for paragraph in cell.paragraphs:
                        paragraph.paragraph_format.keep_with_next = False
            for cell in table.rows[0].cells:
                for run in cell.paragraphs[0].runs:
                    run.bold = True
        doc.save(output)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--input', required=True)
    parser.add_argument('--output', required=True)
    parser.add_argument('--asset-root')
    parser.add_argument('--stdin', action='store_true', help='使用当前编辑内容，不修改原文件')
    args = parser.parse_args()
    try:
        content = sys.stdin.read() if args.stdin else Path(args.input).read_text(encoding='utf-8')
        export_markdown(content, args.input, args.output, args.asset_root)
    except Exception as error:
        print(str(error), file=sys.stderr)
        sys.exit(1)


if __name__ == '__main__':
    main()
