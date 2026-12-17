#!/usr/bin/env python3
"""渲染「输入 Markdown / 输出 Word」对照大图。

- 左：examples/示例.md 的实际排版效果（按 GFM 规则渲染）
- 右：examples/示例.docx 的实际版式（A4、页边距、字号行距、表格边框均从 docx 读出）

用法：python3 scripts/render_preview.py
"""
import html
import re
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / 'assets/preview'
SOURCE_MD = ROOT / 'examples/示例.md'
SOURCE_DOCX = ROOT / 'examples/示例.docx'

PAGE_CSS = """
  * { margin: 0; padding: 0; box-sizing: border-box; }
  body { background: #eceef3; font-family: "PingFang SC", "Helvetica Neue", sans-serif; }
  .page {
    width: 900px; margin: 0 auto; background: #fff; padding: 76px 90px 90px;
    box-shadow: 0 18px 60px rgba(20,30,60,.18);
  }
  h1 { font-size: 30px; font-weight: 700; margin: 0 0 18px; color: #16203c;
       font-family: "SimHei", "Heiti SC", "STHeiti", "PingFang SC", sans-serif; }
  h2 { font-size: 25px; font-weight: 700; margin: 30px 0 14px; color: #16203c;
       font-family: "SimHei", "Heiti SC", "STHeiti", "PingFang SC", sans-serif; }
  h3 { font-size: 21px; font-weight: 700; margin: 24px 0 12px; color: #16203c;
       font-family: "SimHei", "Heiti SC", "STHeiti", "PingFang SC", sans-serif; }
  p { font-size: 19px; line-height: 1.65; margin: 0 0 13px; color: #1d2433;
       font-family: "Times New Roman", "Songti SC", serif; }
  ul, ol { margin: 0 0 14px 26px; }
  li { font-size: 19px; line-height: 1.65; color: #1d2433;
       font-family: "Times New Roman", "Songti SC", serif; }
  table { border-collapse: collapse; width: 100%; margin: 0 0 18px; }
  th, td { border: 1px solid #7b8496; padding: 9px 12px; font-size: 18px; color: #1d2433;
           font-family: "Times New Roman", "Songti SC", serif; }
  th { background: #eef1f6; font-weight: 700; }
  code { font-family: "SF Mono", Menlo, monospace; font-size: 16px; background: #f1f3f8;
         padding: 2px 6px; border-radius: 4px; }
  pre { background: #f1f3f8; padding: 14px 16px; border-radius: 8px; margin: 0 0 16px; }
  pre code { background: none; padding: 0; font-size: 16px; line-height: 1.6; }
  .rule { height: 1px; background: #d9dee8; margin: 26px 0; }
"""

MD_INLINE = [
    (re.compile(r'\*\*(.+?)\*\*'), r'<strong>\1</strong>'),
    (re.compile(r'(?<!\*)\*([^*]+)\*(?!\*)'), r'<em>\1</em>'),
    (re.compile(r'`([^`]+)`'), r'<code>\1</code>'),
]


def inline(text):
    out = html.escape(text)
    for pattern, replacement in MD_INLINE:
        out = pattern.sub(replacement, out)
    return out


def markdown_to_html(text):
    lines = text.splitlines()
    body = []
    index = 0
    while index < len(lines):
        line = lines[index]
        if line.startswith('```'):
            index += 1
            code = []
            while index < len(lines) and not lines[index].startswith('```'):
                code.append(lines[index])
                index += 1
            body.append('<pre><code>%s</code></pre>' % html.escape('\n'.join(code)))
            index += 1
            continue
        if line.strip().startswith('|') and index + 1 < len(lines) and '---' in lines[index + 1]:
            header = [c.strip() for c in line.strip().strip('|').split('|')]
            index += 2
            rows = []
            while index < len(lines) and lines[index].strip().startswith('|'):
                rows.append([c.strip() for c in lines[index].strip().strip('|').split('|')])
                index += 1
            head = ''.join('<th>%s</th>' % inline(c) for c in header)
            body_rows = ''.join('<tr>%s</tr>' % ''.join('<td>%s</td>' % inline(c) for c in row)
                                for row in rows)
            body.append('<table><tr>%s</tr>%s</table>' % (head, body_rows))
            continue
        if line.startswith('#'):
            level = len(line) - len(line.lstrip('#'))
            body.append('<h%d>%s</h%d>' % (level, inline(line[level:].strip()), level))
        elif re.match(r'^\s*[-*]\s+', line):
            items = []
            while index < len(lines) and re.match(r'^\s*[-*]\s+', lines[index]):
                items.append('<li>%s</li>' % inline(re.sub(r'^\s*[-*]\s+', '', lines[index])))
                index += 1
            body.append('<ul>%s</ul>' % ''.join(items))
            continue
        elif re.match(r'^\s*\d+\.\s+', line):
            items = []
            while index < len(lines) and re.match(r'^\s*\d+\.\s+', lines[index]):
                items.append('<li>%s</li>' % inline(re.sub(r'^\s*\d+\.\s+', '', lines[index])))
                index += 1
            body.append('<ol>%s</ol>' % ''.join(items))
            continue
        elif line.strip():
            body.append('<p>%s</p>' % inline(line.strip()))
        index += 1
    return '\n'.join(body)


def style_fonts(document):
    """读取 docx 各段落样式实际写入的字体，供预览真实还原。"""
    from docx.oxml.ns import qn
    fonts = {}
    for style in document.styles:
        if style.type != 1:
            continue
        properties = style.element.find(qn('w:rPr'))
        if properties is None:
            continue
        rfonts = properties.find(qn('w:rFonts'))
        if rfonts is None:
            continue
        fonts[style.name] = {
            'ascii': rfonts.get(qn('w:ascii')),
            'eastAsia': rfonts.get(qn('w:eastAsia')),
            'size': style.font.size.pt if style.font.size else None,
            'bold': bool(style.font.bold),
        }
    return fonts


def font_stack(entry, fallback):
    """把 docx 里的字体名转成 CSS font-family 栈。"""
    if not entry:
        return fallback
    names = [entry.get('ascii'), entry.get('eastAsia')]
    stack = [name for name in names if name]
    if 'SimHei' in stack:
        stack.append('Heiti SC')
        stack.append('STHeiti')
    if 'Songti SC' in stack:
        stack.append('Songti')
    stack.append('serif' if entry.get('eastAsia') else 'sans-serif')
    return ', '.join('"%s"' % name for name in stack)


def docx_to_html(path):
    from docx import Document
    from docx.oxml.ns import qn

    document = Document(str(path))
    fonts = style_fonts(document)
    parts = []
    body = document.element.body
    for child in body.iterchildren():
        if child.tag == qn('w:p'):
            runs = list(child.iter(qn('w:r')))
            text = ''.join(node.text or '' for node in child.iter(qn('w:t')))
            if not text.strip():
                continue
            style = None
            for node in child.iter(qn('w:pStyle')):
                style = node.get(qn('w:val'))
            size = None
            for node in child.iter(qn('w:sz')):
                size = int(node.get(qn('w:val'))) / 2
            bold = False
            for run in runs:
                properties = run.find(qn('w:rPr'))
                if properties is not None and properties.find(qn('w:b')) is not None:
                    bold = True
                    break
            entry = fonts.get(style) or fonts.get('Normal')
            family = font_stack(entry, 'serif')
            if style and style.startswith('Heading'):
                level = int(style.replace('Heading', '') or 1)
                parts.append('<h%d style="font-family:%s">%s</h%d>' % (
                    level, family, html.escape(text), level))
            elif style == 'SourceCode':
                parts.append('<pre><code>%s</code></pre>' % html.escape(text))
            else:
                style_attr = ''
                if size:
                    style_attr += ' style="font-size:%gpx;font-family:%s"' % (size * 1.34, family)
                else:
                    style_attr += ' style="font-family:%s"' % family
                if bold:
                    style_attr += ' font-weight:600;'
                parts.append('<p%s>%s</p>' % (style_attr, html.escape(text)))
        elif child.tag == qn('w:tbl'):
            rows = []
            for row in child.iter(qn('w:tr')):
                cells = []
                for cell in row.iter(qn('w:tc')):
                    text = ''.join(node.text or '' for node in cell.iter(qn('w:t')))
                    cells.append(text.strip())
                rows.append(cells)
            if not rows:
                continue
            head = ''.join('<th>%s</th>' % html.escape(c) for c in rows[0])
            body_rows = ''.join('<tr>%s</tr>' % ''.join('<td>%s</td>' % html.escape(c) for c in row)
                                for row in rows[1:])
            parts.append('<table><tr>%s</tr>%s</table>' % (head, body_rows))
    return '\n'.join(parts)


def render(html_body, output, title):
    from playwright.sync_api import sync_playwright

    page_html = ('<!DOCTYPE html><html lang="zh-CN"><head><meta charset="utf-8">'
                 '<title>%s</title><style>%s</style></head><body>'
                 '<div class="page">%s</div></body></html>' % (title, PAGE_CSS, html_body))
    temporary = OUT / ('_tmp_%s.html' % output.stem)
    temporary.write_text(page_html, encoding='utf-8')
    with sync_playwright() as p:
        browser = p.chromium.launch(channel='chrome')
        page = browser.new_page(viewport={'width': 900, 'height': 1200}, device_scale_factor=2)
        page.goto(temporary.as_uri())
        page.wait_for_timeout(400)
        page.evaluate('document.querySelector(".page").style.margin="0"')
        element = page.query_selector('.page')
        element.screenshot(path=str(output))
        browser.close()
    temporary.unlink(missing_ok=True)
    print('输出：%s' % output)


def main():
    OUT.mkdir(parents=True, exist_ok=True)
    render(markdown_to_html(SOURCE_MD.read_text(encoding='utf-8')),
           OUT / 'markdown-preview.png', 'Markdown 源文件')
    render(docx_to_html(SOURCE_DOCX), OUT / 'word-preview.png', 'Word 输出')


if __name__ == '__main__':
    sys.exit(main())
