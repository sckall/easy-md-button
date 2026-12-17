# Word 版式标准

本工具的 Word 输出使用一套**固定、可复现**的版式规则，全部实现在本仓库的 `src/md2word.py` 中；改版式只需改一处，重建 App 即可生效。

## 实现路径

1. `pandoc --from=gfm+tex_math_dollars --to=json`：把 Markdown 解析成 AST（GFM + `$…$` 数学）
2. `pandoc --from=json --to=docx --reference-doc reference.docx`：套用版式参考文档生成 docx
3. `python-docx` 后处理：段落分页控制、表格重建、图宽约束

## 版式参考文档（reference.docx）

由 `md2word.py` 的 `reference_document()` 现场生成：

| 层级 | 设置 |
| --- | --- |
| 页面 | A4，21 × 29.7 cm |
| 页边距 | 上/下 2 cm，左/右 2.2 cm |
| 全部段落样式 | 西文 Times New Roman，中文 eastAsia 宋体（Songti SC），黑色 |
| 标题样式 | Heading 1–6、Title、Subtitle 的 eastAsia 改为黑体（SimHei），并加粗 |
| Normal | 11 pt，1.25 倍行距，段后 6 pt |
| Heading 1/2/3 | 16 / 14 / 12 pt，加粗，`keep_with_next` |

字体写法上有一个坑：标题样式自带 `eastAsiaTheme="majorEastAsia"`，主题属性的优先级高于直接写的 `eastAsia`，只改直接字体不会生效。`set_style_fonts()` 在写入字体的同时删除 `asciiTheme` / `hAnsiTheme` / `eastAsiaTheme` / `cstheme`，再写死西文与中文字体，标题才真正变成黑体。

macOS 上 Word 会用自带的 SimHei 渲染黑体；Windows 上同样是标准字体名，无需额外安装。

## 后处理规则

- **段落**：全段落 `widow_control`；整段加粗时 `keep_with_next`；以「图」「表」开头的短段落（< 180 字）`keep_with_next`，避免图注与图表分离
- **图片**：`Image` 节点中的本地路径按源 md 目录解析；SVG 经 `rsvg-convert` 转 PNG（宽 1800 px）；其余格式用 Pillow 转 PNG；最终宽度 = `min(6.5, 5.8 × 宽/高)` 英寸；含图片的段落居中且 `keep_with_next`
- **表格**：重建为标准 Word 表格外壳（`Table Grid`），列宽均分；≥ 5 列时首列 3.2 cm、其余均分；首行加粗并设置跨页重复表头；所有行 `cantSplit`
- **填空线**：`preserve_fill_blanks()` 先把题面中的 `____` 转义为 `\_\_`，避免被 Markdown 解析成强调标记；代码块、公式块、HTML 标签、链接中的下划线不受影响

## 图片解析约束

- 仅支持与源 md 同目录树内的相对路径图片，越出目录范围或使用网络地址会报错并提示先保存到本地
- 缺少图片文件时报错而非静默跳过

## 表格与标题的实际效果

对照图见仓库根 README 的「输入长什么样，输出就是什么样」一节：

- `assets/preview/markdown-preview.png` —— 由 `examples/示例.md` 渲染
- `assets/preview/word-preview.png` —— 由 `examples/示例.docx` 读取真实样式还原

两张图由 `python3 scripts/render_preview.py` 生成，可随示例文件更新重出。
