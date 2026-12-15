# Word 版式标准

本工具的 Word 输出与【项目1】高中生物学命题工作台的通用 Markdown→Word 导出**保持一致**，源实现为该项目的 `scripts/导出Word.py`（本仓库 `src/md2word.py` 即其副本）。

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
| Normal | 11 pt，1.25 倍行距，段后 6 pt |
| Heading 1/2/3 | 16 / 14 / 12 pt，加粗，`keep_with_next` |

## 后处理规则

- **段落**：全段落 `widow_control`；整段加粗时 `keep_with_next`；以「图」「表」开头的短段落（< 180 字）`keep_with_next`，避免图注与图表分离
- **图片**：`Image` 节点中的本地路径按源 md 目录解析；SVG 经 `rsvg-convert` 转 PNG（宽 1800 px）；其余格式用 Pillow 转 PNG；最终宽度 = `min(6.5, 5.8 × 宽/高)` 英寸；含图片的段落居中且 `keep_with_next`
- **表格**：重建为标准 Word 表格外壳（`Table Grid`），列宽均分；≥ 5 列时首列 3.2 cm、其余均分；首行加粗并设置跨页重复表头；所有行 `cantSplit`
- **填空线**：`preserve_fill_blanks()` 先把题面中的 `____` 转义为 `\_\_`，避免被 Markdown 解析成强调标记；代码块、公式块、HTML 标签、链接中的下划线不受影响

## 图片解析约束

- 仅支持与源 md 同目录树内的相对路径图片，越出目录范围或使用网络地址会报错并提示先保存到本地
- 缺少图片文件时报错而非静默跳过

## 未采用的标准

工作台的 `agents/02问题设计与表达agent/工作流程/Word输出格式.md` 规定的是六栏试题专用版式（宋体黑字、正文 10.5 pt、1.15 倍行距、原生表格 9 pt、图片宽度不超过纸张宽度 1/2 即 A4 不超过 10.5 cm）。该文件第 28 行明确写明「Markdown 按以上字段直接编排，不调用 Word 生成脚本……无需给通用文档转换器添加试题专用栏目」，因此通用转换工具不采用该版式。
