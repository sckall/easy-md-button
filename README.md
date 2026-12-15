# 便捷的 MD 按钮（New Markdown）

macOS 桌面小工具：**双击**新建一个空白 Markdown 文件并自动进入改名状态；**把 `.md` 拖到图标上**即可按统一版式导出为 Word 文档。

```
拖拽前：  某某笔记.md
拖拽后：  某某笔记.docx   （生成在源文件同目录）
```

- 输出目录：源 `.md` 所在目录，源文件不被修改
- 同名时自动递增：`某某笔记.docx` → `某某笔记 (2).docx` → `某某笔记 (3).docx`
- 支持一次拖入多个文件；非 Markdown 文件自动跳过
- 转换完成后在访达中选中结果并弹系统通知；失败时弹窗显示原因

## 环境依赖

| 依赖 | 用途 | 安装 |
| --- | --- | --- |
| pandoc | Markdown → docx 转换 | `brew install pandoc` |
| python-docx | Word 后处理（表格、段落样式） | `pip3 install python-docx` |
| Pillow | 图片尺寸测量与格式转换 | `pip3 install pillow` |
| rsvg-convert | SVG 转 PNG（可选，仅当文档引用 SVG） | `brew install librsvg` |

`convert.sh` 会依次在 `/opt/homebrew/bin`、`/usr/local/bin`、conda、`/usr/bin` 中探测带 `python-docx` 与 `Pillow` 的解释器，并在 `PATH` 中补齐 pandoc 所在目录——GUI 环境下的 PATH 很短，这一层探测是必要的。

## 使用

1. 构建：`./build.sh` → 产物在 `dist/New Markdown.app`
2. 安装到桌面：`./install.sh`（或 `./install.sh --build` 先构建再安装）
3. 把 `New Markdown.app` 拖到访达（或按 ⌘⌥T 锁定在程序坞）

首次运行「双击新建 md」并自动改名时，macOS 会要求给自动化/辅助功能权限；只拖拽转 Word 则不需要辅助功能权限。

## Word 版式标准

转换器 `src/md2word.py` 源自【项目1】高中生物学命题工作台的 `scripts/导出Word.py`，与工作台「一键导出 Word 到桌面」使用**同一套版式**：

| 项目 | 取值 |
| --- | --- |
| 纸张 | A4（21 × 29.7 cm） |
| 页边距 | 上下 2 cm，左右 2.2 cm |
| 正文 | Times New Roman + 宋体，11 pt，1.25 倍行距，段后 6 pt |
| 标题 | H1/H2/H3 = 16 / 14 / 12 pt 加粗，段前段后保留 |
| 图片 | 宽度不超过 6.5 in，且按长宽比缩放（长图不超宽） |
| 表格 | 重建为 Table Grid，跨页重复表头，行不拆分，≥5 列时首列固定 3.2 cm |
| 其他 | 题面下划线作为填空线保留，不被解析成强调标记；相对路径图片按源文件目录解析，SVG 自动转 PNG |

详细说明见 [docs/Word版式标准.md](docs/Word版式标准.md)。

> 说明：工作台里另有一份 `agents/.../Word输出格式.md`（宋体 10.5 pt、1.15 倍行距、图宽 ≤ 10.5 cm），那是**六栏试题专用**版式，该文件本身写明「无需给通用文档转换器添加试题专用栏目」，因此本工具未采用。

## 目录结构

```
便捷的MD按钮/
├── src/
│   ├── main.applescript   # AppleScript 源码：双击新建 md + 拖拽转 Word
│   ├── md2word.py         # Markdown → Word 转换器（版式标准同生物命题工作台）
│   └── convert.sh         # 依赖探测、临时文件、错误提示
├── assets/
│   ├── logo-1024.png      # App 图标主图（W × M 交叉编织）
│   └── applet.icns        # macOS 全尺寸图标（由 make-icon.sh 生成）
├── examples/
│   ├── 示例.md            # 转换示例源文件
│   └── 示例.docx          # 示例转换结果（A4 / 宋体 / Table Grid 表格）
├── template/
│   └── New Markdown.app/  # App 外壳模板（applet 可执行文件 + 图标）
├── build.sh               # 由 src/ 与 template/ 重建 App
├── install.sh             # 安装/更新桌面快捷按钮
├── make-icon.sh           # 由 logo-1024.png 重新生成 applet.icns
├── docs/
│   └── Word版式标准.md
└── dist/                  # 构建产物（不入库）
```

`template/` 存的是 App 的「外壳」：`osacompile` 只能产出 droplet，无法生成带专属图标的 applet，因此把外壳固化为模板，构建时替换其中的 `main.scpt` 与运行时脚本。

## 图标

W 与 M 交叉编织的单色标识：W 的四个折点与 M 的两条斜笔在中心互相穿插、上下压叠，小尺寸下两个字母都还能辨认；白色实心笔画压在深靛蓝→紫罗兰竖向渐变的圆角方块上。

- 主图：`assets/logo-1024.png`
- 改主图后执行 `./make-icon.sh` 重新生成 `assets/applet.icns`，再运行 `./build.sh && ./install.sh` 更新桌面按钮

## 示例

`examples/示例.md` 是转换演示用源文件，`examples/示例.docx` 是它的转换结果（由本工具自身生成，可直接用 Word 打开对照版式）。

## 致谢

版式标准与转换器来自【项目1】高中生物学命题工作台。
