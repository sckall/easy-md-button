<div align="center">

<img src="assets/logo-1024.png" alt="New Markdown" width="120" />

# easy-md-button · 便捷的 MD 按钮

**拖一下，Markdown 就成了 Word。**

> 项目名 **easy-md-button**；桌面上那个按钮的 App 文件名是 `New Markdown.app`。

一个放在 macOS 桌面上的小按钮：双击新建空白的 `.md`，把写好的 Markdown 拖到它身上，同目录下就多出一份排好版的 `.docx`。

[![macOS](https://img.shields.io/badge/macOS-13%2B-000000?style=flat-square&logo=apple)](https://www.apple.com/macos/)
[![pandoc](https://img.shields.io/badge/pandoc-required-534F87?style=flat-square)](https://pandoc.org/)
[![Python](https://img.shields.io/badge/python-docx%20%2B%20Pillow-3776AB?style=flat-square)](https://python-docx.readthedocs.io/)
[![License](https://img.shields.io/badge/license-MIT-2E7D32?style=flat-square)](LICENSE)
[![Stars](https://img.shields.io/github/stars/sckall/easy-md-button?style=flat-square)](https://github.com/sckall/easy-md-button)
[![Last commit](https://img.shields.io/github/last-commit/sckall/easy-md-button?style=flat-square)](https://github.com/sckall/easy-md-button/commits/main)

</div>

---

## 三十秒看懂

<img src="assets/demo/demo.gif" width="100%" />

<sub>把 `细胞呼吸.md` 拖到桌面上的 `New Markdown` 图标上 → 生成 `细胞呼吸.docx` → 访达中选中结果并弹出通知。</sub>

完整版是同一套**使用场景演示**（约 28 秒，中文配音 + 硬字幕），在 [`assets/demo/promo.mp4`](assets/demo/promo.mp4)。封面：

<img src="assets/demo/promo-cover.png" width="100%" />

三步拆开看：

| ① 拖到图标上 | ② 转换中 | ③ 生成并通知 |
| :---: | :---: | :---: |
| <img src="assets/demo/screenshots/01-drag-to-icon.png" width="100%" alt="拖拽到图标" /> | <img src="assets/demo/screenshots/02-converting.png" width="100%" alt="转换中" /> | <img src="assets/demo/screenshots/03-generated.png" width="100%" alt="生成并通知" /> |

### 三个动作

| 动作 | 结果 |
| --- | --- |
| **双击** 图标 | 在当前访达窗口（或桌面）新建空白 `.md`，并自动进入改名状态 |
| **拖拽** `.md` 到图标 | 同目录生成同名 `.docx`，源文件不动 |
| **拖拽** `.docx` 到图标 | 同目录还原出同名 `.md`（标题、列表、表格、图片一并带出） |
| **重复拖拽** 同一文件 | 自动避让为 `名称 (2).docx`、`名称 (3).docx`，不覆盖旧文件 |

### 现在也能在 Sckall 工作台里用

同一个转换器已经并进本机的 **Sckall 工作台**（MinerU），作为一条拓展支路：
工作台主区最上方多一条「md ⇄ Word」拖放带子，拖进去就转，产物同样写在源文件旁边。

两边**继续各自维护**，共用同一份转换实现：

| | 这个按钮（桌面 App） | Sckall 工作台 |
| --- | --- | --- |
| 适合 | 手上有一两个文件，拖一下就走 | 批量、配合 PDF/PPT/图片一起处理 |
| 入口 | 桌面图标 | 界面顶部的拖放带子 |

> 工作台侧的完整说明见 MinerU 仓库的 `docs/wordbridge.md`。
> 两边共用的 `src/md2word.py` 是同一份实现，改版式规则时两边一起改；
> `src/word2md.py` 是 MinerU `scripts/docx/docx2md.py` 的**逐字副本**，
> 可以用 `diff` 一比一对齐。

---

## 输入长什么样，输出就是什么样

左边是拖进去的 Markdown，右边是拖完拿到的 Word——**同一份内容，版式规则写死在代码里**。

| 拖入的 Markdown | 生成的 Word |
| :---: | :---: |
| <img src="assets/preview/markdown-preview.png" width="100%" alt="Markdown 输入预览" /> | <img src="assets/preview/word-preview.png" width="100%" alt="Word 输出预览" /> |

两边的正文、标题层级、列表、代码块、表格一一对应：Markdown 里的 `#` `##` `###` 变成 Word 的一二三级标题，`|…|` 表格变成带边框的原生表格（跨页重复表头），`**加粗**` `*斜体*` 保持原样，代码块转成等宽底纹段落。

> 两张图都由仓库里的真实文件渲染而来：左边是 `examples/示例.md`，右边是用本工具生成的 `examples/示例.docx`（版式参数直接从 docx 中读出，不是画出来的示意图）。

---

## 为什么做它

写 Markdown 很快，但要把它交出去——发给别人、贴进材料、走流程——常常还得变成 Word。多数工具要么先点开导出、要么导出一堆样式不可控的文档。

这个按钮只做一件事：**把文件拖上去，拿到的就是能直接发出去的 Word**。

| | 编辑器导出 | 这个按钮 |
| --- | --- | --- |
| 操作步数 | 打开 → 找到菜单 → 选格式 → 选路径 | 拖上去，松手 |
| 版式 | 随软件默认而变 | A4 / 宋体 / 表格跨页表头 / 图片限宽，规则写死在代码里 |
| 源文件 | 可能被改写 | 始终只读 |
| 可复现 | 依赖软件版本 | 依赖仓库里的 `src/md2word.py`，任何人 clone 下来都得到同一结果 |

---

## 安装与使用

### 依赖

| 依赖 | 用途 | 安装 |
| --- | --- | --- |
| [pandoc](https://pandoc.org/) | Markdown → docx 转换 | `brew install pandoc` |
| [python-docx](https://python-docx.readthedocs.io/) | Word 后处理（表格、段落样式） | `pip3 install python-docx` |
| [Pillow](https://python-pillow.org/) | 图片尺寸测量与格式转换 | `pip3 install pillow` |
| [librsvg](https://librsvg.sourceforge.io/) | SVG → PNG（可选，仅当文档引用 SVG） | `brew install librsvg` |

> GUI 启动的 App 拿不到你 shell 里的 `PATH`，所以 `src/convert.sh` 会依次在 `/opt/homebrew/bin`、`/usr/local/bin`、conda、`/usr/bin` 中探测带 `python-docx` 与 `Pillow` 的解释器，并自行补齐 pandoc 所在目录——这一层探测是必要的，不是多余代码。

### 从源码构建

```bash
git clone https://github.com/sckall/easy-md-button.git
cd easy-md-button
./build.sh          # 产物：dist/New Markdown.app
./install.sh        # 安装/更新到桌面
```

`./install.sh --build` 可一步完成构建与安装。改完 `src/` 里的任何文件后，重跑这两条命令即可更新桌面按钮。

也可以直接下载 [Release v0.2.0](https://github.com/sckall/easy-md-button/releases/tag/v0.2.0) 里的 `New Markdown.app.zip`，解压后把 App 拖到桌面。

### 使用

1. 把 `New Markdown.app` 拖到桌面（或按 ⌘⌥T 固定在程序坞）
2. 写好的 `.md` 直接拖到它的图标上
3. 访达里出现同名 `.docx`，同时收到系统通知

> 首次使用「双击新建并自动改名」时，macOS 会请求自动化与辅助功能权限；**只做拖拽转换不需要辅助功能权限**。

---

## 拖拽转 Word 的完整规则

| 场景 | 行为 |
| --- | --- |
| 输出位置 | 源 `.md` 所在目录，源文件保持不变 |
| 文件命名 | `名称.docx`；已存在则依次 `名称 (2).docx`、`名称 (3).docx` |
| 多文件 | 支持一次拖入多个，依次转换并汇总通知 |
| 非 Markdown | 自动跳过，只在通知里提示一句，不打断操作 |
| 转换失败 | 弹窗列出文件名与原因（例如图片缺失、依赖未装） |
| 图片 | 按源 md 的相对路径解析；SVG 自动转 PNG；缺图会明确报错而不是静默跳过 |
| 网络图片 | 不支持，会提示先存到本地（避免把外链内容写进交付文档） |

---

## Word 版式标准

版式规则集中在 `src/md2word.py` 的 `reference_document()` 里，一处改、全局生效：

| 项目 | 取值 |
| --- | --- |
| 纸张 | A4（21 × 29.7 cm） |
| 页边距 | 上下 2 cm，左右 2.2 cm |
| 正文 | Times New Roman + 宋体（Songti SC），11 pt，1.25 倍行距，段后 6 pt |
| 标题 | 黑体（SimHei）加粗，H1 / H2 / H3 = 16 / 14 / 12 pt，段前段后保留 |
| 图片 | 宽度不超过 6.5 in，按长宽比缩放（长图不超宽） |
| 表格 | 重建为 Table Grid，跨页重复表头，行不拆分；≥ 5 列时首列固定 3.2 cm |
| 其他 | 题面下划线作为填空线保留，不被解析成强调标记 |

实现路径：pandoc 解析为 AST → 套用现场生成的 `reference.docx` 版式 → `python-docx` 后处理（分页控制、表格重建、图宽约束）。

完整规则与取舍说明见 **[docs/Word版式标准.md](docs/Word版式标准.md)**。

---

## 工作原理

```
拖入 .md
   │
   ├─ AppleScript on open  ──→  解析路径、判后缀、算不重名的目标路径
   │
   └─ convert.sh  ──→  探测 python / pandoc ──→ 写临时文件 ──→ mv 到目标
                              │
                              └─ md2word.py
                                   ├─ preserve_fill_blanks()   题面下划线保护
                                   ├─ pandoc → json            GFM + 数学公式
                                   ├─ 图片处理                 SVG/其它格式 → PNG，限宽
                                   ├─ pandoc → docx            套 reference.docx
                                   └─ python-docx 后处理        表格重建、跨页表头、分页
```

App 外壳（applet 可执行文件 + 图标）固化在 `template/`，构建时替换其中的 `main.scpt` 与运行时脚本——因为 `osacompile` 只能产出 droplet，无法生成带专属图标的 applet。

---

## 项目结构

```
便捷的MD按钮/
├── src/
│   ├── main.applescript   # AppleScript 源码：双击新建 md + 拖拽双向互转
│   ├── md2word.py         # Markdown → Word 转换器（含全部版式规则）
│   ├── word2md.py         # Word → Markdown（MinerU scripts/docx/docx2md.py 的逐字副本）
│   └── convert.sh         # 依赖探测、临时文件、方向分派、错误提示
├── assets/
│   ├── logo-1024.png      # App 图标主图（W × M 交叉编织）
│   ├── applet.icns        # macOS 全尺寸图标
│   ├── demo/              # 演示与宣传片素材
│   │   ├── demo.gif / demo.mp4        演示动效
│   │   ├── promo.mp4 / promo-cover.png 宣传短片与封面
│   │   ├── scene-demo.html / scene-promo.html  场景源码
│   │   └── screenshots/    README 用静帧
│   └── preview/           # 输入 Markdown / 输出 Word 对照大图
├── examples/
│   ├── 示例.md            # 转换示例源文件
│   └── 示例.docx          # 示例转换结果（由本工具生成）
├── template/
│   └── New Markdown.app/  # App 外壳模板
├── scripts/
│   ├── render_scenes.py   # 场景 → 帧序列 → mp4/gif
│   ├── build_promo.py     # 旁白时间轴 → 场景 → 配音字幕成片 → 封面
│   └── render_preview.py  # 输入/输出对照大图
├── docs/
│   ├── Word版式标准.md
│   └── 推广素材.md         # 标题/简介/话题/封面与合规自检
├── build.sh               # 由 src/ 与 template/ 重建 App
├── install.sh             # 安装/更新桌面快捷按钮
└── make-icon.sh           # 由 logo-1024.png 重新生成 applet.icns
```

演示与宣传片、对照大图都是**可复现**的：改 `assets/demo/scene-*.html`、`examples/示例.md` 或旁白，再跑 `scripts/` 下的脚本即可重新出图出片，不需要手工剪辑。

---

## 常见问题

**Q：拖到图标上没反应？**
A：确认拖的是 `.md` / `.markdown` / `.docx` / `.doc`；其他格式会被跳过，只在通知里提示。若完全无反应，多半是 App 副本不是本仓库构建的版本——重跑 `./install.sh` 覆盖桌面副本。

**Q：Word 转回来的 Markdown 和原来的有什么不同？**
A：Word 本身不存 Markdown 语义，转换是「从 Word 里把结构读出来再重建」：标题层级、列表、表格、图片会保留，但行内标记按 Word 的样式还原，页眉页脚、批注、修订不带走。表格合并单元格在 Markdown 里会摊成空格——这是 Markdown 表格格式本身的限制。

**Q：提示「缺少 pandoc」或「缺少 python-docx / Pillow」？**
A：按上文依赖表安装即可。`convert.sh` 只在探测到装了这两个包的解释器时才会继续，不会偷偷用不完整的依赖转换。

**Q：文档里的图片报「图片不存在或超出文档范围」？**
A：图片按源 md 所在目录解析，且必须真实存在。把图片放在 md 同目录或子目录里，用相对路径引用（如 `图表/图1.png`）。网络图片需要先下载到本地。

**Q：想改版式（比如正文用 10.5 pt）？**
A：改 `src/md2word.py` 里的 `reference_document()`，重新 `./build.sh && ./install.sh`。所有版式常量都集中在这一个函数里。

**Q：双击没有自动进入改名状态？**
A：这是 macOS 的辅助功能权限拦截。系统设置 → 隐私与安全性 → 辅助功能，允许运行本 App 即可；文件本身仍然会被创建。

**Q：支持 Windows 吗？**
A：暂不支持。这是一个 macOS 桌面按钮，依赖 AppleScript、Finder 与 `.app` 外壳。

---

## 路线图

- [x] 拖拽 Markdown → Word
- [x] 版式规则集中可配置
- [x] 双击新建 md 并自动改名
- [x] App 图标（`make-icon.sh` 可复现）
- [x] 演示动效与宣传短片（脚本可复现）
- [x] 输入/输出对照大图
- [x] 拖拽 Word → Markdown（反向互转）
- [x] 并入 Sckall 工作台，成为界面顶部的拓展拖放带子
- [ ] 一键把整个文件夹批量转换
- [ ] 可配置的输出目录与样式模板
- [ ] 在通知里提供「打开结果」按钮
- [ ] 支持 `.txt` / `.rtf` 等纯文本输入
- [ ] Homebrew Cask：`brew install --cask easy-md-button`

---

## 更新日志

### v0.5.0 · 2026-12-17

- 新增**反向互转**：拖入 `.docx` / `.doc` 还原出 Markdown（标题、列表、表格、图片一并带出），产物写在源文件旁边，同名自动避让
- 转换器并入本机的 Sckall 工作台，成为界面顶部的「md ⇄ Word」拓展拖放带子；两边共用同一份 `md2word.py` 实现
- 标题层级（Heading 1–6、文档标题）改用黑体，正文保持宋体；并修掉标题主题字体覆盖直接字体的那个坑
- 预览对照图改为按 docx 里的真实字体渲染，README 与 `docs/Word版式标准.md` 同步更新

### v0.3.0 · 2026-12-16

- README 扩充：徽章、输入/输出对照大图、为什么做它、依赖与构建、完整规则表、版式标准、工作原理、FAQ、路线图
- 新增 `scripts/render_preview.py`：由真实 md / docx 渲染对照大图
- 演示动效改为 1600×900 重出，README 内图片铺满栏宽
- 新增 `LICENSE`（MIT）与 `docs/推广素材.md`
- 宣传片改为纯使用场景演示（桌面实拍风格，非产品页排版）

### v0.2.0 · 2026-12-16

- 新增 W × M 交叉编织的 App 图标（`make-icon.sh` 可重新生成）
- 新增演示动效与宣传短片（含中文配音、硬字幕、封面），全部由脚本产出

### v0.1.0 · 2026-12-15

- 首个可用版本：双击新建 md、拖拽转 Word、同名自动避让
- 确立固定版式规则（A4 / 宋体 / 表格跨页表头 / 图片限宽）

---

## License

[MIT](LICENSE)
