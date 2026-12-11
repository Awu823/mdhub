# mdhub — 统一 Markdown 转换工具（mdkit）

一个统一的 Markdown/文档转换 CLI，内置多种转换后端（md2pptx / typst / Marp / Node 等）。
个别格式依赖可选的外部**系统**工具（pandoc / typst / 浏览器），见「系统依赖」。

## 安装

```bat
cd mdhub
build.bat
```
`build.bat` 会：建 `.venv` → 装 Python 依赖 → 装 Node 依赖 → 跑 `doctor`。

手动：
```bat
python -m venv .venv
.venv\Scripts\pip install -r requirements.txt
cd node && npm install && cd ..
```

## 系统依赖（可选，按需安装）

`build.bat` 只装 Python + Node 依赖；**系统级外部工具需单独安装**。运行 `bin\mdhub.bat doctor`
会逐项探测并提示缺失——缺什么装什么即可。

| 子命令 | 外部工具 | 缺失时 | 安装 |
|---|---|---|---|
| `docx` | pandoc | 转换失败并提示 | `winget install pandoc` |
| `pdf` | pandoc + typst（或 MiKTeX 提供 xelatex） | 失败并提示 | `winget install pandoc` + `winget install Typst.Typst` |
| `html` | node | 自动降级基础渲染 | `winget install OpenJS.NodeJS` |
| `pptx` | python-pptx（内置 md2pptx）/ node + 浏览器 | auto 自动切换后端 | `pip install python-pptx`；Marp 需 Node + 浏览器 |
| `to-md` | markitdown（pip，`build.bat` 已装） | 子命令报缺依赖 | `pip install markitdown[all]` |

> 说明：`pptx` 默认走**内置 md2pptx**（python-pptx，无需浏览器），`--backend marp` 才需要 Node + 浏览器；
> `pdf` 默认走 **typst**（无需 LaTeX），`--engine xelatex` 才需要 MiKTeX + Eisvogel 模板。

## 使用

```bat
bin\mdhub.bat doctor                       环境探测
bin\mdhub.bat to-md  in.docx              任意文件 → Markdown（逆向）
bin\mdhub.bat docx  in.md                 Markdown → 企业模板 docx
bin\mdhub.bat html  in.md -t midnight     Markdown → 独立 HTML（Node）
bin\mdhub.bat pptx  in.md                 Markdown → PPT（md2pptx；--backend marp 切 Marp）
bin\mdhub.bat pdf   in.md                 Markdown → PDF（typst；--engine xelatex 用 Eisvogel）
bin\mdhub.bat multi in.md --to docx,html,pdf
bin\mdhub.bat pipe  in.docx --to md,docx  链式：docx→md→docx
bin\mdhub.bat sanitize templates\template.docx   模板脱敏
```

### 自动化 / 批量 / 告示

各转换子命令（`docx` `html` `pdf` `pptx` `to-md` `multi` `pipe`）都支持以下横切选项：

```bat
:: --json：机器可读结果（stdout 只输出一个 JSON 对象，供脚本/CI 消费）
:: --quiet：只输出错误（抑制成功进度行）
:: 输入传目录 = 批量转换（输出需用 -o 指定输出目录）
bin\mdhub.bat html .\docs\ -o .\out\ --json
bin\mdhub.bat pdf  in.md --json
bin\mdhub.bat to-md .\docs\ -o .\out\ --quiet
```

- `--json` 输出形如 `{"ok":true,"results":[{"file":...,"ok":true,"output":...}]}`。
- 目录输入会按扩展名（`.md`；`to-md` 为任意文件）递归收集并逐个转换。
- `to-md` 额外支持 `http(s)://` URL（markitdown `convert_url`）。
  - 对证书链异常（自签名/过期）的站点，加 `--insecure` 跳过 SSL 校验。
  - 例：`mdhub to-md https://example.com/page.aspx --insecure -o out.md`。

**告示/提示框（callouts）**：`docx`/`pdf`/`html` 均支持 Obsidian 风格
`> [!NOTE] 标题` 与 Pandoc 风格 `::: warning 标题 ... :::`：
- `html`：渲染为着色卡片（`.callout-*`，`assets/html/css/app.css`）。
- `docx`/`pdf`：预处理为带加粗标签的引用块（跨引擎稳健，无需自定义样式）。

**docx Mermaid 图 + 代码高亮**：`docx` 子命令支持
`--mermaid on/off/auto`（渲染 ```mermaid 块为 SVG 并嵌入；`auto` 即有 node 时自动开启）和
`--syntax-highlighting default/none/pygments/tango/...`（代码块语法高亮）。
Mermaid 图嵌入 docx 需系统安装 `rsvg-convert`（pandoc 将 SVG 转为 docx 图片所需），缺失时会保留 mermaid 源码为代码块并提示安装：

```bat
:: 开启 Mermaid 图渲染 + pygments 代码高亮
bin\mdhub.bat docx in.md --mermaid on --syntax-highlighting pygments

:: 关闭 Mermaid（保留源码）
bin\mdhub.bat docx in.md --mermaid off
```

### docx 模板（`-t` / `--template`）

`docx` 子命令通过 `.docx` 企业模板控制输出样式。模板在转换中参与**三个阶段**，作用各不相同：

#### 模板在流水线中的角色

| 阶段 | 模板如何被使用 | 说明 |
|---|---|---|
| **① pandoc 渲染** | `--reference-doc=template.docx` | pandoc 读取模板里的**样式定义**（字体、字号、段落间距、表格样式、列表编号格式等），把 MD 正文渲染成中间文件 `_content.docx`（只有正文，没有封面/页眉/页脚） |
| **② 合并输出** | 复制模板 → 填入封面 → 注入正文 | 输出文件是模板的完整拷贝；封面表格的值单元格（Document Name / Associated Docs / Type / Location / History）被自动填入；正文节点从模板第一个 `Heading1` 之后整体删除，再插入 pandoc 渲染的正文 |
| **③ 样式/编号注入** | 直接改 zip 里的 `word/styles.xml` 和 `word/numbering.xml` | 追加模板缺少的 `BlockText`（引用块）和 `VerbatimChar`（行内代码等宽）两个样式，以及 H1/H2/H3 的多级编号定义（1. / 1.1 / 1.1.1） |

#### 指定模板

```bat
:: 默认：config/mkit.json 的 docx.template 字段（通常是 templates\template.docx）
bin\mdhub.bat docx in.md

:: 指定另一个模板（绝对/相对路径）
bin\mdhub.bat docx in.md -t my-other-template.docx
bin\mdhub.bat docx in.md -t "C:\path\to\template.docx"

:: 裸文件名：自动去 templates/ 下找
bin\mdhub.bat docx in.md -t template.docx      :: → templates/template.docx
bin\mdhub.bat docx in.md -t my-template.docx   :: → templates/my-template.docx

:: 也可在 config/mkit.json 里固化
:: { "docx": { "template": "my-template.docx" } }
```

路径解析顺序（`_resolve_template`）：
1. 给定路径存在 → 直接用
2. `templates/<给定名>` 存在 → 用
3. 裸文件名（无 `/` 或 `\`）兜底 → `templates/template.docx`
4. 都不存在 → 报错，列出所有已尝试路径

#### 模板需要包含什么

模板是**带示例正文**的企业 docx，mdhub 只取它的：
- **封面表格**（表0 Document Information、表1 Document History）— 值单元格坐标可配，结构需固定
- **页眉/页脚/目录** — 原样保留到输出
- **样式定义**（Heading 1/2/3、Table、Bullet 等）— pandoc 按样式名匹配套用
- **编号定义**（`word/numbering.xml`）— 列表的 `●` `o` `▪` 层级

示例正文在合并阶段被整体删除，不会出现在输出里。  
如果模板里**没有**示例正文（已脱敏的 `template-sanitized.docx`），合并阶段找不到 `Heading1` 会报断言失败——请先用 `sanitize` 重新生成，或确认模板含至少一个 `Heading1` 段落。

#### 封面单元格坐标（可配）

| 封面字段 | 默认坐标（表,行,列，均 0 基） | CLI | config 字段 |
|---|---|---|---|
| Document Name | `[0, 0, 1]` | `--cover-name 0,0,1` | `cover_name` |
| Associated Documents | `[0, 3, 1]` | `--cover-assoc 0,3,1` | `cover_assoc` |
| Document Type | `[0, 1, 1]` | `--cover-type 0,1,1` | `cover_type` |
| Document Location | `[0, 2, 1]` | `--cover-loc 0,2,1` | `cover_loc` |
| History（版本/变更） | `[1, 2, 1]` | `--cover-hist 1,2,1` | `cover_hist` |

> 换模板后若封面结构不同，用 `--cover-*` 或 `config/mkit.json` 的 `cover_*` 指定新坐标。  
> 封面值（Document Name / History 等）默认从 MD 封面表自动检测；检测不准时用 `--doc-name` / `--doc-assoc` / `--doc-type` / `--doc-loc` / `--history` 手动覆盖。

### 不使用 .bat，直接运行 Python

Windows 下不想走 `bin\mdhub.bat`，直接用 Python 跑（三种方式任选）——

> ⚠️ **必须从 `mdhub/` 根目录运行**（即包含 `mdkit/` 包目录的父目录）：
> `python -m mdkit` 会从**当前目录**查找 `mdkit` 包，从子目录或上级目录都会报
> `No module named mdkit`。`bin\mdhub.bat` 内部已 `cd` 到根目录，所以它从任何位置调用都没问题。

```bat
:: 先切到 mdhub 根目录（关键！换成你的实际 mdhub 路径，不要写死用户目录）
cd <mdhub_root>

:: ① 用 .venv 里的 Python（推荐，依赖齐全，无需激活）
.venv\Scripts\python.exe -m mdkit doctor
.venv\Scripts\python.exe -m mdkit docx "data\input\my.md" -o data\output\my.docx

:: ② 激活 .venv 后用 python（省去完整路径）
.venv\Scripts\activate
python -m mdkit pdf "data\input\my.md"

:: ③ 系统 Python（前提：已 pip install -r requirements.txt）
python -m mdkit to-md "in.docx" -o data\output\out.md
```

**指定模板**（Python 方式，与 `bin\mdhub.bat` 完全相同的 CLI 参数）：

```bat
:: 默认模板（config/mkit.json 的 docx.template）
python -m mdkit docx "data\input\my.md" -o data\output\my.docx

:: 指定另一个模板（相对路径，自动在 templates/ 下解析）
python -m mdkit docx "data\input\my.md" -t "my-other-template.docx" -o data\output\my.docx

:: 指定绝对路径
python -m mdkit docx "data\input\my.md" -t "C:\path\to\template.docx" -o data\output\my.docx

:: 指定模板 + 覆盖封面值
python -m mdkit docx "data\input\my.md" -t "my-template.docx" --doc-name "文档名" -o data\output\my.docx
```

跨平台（Linux/macOS）：`python -m mdkit <子命令> ...`（无构建脚本，需自行安装 Python/Node 依赖）

> ⚠️ **必须走 `python -m mdkit` 入口**。`mdkit` 包通过 `__main__.py`→`cli.py` 做路由和参数解析，
> 各子命令模块（如 `mdkit/modules/md_to_pdf.py`）只提供 `add_subparser()`/`run()`，
> **没有独立脚本入口**，直接 `python mdkit/modules/md_to_pdf.py ...` 是跑不起来的。
> 参数（含含空格的文件名）记得加引号：`python -m mdkit pdf "My Report.md"`。

## 子命令一览

| 子命令 | 模块 | 后端 | 必需依赖 |
|---|---|---|---|
| `to-md` | mdkit/modules/to_md.py | markitdown | markitdown |
| `docx` | mdkit/modules/md_to_docx.py | python-docx + pandoc | python-docx + pandoc |
| `sanitize` | mdkit/modules/docx_sanitize.py | python-docx | python-docx |
| `clean` | mdkit/modules/md_clean.py | — | 无（纯文本处理） |
| `html` | mdkit/modules/md_to_html.py | node | node（缺则基础渲染） |
| `pptx` | mdkit/modules/md_to_pptx.py | md2pptx（内置）/ Marp | npx + 浏览器 |
| `pdf` | mdkit/modules/md_to_pdf.py | typst / Eisvogel | pandoc + xelatex/typst |
| `multi` | mdkit/modules/md_to_multi.py | 组合 | 上述对应 |
| `pipe` | mdkit/modules/pipeline.py | 组合 | 上述对应 |
| `doctor` | mdkit/modules/doctor.py | — | 无 |

## 目录结构

```
mdhub/
├─ bin/mdhub.bat         一键入口
├─ build.bat             构建脚本
├─ requirements.txt      Python 依赖
├─ mdkit/
│  ├─ cli.py            argparse 路由（只分发，不耦合）
│  ├─ registry.py       子命令注册表
│  ├─ common.py         配置/路径公共工具
│  └─ modules/          各独立子命令模块
├─ node/
│  ├─ package.json      Node 渲染器依赖
│  └─ render.mjs        md → 独立 HTML（复用 assets/html）
├─ templates/           docx 企业模板（需含封面表 + 页眉页脚 + 至少一个 Heading1；可替换）
├─ assets/
│  ├─ md2pptx/          md2pptx 后端（python-pptx，内置）
│  └─ html/            css + vendor + index.html（浏览器预览）
├─ config/mkit.json     全局默认
└─ data/                 数据目录（输入/输出）
   ├─ input/            约定输入目录
   └─ output/           统一输出目录
```

## 独立性保证

- 每个子命令一个模块，`cli.py` 只做路由；某模块挂了不影响其他命令。
- Python（.venv）与 Node（node/node_modules）依赖隔离。
- 可选后端（markitdown/texlive/Marp）lazy import + `doctor` 探测，缺失不影响核心。
- 资产放 `assets/`，各模块只读自己的子目录。

---

## 扩展路线图（对照 GitHub 参考项目）

已落地（2026-12-03 更新）：
- 横切 `--json` / `--quiet` / 批量目录（所有子命令）—— 参考 picoloom / markdownFly
- 告示 callouts（`docx` `pdf` `html`）—— 参考 picoloom / markdownFly / MD2DOC-Evolution
- `to-md` 支持 `http(s)://` URL 输入 —— 参考 e2m / percollate
- `doctor --json` 机器可读探测
- **docx 内渲染 Mermaid 图 + 代码高亮**（`--mermaid on/off/auto`、`--syntax-highlighting`）—— 参考 `eric861129/MD2DOC-Evolution`
- **docx 正文起始行前向扫描**（`skip_cover_preamble`）：当 MD 携带封面块（文档标题 H1 / `# Document Information` / 封面表 / TOC 行）时，正确识别整块并跳过，而非旧版回溯扫描遗漏前置 H1
- **`sanitize` 占位段落补全 `w:lineRule="auto"`**：与上游 md2doc 的 `sanitize_template.py` 对齐，避免 Word 按 1.5 倍行距渲染占位文本
- **docx 目录（TOC）跳转修复**：模板自带的是**缓存字段**目录，其条目链接指向模板示例正文里的书签；合并正文时示例正文被删除，书签随之消失，点击目录无法跳转；且目录外层 `w:sdt` 的 `sdtPr` 带 `docPartGallery="Table of Contents"`，Word 打开时会把这种内容控件重新水化为 TOC 域，域结果里的超链接一律不跟随。现在改为**移除整个 `w:sdt` 内容控件**，`_generate_toc_entries` 按正文的每个 `Heading1/2/3` 段落在**正文里直接插入纯段落**（`w:hyperlink` 指向该标题的书签），段落属性从模板原目录条目深拷贝（保留制表位），书签名截断到 Word 20 字符上限。纯段落超链接不在任何域/内容控件内，Word 中单击即跳。**页码按目标场景固化**（`--toc {auto,google,word,none}`，默认 `auto`）：`parse_md_toc_pages` 解析 MD 自带目录块（Google Docs 导出，条目 `- [**N. Title<TAB>page**](#anchor)` 无序列表、标题与真实页码以 Tab 分隔）得到真实页码作为**静态文本**（Word/Google Docs 均可显示，无需刷新域）；`auto` 有目录块→静态页码、无→PAGEREF 域+`updateFields`（Word F9 刷新）；`google` 强制静态页码（无 PAGEREF 域）；`word` 强制 PAGEREF 域+`updateFields`（Word 自算页码）；`none` 不生成。匹配按"去编号前缀 + 去 `{#anchor}` 残留"的标题文本，正确处理无编号标题（如 Index of Important Objects）与 `{#...}` 属性残留。

**普通 Markdown（无 Google 目录块）生成 TOC**：普通 MD 没有预知页码，`--toc` 场景决定目录形态。

| `--toc` | 普通 MD（无目录块） | Google 导出 MD（带目录块） |
|---|---|---|
| `auto`（默认） | PAGEREF 域 + `updateFields`（Word F9 刷新页码） | 静态页码文本 |
| `google` | 无页码纯超链接目录（Google 原生目录看页码） | 静态页码文本 |
| `word` | PAGEREF 域 + `updateFields`（Word 自算页码） | PAGEREF 域 + `updateFields`（Word 分页与 Google 不同，自算才准） |
| `none` | 不生成目录 | 不生成目录 |

```bat
:: 普通 MD → Word 友好目录（PAGEREF 域，Word 打开/F9 出页码）
python -m mdkit docx plain.md -t templates\template.docx -o out.docx --toc word

:: 普通 MD → Google Docs 友好目录（无页码纯超链接，无 content not found）
python -m mdkit docx plain.md -t templates\template.docx -o out.docx --toc google
```

**估算页码并回写 MD（`--write-pages {off,on}`，默认 `off`）**：普通 MD 本身没有页码。`--write-pages on` 基于页面尺寸/页边距/行高累加**估算每个标题的页码**，并把目录块写回源 MD（更新已有的 Google/pandoc 格式目录块，或在首个正文标题前新建 `**Table of Contents Page**` 块）。条目为**无序列表**、Google 导出风格 `- [**N. Title<TAB>page**](#anchor)`（按层级缩进，标题与页码以 Tab 分隔），可被 `parse_md_toc_pages` 回读。这样下次再跑 `docx`（默认 `auto`）时，页码就是**静态文本**，Word/Google Docs 都能显示。默认 `off` 不修改源 .md。

```markdown
**Table of Contents Page**

- [**1. Document Purpose and Scope	1**](#document-purpose-and-scope)
- [**2. Definitions	2**](#definitions)
  - [3.1 Business Purpose	2](#business-purpose)
  - [3.2 High Level Overview	3](#high-level-overview)
    - [3.3.1 Implementation Details	4](#implementation-details)
- [**3. Solution Design - Description	2**](#solution-design---description)
```

```bat
:: 估算页码并写回 MD（--write-pages on，注意：会修改源 .md）
python -m mdkit docx plain.md -t templates\template.docx -o out.docx --write-pages on

:: 再跑一次（默认 auto 读到目录块 → 静态页码，Google/Word 均可显示）
python -m mdkit docx plain.md -t templates\template.docx -o out.docx

:: 不写回（默认 off，源 .md 不被修改）
python -m mdkit docx plain.md -t templates\template.docx -o out.docx
```

> ⚠️ 页码是**估算**值：无外部布局引擎（Word/LibreOffice），基于固定行高/每行字符数累加，与 Word/Google 实际分页可能有出入（纯文本较准，图片/大表格偏差大）。需要精确页码时用 Word 的 `--toc word`（PAGEREF 域，Word 自算）或先安装 LibreOffice。

### 清理 Markdown 导出杂质（`mdkit clean`）

企业 DS 文档常从 Google Docs / Word 导出为 MD，带三类导出残留。`clean` 子命令一键清除（**原地写**，UTF-8 保留原换行）：

| 残留 | 示例 | 默认处理 |
|---|---|---|
| 反斜杠转义 | `DS\_...` → `DS_...` | 去掉 |
| 标题 `{#anchor}` 属性 | `# Foo {#foo}` → `# Foo` | 去掉 |
| 目录条目页码 | `- [**1. Title<TAB>1**](#anchor)` → `- [**1. Title**](#anchor)`；`[1.](#_heading=h.x) Title 3` → `[1.](#_heading=h.x) Title` | 去掉 |

```bat
:: 清理一个/多个文件或整个目录（默认去转义 + 去 anchor + 去页码）
python -m mdkit clean data\input\Doc_Name.md
python -m mdkit clean data\input\*.md
python -m mdkit clean data\input

:: 只预览会改动多少行，不写文件
python -m mdkit clean data\input --dry-run

:: 保留某项残留
python -m mdkit clean file.md --keep-pages     :: 不去目录页码
python -m mdkit clean file.md --keep-anchor    :: 保留 {#anchor}
python -m mdkit clean file.md --keep-escapes   :: 保留 \ 转义
```

- 页码剥离支持**两种可靠格式**：Google 列表/纯条目（`<TAB>页码`）与 `[N.](#_heading=h.x) Title 页码`（行尾页码）。pandoc 空格分隔格式（`[**N. Title page**](#_heading=h.x)`，页码在 `**` 内、无 tab）**不**自动剥离——标题可能以数字结尾，无法无歧义区分，需手动处理。
- 幂等：已干净的文件再跑一次 `changed=0`，不产生变化。
- 支持 `--json` / `--quiet`（横切选项），与其它子命令一致。

待分步（按优先级）：
1. **pdf 封面/目录/水印/签名/分页**（pandoc 参数 + Eisvogel/typst）—— 参考 `alnah/picoloom`
2. **pptx 主题系统 + 多图引擎（mermaid/graphviz/plantuml/echarts）+ 网格布局 + 视频 + 批量 `--json`** —— 参考 `Kyvin-Guan/markdownFly`
3. **MCP server 子命令**（把 mdhub 暴露为 AI 工具）—— 参考 `chrisryugj/kordoc`
4. **`to-md` 更多输入类型（XLSX/CSV/JSON/XML/音频/OCR）** —— 参考 `e2m` / `anytomd-rs` / `kordoc`

---

## 已验证（2026-12-03 更新）

| 子命令 | 结果 | 说明 |
|---|---|---|
| `docx` | ✅ | 生成企业模板 docx，封面/表格/标题编号正常（15 tables / 19 headings，封面自动检测）；**正文起始前向扫描**（覆盖含封面块的 MD，不遗漏前置 H1）；**目录可点击跳转**（移除 `w:sdt` 内容控件，在正文插入纯段落超链接，深拷贝模板制表位，书签截断 20 字符；**页码按场景固化** `--toc {auto,google,word,none}` 默认 auto：MD 目录块→静态页码 / 否则→PAGEREF 域；**`--write-pages {off,on}` 默认 off，on 估算页码回写 MD**） |
| `html` | ✅ | Node 渲染独立 HTML，Mermaid 预渲染为内联 SVG（0 错误），语法高亮生效，7 主题 |
| `to-md` | ✅ | docx → md 逆向提取（38.7 KB），封面表结构保留 |
| `sanitize` | ✅ | 模板脱敏（19 标题保留，封面/历史置占位符）；占位段落带 `w:lineRule="auto"`，Word 单倍行距渲染 |
| `multi` | ✅ | docx,html,pdf 全链路一次成功（退出码 0，无 traceback） |
| `pipe` | ✅ | md→docx 链成功；docx→md→docx 链 step1 成功 |
| `doctor` | ✅ | **7 项探测全 OK**（pandoc/node/browser/typst/markitdown/docx/lxml） |
| `pdf` | ✅ | **typst 引擎**：`DS_...pdf`（269.9 KB，合法 `%PDF-`，含页面） |
| `pptx` | ✅ | **md2pptx 后端**：`slide-test.pptx`（6 张幻灯片，标题/代码/表格在） |

**已装后端**（2026-11-25）
- `typst` 0.15.1（winget）→ 启用 `pdf`（pandoc `--pdf-engine=typst`）
- `python-pptx` 1.0.2 → 启用 `pptx`（md2pptx 后端）
- **markitdown 0.1.9** 已装入 `mdhub/.venv`（Python 3.14.8）→ `to-md` 开箱即用
- Chrome 已存在 → doctor 已识别（Marp 可用但不稳定，默认 md2pptx）

**环境提示**（`mdhub doctor` 会逐项列出）：
- `pdf`：已有 typst；可选装 MiKTeX 以获得 xelatex + Eisvogel 模板（更精美排版，非必需）
- `pptx`：已有 md2pptx；Marp 需浏览器（本机有 Chrome）
- `to-md`：已有 markitdown 0.1.9，开箱即用
