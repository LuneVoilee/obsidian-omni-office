# Omni Office

[English](README.md) | **简体中文**

**一个插件、一套 Office 引擎、一层统一皮肤。** Omni Office（`omni-office`）让你在 Obsidian 里直接打开并编辑 Word、Excel、PowerPoint、CSV/TSV 与 PDF，在笔记里用 `![[文件#片段|尺寸]]` 只读内嵌预览，并让标签页与内嵌共享同一套 CSS Token 皮肤层。不存在第二套渲染器：标签页编辑与内嵌预览都构建在同一套内置 [Office Suite](https://github.com/VishalRashmika/office-suite) 引擎之上。

## 截图

![Omni Office 单引擎架构示意图](docs/screenshots/architecture.svg)

*架构示意图（非界面截图）：标签页编辑与只读内嵌共享同一套 Office Suite 引擎与 `--omni-*` 皮肤层。基于当前构建截取真实界面截图的清单见 [docs/screenshots/CAPTURE.md](docs/screenshots/CAPTURE.md)。*

## 功能特点

- **全部 Office 格式单一引擎** — `.docx`、`.xlsx`、`.csv`、`.tsv`、`.pptx`、`.pdf` 标签页统一使用 Office Suite 编辑器（所见即所得 Word、带公式的表格网格、幻灯片编辑/放映/备注、PDF 批注与配色方案）。编辑与内嵌共用解析器、公式求值与文档模型，同一文件不会走两套管线。
- **只读内嵌预览** — 在笔记里写 `![[报告.docx#page=2|300]]`，阅读视图与实时预览都会在轻量只读框架里显示该页，无需离开当前笔记。内嵌懒加载（滚动接近时才渲染）、限并发（最多 2 个同时渲染）、可取消（过期结果绝不写回 DOM），笔记关闭时完整释放；内置抢占预算，遇到其他内嵌插件会主动让出而不是互相抢占循环。
- **片段感知的内嵌** — 页码（`#page=2`、`#page=2~5`、`#2~`）、工作表与单元格区域（`#预算总览`、`#预算总览!A1:D10`、`#5:20`）、DOCX 标题（`#引言`），以及 `.pptx`（`#slide=3` 或 `#page=3`）/`.pdf` 的页码片段；尺寸支持 `|300`、`|x200`、`|300x200` 或 CSS 声明（`|width:50%`）。
- **统一皮肤系统** — 标签页与内嵌可分别选择 `office-native`、`obsidian-native`、`compact-flat` 三套皮肤；纸张支持 `light`、`dark`、`sepia`；表格层支持 `spreadsheet` / `horizontal` / `minimal` 网格风格、斑马纹、密度、圆角以及单元格源色 `preserve` / `theme` 覆盖。皮肤完全由 CSS（`--omni-*` Token + `data-omni-*` 属性）驱动，**绝不改写 `.xlsx` 内的 XML 样式数据**。
- **兼容 Style Settings** — 内置 `/* @settings */` 块（id `omni-office`），把强调色、表面色、边框、表格配色、圆角、单元格内边距、表格字号暴露给 Style Settings 插件。设置写入外部 `--omni-ss-*` 变量，在所有纸张模式与皮肤下都优先生效。
- **离线优先的 PDF 中文支持** — 常用中日韩编码所需的 Adobe CMap 表（含 Adobe-GB1/CNS/Japan/Korea 的 CID→Unicode 映射）已内嵌进构建产物，无需联网即可正确渲染；可配置的 CMap URL 仅作少见编码的兜底，拉取失败时会用无 CMap 方式重试并弹出一次性提示，而不是显示空白页。把 URL 留空或填 `off` 可彻底禁用兜底请求、严格离线运行。
- **安全的 PDF 归属切换** — 默认由 Omni Office 接管 `.pdf`；关闭开关、扩展名被其他插件占用或插件卸载时，都会干净地恢复 Obsidian 原生 `pdf` 视图。关闭 PDF 归属或 PDF 内嵌预览时，已由 Omni Office 认领的 PDF 内嵌也会交还 Obsidian 原生内嵌。
- **分级设置菜单** — 在 **Omni Office** 设置页选择分类即可查看对应选项。旧 v0.1 的 `data.json` 会自动迁移。

## 安装说明

### 方式 A：社区插件市场（普通用户推荐）

1. 打开 **设置 → 第三方插件 → 浏览**。
2. 搜索 **Omni Office** 并安装。
3. 在 **设置 → 第三方插件** 中启用 **Omni Office**。

### 方式 B：手动放置发布文件

下载 Release 附件，把以下 **3 个文件**一起放进库的 `.obsidian/plugins/omni-office/`（Windows 路径写法：`.obsidian\plugins\omni-office\`）：

- `main.js`
- `manifest.json`
- `styles.css`

在 **设置 → 第三方插件** 中启用 **Omni Office**。若某种格式已被其他插件接管，请在冲突插件中关闭该格式并重载 Obsidian。

### 方式 C：从源码构建（二次开发）

```bash
npm install
npm run build
npm run deploy        # 把 main.js、manifest.json、styles.css 复制进你的库
```

`npm run build` 同时写出 `.build-metafile.json`，随后运行 `npm run licenses` 可据它重新生成 `THIRD_PARTY_LICENSES.md`。

`npm run deploy` 默认部署到 `scripts/deploy.mjs` 里配置的库路径（`D:/UnityProjects/MoeStudio/Assets/策划库`）。可用参数覆盖目标库或跳过配置修改：

```bash
node scripts/deploy.mjs --vault "D:/path/to/your/Vault"
node scripts/deploy.mjs --no-config
```

部署脚本会复制 3 个运行时文件、备份 `community-plugins.json`，在启用列表中加入 `omni-office`（移除旧 id `any-viewer`、`office-suite`、`office-any-viewer`，但**不删除**旧目录）。之后在 Obsidian 里执行命令 **“Reload app without saving”** 或手动重启即可。

### 从 0.1.x 升级

保留 `data.json` 以便自动迁移。可从 Omni Office 插件目录删除旧分包 `exceljs.js`、`pptx.js` 和 `docx-md.js`。如果单独安装的 Any Viewer 或 Office Suite 也接管了相同格式，请先停用它们。

## 用法说明

### 默认打开方式

双击支持的文件（或使用命令 **Omni Office: 在 Omni Office 中打开当前文件**、文件列表右键 **在 Omni Office 中打开**）会在标签页中打开：

| 扩展名 | 视图类型 | 能力 |
| --- | --- | --- |
| `.docx` | `docx-editor-view` | 所见即所得编辑、格式工具栏、表格、图片 |
| `.xlsx`、`.csv`、`.tsv` | `spreadsheet-editor-view` | 公式网格、合并单元格、单元格样式、CSV/TSV 往返保存 |
| `.pptx` | `pptx-view` | 幻灯片编辑、放映、演讲者备注、缩略图、导出 Markdown |
| `.pdf` | `pdf-editor-view` | pdf.js 渲染、批注、配色方案/标签、页面旋转 |

如果关闭了 PDF 归属开关（或 `.pdf` 被其他插件占用），PDF 仍由 Obsidian 原生阅读器打开。本插件不处理上述列表之外的格式（`.html`、`.txt`、`.pages`、`.key`、`.numbers` 等）。

### 内嵌语法与片段

六种格式都可以在任意笔记中只读内嵌：

```markdown
![[项目需求说明书.docx#page=2|300]]
![[项目需求说明书.docx#page=2~5]]
![[项目需求说明书.docx#引言]]
![[市场预算.xlsx#预算总览!A1:D10|400]]
![[市场预算.xlsx#5:20]]
![[发布计划.pptx#3|x200]]
![[发布计划.pptx#slide=3|x200]]
![[附件.pdf#page=1|width:50%]]
```

规则：

- 片段必须写在 `|别名` **之前**（`|300#page=2` 不会被解析）；范围用 `~`（也接受 `-`），末尾的 `~` 表示“直到最后”。
- 尺寸支持 `300`（宽）、`x200`（高）、`300x200`，或 CSS 声明（`width:50%`、`min-width:300px`、`max-height:400px`）。
- 悬停表格或用键盘聚焦卡片控件即可切换工作表、在编辑页打开当前区域。**⋯** 提供外部打开、外观、显示来源文件名和显示行列标。后两个开关仅对当前预览生效。预览保留工作簿显式设置的填充色和字体色。
- 表格编辑页默认跟随 Obsidian 主题，可在保存状态旁的 **⋮** 中手动选择纸张颜色。窄分栏中点 **⋯** 使用收起的工具。底部 **≡** 可搜索工作表，右键标签可删除工作表，右键行号或列标可增删行列。
- 其他格式的内嵌头部显示文件图标、文件名、片段徽标，以及“在标签页打开”“外部打开”按钮；头部可在设置中隐藏。
- 表格内嵌有行列上限（默认 100 行 × 30 列）；超出时显示提示与“在标签页打开”按钮，而不是把整张表铺开。范围完全越过数据时收敛到最后一个已用行列；条目的工作表名不存在时会给出提示并回落显示活动工作表。
- `.pptx` 片段同时接受 `#slide=N`（PPTX 复制深链接与 Markdown 导出使用的语法）以及 `#page=N` / `#N`。
- 可在 **设置 → Omni Office → 内嵌预览** 按格式关闭内嵌；关闭 DOCX/表格/PPTX 后该格式回退为紧凑文件卡片，PDF 则保留或恢复 Obsidian 原生内嵌。

### 设置页

打开 **设置 → Omni Office**，点击以下任一分类进入子页面。点击返回箭头即可回到分类菜单。

1. **通用与语言** — 界面语言（`auto` / 中文 / English）。
2. **外观与皮肤** — 标签页皮肤、内嵌皮肤、默认纸张，以及表格层（风格、斑马纹、密度、圆角、单元格颜色覆盖）。
3. **内嵌预览** — 各格式内嵌开关（DOCX、表格、PPTX、PDF）、是否显示头部、最大高度、只读行列上限。
4. **格式接管与 PDF** — PDF 标签页归属开关、PDF 自动保存、默认 PDF 配色方案、兜底 CMap URL。
5. **演示文稿** — PPTX 默认视图模式、切换动画、速度与页码徽标显示。
6. **表格快捷键** — 点击按键后录入新组合，点击 × 停用，点击重置箭头恢复默认。macOS 上也可以用 Cmd 代替 Ctrl。

在 XLSX、CSV 或 TSV 标签页内，将鼠标放在网格上，按住 Ctrl 向上滚动放大、向下滚动缩小。每档 10 个百分点，范围为 10%–400%。点击底部百分比恢复 100%。各工作表在本次打开期间分别记忆比例，缩放不会写入文件。

| 网格快捷键 | 操作 |
| --- | --- |
| Ctrl+F | 查找当前表的值或公式，用 Enter / Shift+Enter 切换匹配项，Esc 返回网格 |
| Ctrl+G 或 F5 | 在地址框输入单元格地址，按 Enter 定位 |
| Shift+空格 / Ctrl+空格 | 选择整行 / 整列 |
| Home / Ctrl+Home / Ctrl+End | 移到行首 / A1 / 已用区域右下角，加按 Shift 扩选 |
| PageUp / PageDown | 向上 / 向下翻页，加按 Shift 扩选 |
| Ctrl+PageUp / Ctrl+PageDown | 上一张 / 下一张工作表 |
| Ctrl+S | 保存当前工作簿 |

拖选时外框和行列标随选区同步更新。点击或拖动行号、列字母可选中整行或整列。Ctrl+方向键跳到连续数据的边缘，遇到空白则跳到下一个有内容的单元格，后面没有数据时到达工作表边界。Ctrl+Shift+方向键保留起点，按相同规则扩选。

外观、内嵌、CMap 与 PPTX 演示设置修改后，已打开的编辑器与在屏内嵌会立即刷新（皮肤与纸张 Token、内嵌高度/行列上限、各格式内嵌开关、重新加载 PDF 视图、PPTX 视图模式/转场/速度/页码徽标），无需重启 Obsidian。

### 命令

所有命令统一以 `Omni Office:` 为前缀：

- `Omni Office: 在 Omni Office 中打开当前文件`
- `Omni Office: PPTX：开始全屏放映` / `下一页` / `上一页` / `切换演讲者备注` / `切换幻灯片缩略图` / `导出为 Markdown 笔记` / `复制当前页深链接`
- `Omni Office: PDF：导出批注为 Markdown 笔记` / `自定义配色方案与标签` / `复制当前页 Obsidian 深链接` / `保存修改` / `顺时针旋转当前页 90°`

### 上游同步

Office Suite 是唯一的引擎子树。宿主从 `vendor/office-suite/src` 引入源码，合并引擎与宿主样式，构建时排除上游独立插件包。同步前请阅读[本地适配清单](docs/upstream.md)。在新克隆的仓库中，首次同步前执行一次 `git remote add upstream-office-suite https://github.com/VishalRashmika/office-suite.git` 添加上游远程，使用 `main` 分支。

```bash
npm run upstream:status                         # 查看上游新提交
node scripts/upstream.mjs pull                  # 合并上游全部新提交
node scripts/upstream.mjs pick <commit-sha>   # 只挑选单个修复提交
npm run verify && npm run build
```

把 `vendor/` 当作只读目录：宿主功能写在 `src/`，需要调整上游行为时通过宿主包装（`HostBridge`、视图子类）实现，而不是直接改 vendor 文件。

## 限制、隐私与许可证

- **仅桌面端**（`isDesktopOnly: true`，最低 App 版本 `1.13.0`）：编辑器依赖桌面端 ProseMirror/DOM 与 Node 能力。
- **XLSX 公式**。双击单元格或按 F2 可直接编辑原公式，即使结果显示为 `#NAME?`。单元格与顶部公式栏实时同步，函数提示跟随正在输入的位置。输入 `=` 或点击 **fx** 搜索函数、工作簿名称和工作表名称。在 `=`、运算符或左括号后，可在本表或跨表点选单元格、拖选区域。再次点选可替换引用，Shift 点选可扩选，Ctrl/Cmd 点选可追加参数。选取后按 Enter 可自动补齐末尾右括号。F4 切换绝对引用，Enter 提交，Esc 返回原单元格。细小角标表示该单元格使用可能过期的 Excel 缓存，选中后可查看提示。编辑公式会替换原缓存。
- **编辑保护**。常规共享公式可编辑，锁定的数组区域允许选中和复制。增删行列和工作表前会检查引用和对象，无法安全迁移时会说明原因。工作表重命名仍禁用。CSV/TSV 保持单 Sheet，含分栏符的 DOCX 以只读方式打开。
- **浏览器测试**。构建后执行 `npm run test:browser`，必要时通过 `CHROME_PATH` 指定本地 Chromium 路径。测试在模拟 Obsidian 宿主中运行真实表格界面。
- **表格保存失败**。如果提示文件被占用（`EBUSY`），请在 WPS 或 Excel 中关闭该工作簿，或等待同步结束，再点击表格工具栏的**未保存 · 点击重试**。权限不足、存储空间不足和文件版本冲突等情况会分别提示处理方法。
- **表格冲突处理**。保存 XLSX、CSV 或 TSV 时，如果检测到其他地方的修改，点击「重新载入并恢复修改」。插件会将当前编辑暂存在内存中，载入磁盘版本后自动合并互不冲突的修改，并恢复自动保存，全程不另存副本。同一位置的修改有冲突时，可选择保留哪一版。选择「稍后处理」后，点击工具栏的重试按钮可再次打开弹窗。如果表格结构不兼容或载入失败，当前标签页会保留你的编辑。
- **Office 文件保存**。DOCX、XLSX、PPTX、CSV 和 TSV 标签页写入前会比对磁盘版本。如果其他标签页或应用已保存修改，插件会保留磁盘版本。关闭或切换文件时会重试保存，仍未写入的编辑会另存为同目录下的 `文件名.recovery-时间戳.扩展名`，请手动比对两个版本。如果恢复副本也写入失败，请保持应用开启，恢复写入权限或释放磁盘空间后重试。
- **表格操作**。编辑 XLSX 公式时，按 Enter 或 Tab 接受高亮候选项。鼠标变为十字时，可拖选引用范围。拖动行号或列标的分隔线时，两条虚线标出实时预览的行高或列宽。松开鼠标应用，按 Esc 取消。
- **大型表格**。网格按可见行列渲染，文字被截断时可调高行高。复制、粘贴和格式调整每次最多处理 25 万个单元格。撤销和重做各保留最多 50 条记录，并设有内存上限。过大的结构操作可能清空撤销历史。CSV 和 TSV 只保存文本数据，调整小数位数仅影响显示。
- **内嵌刷新**。文件修改后自动刷新对应预览。只有在插件实际接管 PDF 扩展名时，才会接管 PDF 内嵌。
- **PDF 冲突处理**。编辑器在写入前检查磁盘文件。检测到外部修改后会暂停保存，你可以覆盖磁盘版本、保留磁盘版本并放弃本地修改，或将本地修改另存为副本。若冲突尚未解决，关闭标签页或切换文件时，插件会在原目录保存 `文件名 (local copy).pdf`，同名时自动编号。若副本保存失败，插件会弹出提示。请保持应用打开，恢复写入权限或清理磁盘空间后重试。
- **网络访问**：文档在本地读取，绝不上传。唯一的网络访问是可选的兜底 CMap 拉取——仅当内嵌表未覆盖某个 PDF 中日韩编码且用户配置的 `pdfCmapUrl`（默认 `https://unpkg.com/pdfjs-dist@3.11.174/cmaps/`）可达时发生。可以改成内网镜像；把 URL 留空或填 `off` 则严格离线，只使用内嵌表、不发起任何兜底请求。
- **带片段的深链接**：`[[file.docx#page=2]]`、`[[deck.pptx#slide=3]]`、`[[表格.xlsx#预算总览!A1:C5]]` 会按扩展名归属在对应标签页视图打开（同一文件已打开时复用并聚焦已有标签页），并跳转到对应片段；原生 PDF 通过 ephemeral subpath 接收 `#page=N`。内嵌预览与标签页都支持片段定位，从 Omni Office 复制的 PDF/PPTX 链接会指向当前页/当前幻灯片。
- **数据落点与迁移**：配置保存在 `<vault>/.obsidian/plugins/omni-office/data.json`（`format: 2`）。首次启动会把旧 v0.1 的 `data.json`（含 `routing`、`anyViewer`、`officeSuite` 段落）迁移并把规范化后的值写回，同时在 `legacySnapshot` 保留迁移前快照（后续启动与保存均原样保留、不会嵌套或丢失）。不涉及账号或凭据。
- **测试与质量门禁：**
  - `npm run typecheck` — 对 `src/` 与 `vendor/office-suite/src/` 全量 TypeScript 检查。
  - `npm run lint` — 宿主代码执行 `eslint .`（`obsidianmd.configs.recommended`）。
  - `npm test` — 基于真实构建产物 `main.js` 的 Node 测试套件：片段解析与深链接、内嵌生命周期/并发/移除回收、OOXML/CSV 往返保真与只读保护、保存队列竞态、公式与日期语义、跨表公式、生命周期与卸载、旧版配置迁移、扩展名冲突以及产物/CSS/许可审计。
  - `npm run build` — 生产构建 `main.js` 与合并后的 `styles.css`。
  - `npm run preflight` — 社区审核预检门禁（`scripts/preflight.mjs`）；发版 bump 尚未 commit 时可加 `--skip-git-clean`。
- **许可证：GPL-3.0-only**（全文见 `LICENSE`）。组合构建包含 HyperFormula 3.5.0（GPL-3.0-only）及 Office Suite（GPL-3.0-or-later）。Office Suite 署名、1.0 之前版本保留的 Any Viewer（MIT）版权声明、PDF.js / Adobe CMap 许可以及打包的 JavaScript 库清单见 `THIRD_PARTY_NOTICES.md`；`THIRD_PARTY_LICENSES.md`（由 `npm run licenses` 从构建 metafile 生成）收录全部打包库的完整许可证文本，并随每个 GitHub Release 附件分发。对外分发构建产物时，请同时公开完整对应源码（本仓库，含 `vendor/office-suite/`）。
