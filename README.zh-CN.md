# OmniOffice

[English](README.md) | **简体中文**

**一个插件、一套 Office 引擎、一层统一皮肤。** OmniOffice（`omni-office`）让你在 Obsidian 里直接打开并编辑 Word、Excel、PowerPoint、CSV/TSV 与 PDF，在笔记里用 `![[文件#片段|尺寸]]` 只读内嵌预览，并让标签页与内嵌共享同一套 CSS Token 皮肤层。不存在第二套渲染器：标签页编辑与内嵌预览都构建在同一套内置 [Office Suite](https://github.com/VishalRashmika/office-suite) 引擎之上。

## 截图

![OmniOffice 单引擎架构示意图](docs/screenshots/architecture.svg)

*架构示意图（非界面截图）：标签页编辑与只读内嵌共享同一套 Office Suite 引擎与 `--omni-*` 皮肤层。基于当前构建截取真实界面截图的清单见 [docs/screenshots/CAPTURE.md](docs/screenshots/CAPTURE.md)。*

## 功能特点

- **全部 Office 格式单一引擎** — `.docx`、`.xlsx`、`.csv`、`.tsv`、`.pptx`、`.pdf` 标签页统一使用 Office Suite 编辑器（所见即所得 Word、带公式的表格网格、幻灯片编辑/放映/备注、PDF 批注与配色方案）。编辑与内嵌共用解析器、公式求值与文档模型，同一文件不会走两套管线。
- **只读内嵌预览** — 在笔记里写 `![[报告.docx#page=2|300]]`，阅读视图与实时预览都会在轻量只读框架里显示该页，无需离开当前笔记。内嵌懒加载（滚动接近时才渲染）、限并发（最多 2 个同时渲染）、可取消（过期结果绝不写回 DOM），笔记关闭时完整释放；内置抢占预算，遇到其他内嵌插件会主动让出而不是互相抢占循环。
- **片段感知的内嵌** — 页码（`#page=2`、`#page=2~5`、`#2~`）、工作表与单元格区域（`#预算总览`、`#预算总览!A1:D10`、`#5:20`）、DOCX 标题（`#引言`）以及 `.pptx`/`.pdf` 的页码片段；尺寸支持 `|300`、`|x200`、`|300x200` 或 CSS 声明（`|width:50%`）。
- **统一皮肤系统** — 标签页与内嵌可分别选择 `office-native`、`obsidian-native`、`compact-flat` 三套皮肤；纸张支持 `light`、`dark`、`sepia`；表格层支持 `spreadsheet` / `horizontal` / `minimal` 网格风格、斑马纹、密度、圆角以及单元格源色 `preserve` / `theme` 覆盖。皮肤完全由 CSS（`--omni-*` Token + `data-omni-*` 属性）驱动，**绝不改写 `.xlsx` 内的 XML 样式数据**。
- **兼容 Style Settings** — 内置 `/* @settings */` 块（id `omni-office`），把强调色、表面色、边框、表格配色、圆角、单元格内边距、表格字号暴露给 Style Settings 插件。
- **离线优先的 PDF 中文支持** — 常用 Adobe CMap 表已内嵌进构建产物，中日韩 PDF 无需联网即可正确渲染；可配置的 CMap URL 仅作兜底，拉取失败时会用无 CMap 方式重试并弹出一次性提示，而不是显示空白页。
- **安全的 PDF 归属切换** — 默认由 OmniOffice 接管 `.pdf`；关闭开关、扩展名被其他插件占用或插件卸载时，都会干净地恢复 Obsidian 原生 `pdf` 视图。
- **单一设置页** — 一个 **OmniOffice** 设置页包含五个分组（通用与语言 / 外观与皮肤 / 内嵌预览 / 格式与 PDF / 演示文稿），取代旧版多个设置页；旧 v0.1 的 `data.json` 会自动迁移。

## 安装说明

### 方式 A：社区插件市场（普通用户推荐）

1. 打开 **设置 → 第三方插件 → 浏览**。
2. 搜索 **OmniOffice** 并安装。
3. 在 **设置 → 第三方插件** 中启用 **OmniOffice**。

### 方式 B：手动放置发布文件

下载 Release 附件，把以下 **3 个文件**一起放进库的 `.obsidian/plugins/omni-office/`（Windows 路径写法：`.obsidian\plugins\omni-office\`）：

- `main.js`
- `manifest.json`
- `styles.css`

然后在 **设置 → 第三方插件** 中启用 **OmniOffice**。如果之前单独安装过 **Any Viewer** 或 **Office Suite**，请先关闭或卸载它们——它们会抢占相同扩展名并造成冲突。

> **从 0.1.x 升级：** 旧版的懒加载分包 `exceljs.js`、`pptx.js`、`docx-md.js` 已废弃——v1.0.0 将全部代码打进 `main.js`。如插件目录里还残留这三个文件，请手动删除。

### 方式 C：从源码构建（二次开发）

```bash
npm install
npm run build
npm run deploy        # 把 main.js、manifest.json、styles.css 复制进你的库
```

`npm run deploy` 默认部署到 `scripts/deploy.mjs` 里配置的库路径（`D:/UnityProjects/MoeStudio/Assets/策划库`）。可用参数覆盖目标库或跳过配置修改：

```bash
node scripts/deploy.mjs --vault "D:/path/to/your/Vault"
node scripts/deploy.mjs --no-config
```

部署脚本会复制 3 个运行时文件、备份 `community-plugins.json`，在启用列表中加入 `omni-office`（移除旧 id `any-viewer`、`office-suite`、`office-any-viewer`，但**不删除**旧目录）。之后在 Obsidian 里执行命令 **“Reload app without saving”** 或手动重启即可。

## 用法说明

### 默认打开方式

双击支持的文件（或使用命令 **OmniOffice: 在 OmniOffice 中打开当前文件**、文件列表右键 **在 OmniOffice 中打开**）会在标签页中打开：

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
![[附件.pdf#page=1|width:50%]]
```

规则：

- 片段必须写在 `|别名` **之前**（`|300#page=2` 不会被解析）；范围用 `~`（也接受 `-`），末尾的 `~` 表示“直到最后”。
- 尺寸支持 `300`（宽）、`x200`（高）、`300x200`，或 CSS 声明（`width:50%`、`min-width:300px`、`max-height:400px`）。
- 每个内嵌头部显示文件图标、文件名、片段徽标，以及“在标签页打开”“外部打开”按钮；头部可在设置中隐藏。
- 表格内嵌有行列上限（默认 100 行 × 30 列）；超出时显示提示与“在标签页打开”按钮，而不是把整张表铺开。
- 可在 **设置 → OmniOffice → 内嵌预览** 按格式关闭内嵌；关闭后该格式回退为紧凑文件卡片。

### 设置页

**设置 → OmniOffice** 包含五个分组：

1. **通用与语言** — 界面语言（`auto` / 中文 / English）。
2. **外观与皮肤** — 标签页皮肤、内嵌皮肤、默认纸张，以及表格层（风格、斑马纹、密度、圆角、单元格颜色覆盖）。
3. **内嵌预览** — 各格式内嵌开关（DOCX、表格、PPTX、PDF）、是否显示头部、最大高度、只读行列上限。
4. **格式与 PDF** — PDF 标签页归属开关、PDF 自动保存、默认 PDF 配色方案、兜底 CMap URL。
5. **演示文稿** — PPTX 默认视图模式、切换动画、速度与页码徽标显示。

外观设置修改后，已打开的编辑器与在屏内嵌会立即刷新，无需重启。

### 命令

所有命令统一以 `OmniOffice:` 为前缀：

- `OmniOffice: 在 OmniOffice 中打开当前文件`
- `OmniOffice: PPTX：开始全屏放映` / `下一页` / `上一页` / `切换演讲者备注` / `切换幻灯片缩略图` / `导出为 Markdown 笔记` / `复制当前页深链接`
- `OmniOffice: PDF：导出批注为 Markdown 笔记` / `自定义配色方案与标签` / `复制当前页 Obsidian 深链接` / `保存修改` / `顺时针旋转当前页 90°`

### 上游同步

引擎位于 `vendor/office-suite`，以 git subtree 维护并尽量与上游保持一致（仅包含 `THIRD_PARTY_NOTICES.md` 列出的最小适配）。已配置远程 `upstream-office-suite` → `https://github.com/VishalRashmika/office-suite.git`（分支 `main`）。

```bash
npm run upstream:status                         # 查看上游新提交
node scripts/upstream.mjs pull office-suite     # 合并上游全部新提交
node scripts/upstream.mjs pick office-suite <commit-sha>   # 只挑选单个修复提交
npm run verify && npm run build
```

把 `vendor/` 当作只读目录：宿主功能写在 `src/`，需要调整上游行为时通过宿主包装（`HostBridge`、视图子类）实现，而不是直接改 vendor 文件。

## 限制、隐私与许可证

- **仅桌面端**（`isDesktopOnly: true`，最低 App 版本 `1.13.0`）：编辑器依赖桌面端 ProseMirror/DOM 与 Node 能力。
- **网络访问**：文档在本地读取，绝不上传。唯一的网络访问是可选的兜底 CMap 拉取——仅当内嵌表未覆盖某个 PDF 中日韩编码且用户配置的 `pdfCmapUrl`（默认 `https://unpkg.com/pdfjs-dist@3.11.174/cmaps/`）可达时发生。可以改成内网镜像，或完全依赖内嵌表离线工作。
- **带片段的深链接**：`[[file.docx#page=2]]` 会按扩展名归属在对应标签页视图打开；片段定位用于内嵌预览，从 OmniOffice 复制的 PDF 链接会指向当前页。
- **数据落点与迁移**：配置保存在 `<vault>/.obsidian/plugins/omni-office/data.json`（`format: 2`）。首次启动会把旧 v0.1 的 `data.json`（含 `routing`、`anyViewer`、`officeSuite` 段落）原地迁移，不覆盖已保存的值。不涉及账号或凭据。
- **测试与质量门禁：**
  - `npm run typecheck` — 对 `src/` 与 `vendor/office-suite/src/` 全量 TypeScript 检查。
  - `npm run lint` — 宿主代码执行 `eslint .`（`obsidianmd.configs.recommended`）。
  - `npm test` — 基于真实构建产物 `main.js` 的 Node 测试套件：片段解析、内嵌生命周期/并发/过期渲染守卫、跨表公式、表格样式无损性、生命周期与卸载、旧版配置迁移、扩展名冲突以及产物/CSS 纯度审计。
  - `npm run build` — 生产构建 `main.js` 与合并后的 `styles.css`。
  - `npm run preflight` — 社区审核预检门禁（`scripts/preflight.mjs`）；发版 bump 尚未 commit 时可加 `--skip-git-clean`。
- **许可证：GPL-3.0-or-later**（全文见 `LICENSE`）。Office Suite 采用 GPL-3.0-or-later，OmniOffice 作为组合作品以同一许可证分发。Office Suite 署名、1.0 之前版本保留的 Any Viewer（MIT）版权声明、PDF.js / Adobe CMap 许可以及打包的 JavaScript 库清单见 `THIRD_PARTY_NOTICES.md`。对外分发构建产物时，请同时公开完整对应源码（本仓库，含 `vendor/office-suite/`）。
