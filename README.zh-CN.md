# Office Any Viewer

[English](README.md) | **简体中文**

**把 `![[...]]` 片段内嵌预览与原生级 Office 编辑合进同一个插件。** Office Any Viewer 将 [Any Viewer](https://github.com/tingke/obsidian-any-viewer)（内嵌预览、阅读器标签页、HTML/iWork/文本预览、docx 转 Markdown）与 [Office Suite](https://github.com/VishalRashmika/office-suite)（Word 所见即所得编辑、带公式的表格编辑、PPT 放映与备注、PDF 批注与配色）合并为一个插件，提供统一的文件类型路由和可同步的上游 subtree 仓库结构。

## 截图

![笔记内混合内嵌 PPTX、XLSX 和 DOCX](docs/screenshots/any-viewer-mixed-embeds.png)

*内嵌混合预览（PPTX 片段 `#第3页`、XLSX 工作表 `预算总览`、DOCX 页面）——来自上游 Any Viewer 宣传目录的真实 UI 截图，合并插件原样保留了这套内嵌引擎与语法。从当前构建重新截图的清单见 [docs/screenshots/CAPTURE.md](docs/screenshots/CAPTURE.md)。*

![宿主与 subtree 路由结构示意图](docs/screenshots/routing-architecture.svg)

*宿主插件与两个未改动的上游 subtree 的结构示意图（示意图，非界面截图）。*

## 功能特点

- **内嵌预览与所见即所得编辑兼得** — 笔记里的 `![[file.docx#page=2|300]]` 内嵌始终走 Any Viewer 预览引擎，而在文件列表双击文件默认打开 Office Suite 编辑器。
- **统一扩展名路由** — 按格式（`docx`、`xlsx`、`csv`、`tsv`、`pptx`、`pdf`）分别选择 Office Suite 编辑器、Any Viewer 阅读器，PDF 还可选原生阅读器。修改立即生效，无需重启。
- **随时切换视图且不丢未保存编辑** — 右键菜单和命令面板可把文件在另一种视图里用**新标签页**打开，不会原地卸载正在编辑的脏缓冲区。
- **阅读器级浏览体验** — Any Viewer 阅读器提供缩略图/目录侧栏、分页、缩放、文档内搜索、阅读位置记忆与片段定位，和 Office Suite 编辑器并行可用。
- **覆盖 Office Suite 不支持的格式** — HTML（`.html`、`.htm`、`.shtml`、`.xht`、`.xhtml`）、纯文本（`.txt`）、老版 Excel（`.xls`）以及苹果 iWork（`.pages`、`.key`、`.numbers`，默认关、可开启）直接由 Any Viewer 处理。
- **安全的 PDF 归属切换** — 默认用 Office Suite 批注/配色 PDF 视图；切回原生 PDF 或卸载插件时会干净恢复 Obsidian 原生 `pdf` 视图映射。
- **隔离且无并发覆盖的配置存储** — 单个 `data.json` 内分 `routing`、`anyViewer`、`officeSuite` 三个命名空间，配串行写队列，两个上游模块同时写配置不会互相覆盖。
- **方便持续合并上游的仓库结构** — 两个上游仓库以带完整历史的 git subtree 放在 `vendor/`，配有独立 remote；宿主代码全在根目录 `src/`，不手工改 `vendor/`，上游后续更新可干净合并或挑选单提交合并。

## 安装说明

### 方式 A：从源码构建并部署到本地库（二次开发推荐）

在本仓库根目录执行：

```bash
npm install
npm run deploy
```

`npm run deploy` 会构建并部署到 `scripts/deploy.mjs` 里的默认库路径（`D:/UnityProjects/MoeStudio/Assets/策划库`）。可用参数覆盖目标库或只拷文件不改配置：

```bash
node scripts/deploy.mjs --vault "D:/path/to/your/Vault"
node scripts/deploy.mjs --no-config
```

默认部署脚本会：

1. 把全部 **6 个运行时文件**复制到 `<vault>/.obsidian/plugins/office-any-viewer/`。
2. 把 `community-plugins.json` 备份为 `community-plugins.json.before-office-any-viewer.bak`。
3. 在启用列表中移除 `any-viewer` 和 `office-suite`，加入 `office-any-viewer` —— **旧的两个插件目录原封不动保留在磁盘上**。

随后请在 Obsidian 里操作（Obsidian 运行期间内存里缓存着插件启用列表）：先保存笔记，然后执行命令面板里的 **“Reload app without saving”（不保存重新加载应用）**，或手动重启 Obsidian。

### 方式 B：手动放置构建产物

把 Release 附件（或自己构建出的文件）共 **6 个文件**一起放进库的 `.obsidian/plugins/office-any-viewer/`（Windows 路径写法：`.obsidian\plugins\office-any-viewer\`）：

- `main.js`
- `manifest.json`
- `styles.css`
- `exceljs.js`（懒加载分包：带主题样式的 Excel 预览）
- `pptx.js`（懒加载分包：含图表的 PPTX 预览）
- `docx-md.js`（懒加载分包：docx 转 Markdown）

然后打开 **设置 → 第三方插件**，确认单独的 **Any Viewer** 和 **Office Suite** 都已关闭（它们会抢占相同扩展名），再启用 **Office Any Viewer**。

> **重要**：因为其中有三个依赖按需懒加载，`main.js`、`manifest.json`、`styles.css` 老三样并不是完整运行时——分发或拷贝时必须连三个 `.js` 分包一起带上。

## 用法说明

### 默认打开方式

| 扩展名 | 双击默认视图 | 通过右键菜单 / 命令切换 |
| --- | --- | --- |
| `.docx` | Office Suite Word 编辑器（`docx-editor-view`） | Any Viewer 阅读器 |
| `.xlsx`、`.csv`、`.tsv` | Office Suite 表格编辑器（`spreadsheet-editor-view`） | Any Viewer 阅读器 |
| `.pptx` | Office Suite 演示文稿视图（`pptx-view`，含放映、备注） | Any Viewer 阅读器 |
| `.pdf` | Office Suite PDF 视图（`pdf-editor-view`，批注与配色） | Obsidian 原生 PDF 阅读器 |
| `.xls`、`.html` 及变体、`.txt` | Any Viewer（`any-viewer-file`） | — |
| `.pages`、`.key`、`.numbers` | 默认不接管（在 Any Viewer 设置中开启 iWork 后接管） | 右键菜单可用 Any Viewer 阅读器打开 |

- **在文件列表右键支持的文件**，可见 **“用 Office Suite 编辑器打开”** 和/或 **“用 Any Viewer 阅读器打开”**。
- **命令面板**：`用 Office Suite 编辑器打开当前文件 (Open in Office Suite)` 与 `用 Any Viewer 阅读器打开当前文件 (Open in Any Viewer)`，可在 设置 → 快捷键 里自行绑定。两者都在新标签页打开以保护未保存内容。

### 内嵌语法与片段

笔记内嵌始终使用 Any Viewer，并遵循 Any Viewer 设置页里的格式开关：

```markdown
![[项目需求说明书.docx#page=2|300]]
![[项目需求说明书.docx#page=2~5]]
![[市场预算.xlsx#预算总览!A1:D10|400]]
![[发布计划.pptx#page=3|320]]
![[活动页.html#hero]]
```

沿用 Any Viewer 的语法规则：片段必须写在 `|` **之前**（`|300#page=2` 属于预期不解析的写法）。完整语法表见 [vendor/any-viewer/README.md](vendor/any-viewer/README.md)（中文版见 `vendor/any-viewer/README.zh.md`）。

### 三个设置页

设置左侧会出现三个 `Office Any Viewer` 开头的标签：

1. **Office Any Viewer** — 各扩展名的默认打开方式下拉框（支持设置搜索索引）。
2. **Office Any Viewer (Any Viewer)** — 原版 Any Viewer 设置（界面语言 auto/zh/en、附件保存位置、粘贴/拖拽拦截、各格式开关、内嵌最大高度、HTML 脚本权限）。注意：在这里关掉某格式开关也会同时关掉它的内嵌预览；若该格式的标签页默认归属 Any Viewer，对应扩展名接管也会同步释放。
3. **Office Any Viewer (Office Suite)** — 原版 Office Suite 设置（PDF 配色模板、默认配色方案、按文件覆盖配色等）。

### 与上游同步（可选择性合并）

仓库已配置两个 git 远程：

- `upstream-any-viewer` → `https://github.com/tingke/obsidian-any-viewer.git`（subtree 目录 `vendor/any-viewer`，分支 `main`）
- `upstream-office-suite` → `https://github.com/VishalRashmika/office-suite.git`（subtree 目录 `vendor/office-suite`，分支 `main`）

因为 subtree 采用非 squash 合并，上游原始提交对象保留在你的 git 历史里，所以既能整支合并，也能只挑某一个提交合并：

```bash
# 1. 只查看上游新提交，不做任何合并
npm run upstream:status
# 离线只看上次 fetch 结果：node scripts/upstream.mjs status --no-fetch

# 2a. 合并某个上游的全部新提交（建议在干净工作区执行）
node scripts/upstream.mjs pull any-viewer
node scripts/upstream.mjs pull office-suite

# 2b. 或者只合并某一个指定的上游提交（比如只挑一个你需要的修复）
node scripts/upstream.mjs pick any-viewer <commit-sha>
node scripts/upstream.mjs pick office-suite <commit-sha>

# 3. 合并/挑选之后跑验证和构建
npm run verify
npm run build
```

**让上游合并长期少冲突的约定：**

- 把 `vendor/` 当作**只读目录**（只由 `git subtree` 或 `git apply --directory` 维护）。你的二次开发功能写在根目录 `src/`，需要调整上游行为时在 `src/main.ts` 里包装/扩展子插件实例的方法。
- `tests/core.test.mjs` 里有上游视图类型 ID 的漂移守卫测试——上游一旦改了视图 ID 常量，测试会直接失败并提示你去更新路由映射。
- 想把合并后的仓库推到你自己的 GitHub 远程库：先在 GitHub 建空仓库，再执行 `git remote add origin <你的仓库地址>` 和 `git push -u origin main`（两个 `upstream-*` 远程保持独立用于追踪上游）。

## 限制、隐私与许可证

- **仅桌面端**（`isDesktopOnly: true`，最低 App 版本 `1.13.0`）。Office Suite 的编辑器依赖桌面端 ProseMirror/DOM 与 Node 能力；虽然 Any Viewer 单独支持移动端，合并版因同时注册 Office Suite 编辑器视图统一标记为桌面端。Any Viewer 的声明式设置要求 App `1.13.0` 及以上。
- **PDF 视图的外部网络请求（继承自 Office Suite）**：Office Suite 的 PDF 阅读器在加载 PDF 时会从 `https://unpkg.com/pdfjs-dist@3.11.174/cmaps/` 拉取中日韩字符映射表（cmaps）。PDF 文档数据本身在本地读取，不上传任何文档内容；内嵌预览与 Office Suite 文档编辑器也不需要后端服务器。
- **带片段的深链接**：Any Viewer 的 `[[file.docx#page=2]]` 深链接内部调用 `leaf.openFile`，跟随扩展名的默认归属。如果 `.docx` 归 Office Suite，会打开编辑器而不会执行 `#page=N` 定位（频繁使用页码深链接时可右键用 Any Viewer 阅读器打开，或把 `.docx` 默认归属切回 Any Viewer）。
- **数据落点与迁移**：全部配置保存在 `<vault>/.obsidian/plugins/office-any-viewer/data.json`（`routing`、`anyViewer`、`officeSuite` 三个命名空间）。首次启动时若对应命名空间为空，会自动读取旧 `any-viewer` 和 `office-suite` 目录下的 `data.json` 导入（绝不覆盖合并插件里已经保存的数据）。不涉及账号或凭据。
- **测试与质量门禁：**
  - `npm run typecheck` — 对 `src/` 与两个上游 `src/` 全量 TypeScript 检查。
  - `npm run lint` — 在宿主代码上执行 `obsidianmd.configs.recommended` 规则（`eslint .`）。
  - `npm test` — 宿主单元/集成/懒加载 chunk 测试（针对真实构建产物）+ 两个上游各自的 Node 测试套件（无 Chrome 环境时浏览器 E2E 自动跳过）。
  - `npm run build` — 生产构建（`main.js`、`exceljs.js`、`pptx.js`、`docx-md.js`、合并后的 `styles.css`）。
  - `npm run preflight` — 社区审核预检门禁（`scripts/preflight.mjs`），发版 bump 尚未 commit 时可加 `--skip-git-clean`。
- **许可证：GPL-3.0-or-later。** Office Suite 采用 `GPL-3.0-or-later` 许可证；将 Any Viewer（MIT，兼容 GPL）与其合并后，**合并作品对外分发时必须遵循 GPL-3.0-or-later 并公开完整源代码与版权声明**。
  - Office Suite — 版权所有者 Vishal Rashmika，见 `vendor/office-suite/LICENSE`（已复制到根目录 `LICENSE`）。
  - Any Viewer — 版权所有者 (c) 2026 tingke，MIT License，见 `vendor/any-viewer/LICENSE`。
