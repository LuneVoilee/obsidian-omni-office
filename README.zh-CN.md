<div align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="https://raw.githubusercontent.com/LuneVoilee/obsidian-omni-office/main/resources/library-banner-night.jpg">
    <img src="https://raw.githubusercontent.com/LuneVoilee/obsidian-omni-office/main/resources/library-banner-day.jpg" width="680" alt="Omni Office 全能办公">
  </picture>
  <p><strong>思绪所至，办公随行</strong></p>
  <p>原生打开、编辑与嵌入——Office 文档，从此也是 Obsidian 知识库的一等公民。</p>
  <p>
    <img alt="Obsidian" src="https://img.shields.io/badge/OBSIDIAN-v1.13.0%2B-7C3AED?style=for-the-badge&logo=obsidian&logoColor=white" />
    <a href="https://github.com/LuneVoilee/obsidian-omni-office/releases"><img alt="Version" src="https://img.shields.io/github/v/release/LuneVoilee/obsidian-omni-office?style=for-the-badge&label=VERSION&color=007EC6" /></a>
    <img alt="Community Plugins" src="https://img.shields.io/badge/COMMUNITY_PLUGINS-COMING_SOON-F59E0B?style=for-the-badge&logo=obsidian&logoColor=white" />
    <!-- 上架社区插件市场后：删掉上面那行 COMING_SOON，取消下面两行注释
    <img alt="Downloads" src="https://img.shields.io/badge/dynamic/json?url=https%3A%2F%2Fraw.githubusercontent.com%2Fobsidianmd%2Fobsidian-releases%2Fmaster%2Fcommunity-plugin-stats.json&query=%24%5B%22omni-office%22%5D.downloads&label=DOWNLOADS&style=for-the-badge&color=7C3AED&logo=obsidian&logoColor=white" />
    <a href="https://obsidian.md/plugins?id=omni-office"><img alt="Community Plugins" src="https://img.shields.io/badge/COMMUNITY_PLUGINS-AVAILABLE-4CAF50?style=for-the-badge&logo=obsidian&logoColor=white" /></a>
    -->
  </p>
  <p>
    <img alt="Language" src="https://img.shields.io/badge/LANGUAGE-TYPESCRIPT-3178C6?style=for-the-badge&logo=typescript&logoColor=white" />
    <a href="LICENSE"><img alt="License" src="https://img.shields.io/badge/LICENSE-GPL--3.0--ONLY-D97706?style=for-the-badge" /></a>
    <a href="https://github.com/LuneVoilee/obsidian-omni-office/pulls"><img alt="PRs Welcome" src="https://img.shields.io/badge/PRS-WELCOME-4CAF50?style=for-the-badge" /></a>
  </p>
  <p>
    <a href="#一站式覆盖五类办公格式">支持格式</a> ·
    <a href="#把文档片段直接嵌进笔记">嵌入语法</a> ·
    <a href="#安装与上手">安装</a> ·
    <a href="#常见问题与当前限制">常见问题</a> ·
    <a href="README.md">English</a>
  </p>
</div>

> **关于维护与反馈**：Omni Office 会持续长期维护与迭代。Office 文件格式复杂、边界情况极多，如果你在使用中遇到排版异常、编辑报错或有想要的功能，非常欢迎提交 [Issue](https://github.com/LuneVoilee/obsidian-omni-office/issues)；也欢迎开发者提交 [Pull Request](https://github.com/LuneVoilee/obsidian-omni-office/pulls)，一起把 Obsidian 里的办公体验做好。

## 为什么选择 Omni Office？

Obsidian 专为 Markdown 而生，日常高频使用的 Word、Excel、PPT 与 PDF 在库中往往只能停留在附件层。查阅与编辑仍需依赖外部软件，文档里的关键内容也难以直接引用进笔记正文。

**Omni Office 用一个插件打通读写与嵌入，让 Office 文件真正融入你的知识库：**

- **原生读写，无需跳转** — 在 Obsidian 标签页里直接打开并编辑 Word、Excel、PPT、CSV 与 PDF，告别在笔记和外部办公软件之间反复切换。
- **动态嵌入，实时联动** — 沿用熟悉的 `![[...]]` 语法，精准嵌入文档章节、表格区域、单页幻灯片或 PDF 页码。改一次原文件，所有引用笔记自动刷新，彻底告别过期截图。
- **统一视觉，契合主题** — 一套皮肤接管五类格式，自然贴合浅色与深色模式；编辑页与笔记预览的外观相互独立，且绝不污染原文件样式。
- **本地优先，安全可控** — 文档纯本地处理、绝不上传，支持完全离线运行；外部软件（如 Excel）同时修改文件时，支持自动合并与冲突选择。

## 一站式覆盖五类办公格式

| 格式 | 核心能力 |
| --- | --- |
| **Word** · `.docx` | 排版、表格与图片编辑 · 按标题嵌入指定章节 |
| **Excel** · `.xlsx` | 函数公式与跨表选区 · 为选区或全表数据区域设置框线 · 区域嵌入并一键回跳原表 |
| **PowerPoint** · `.pptx` | 幻灯片编辑、备注与全屏放映 · 单页嵌入 · 导出 Markdown |
| **PDF** · `.pdf` | 多色标签批注 · 页码范围嵌入 · 批注导出并自动回链原文 |
| **CSV / TSV** · `.csv` `.tsv` | 即开即改、支持公式样式 · 原格式保存或另存为 XLSX |

编辑器共用单行工具栏。分屏时，放不下的工具会按组收进 **…**。保存状态和外观菜单位于标题栏，隐藏标题栏后会移到工具栏。右下角可调整缩放比例。Word 的纸张切换、PowerPoint 的视图和备注、PDF 与 PowerPoint 的翻页控件都在底栏。

在 **外观与皮肤 → 表格编辑器行列标** 中，可调整行标宽度（默认 36 像素）和列标高度（默认 24 像素）。设置只影响编辑器，不改变文件中的行高、列宽或内嵌显示。

在 **数字格式** 中可选择常规、整数、数值、货币、百分比或文本。把 25% 切回 **常规** 后会显示 0.25，原值和其他样式保留。CSV / TSV 请另存为 XLSX 以保留格式。

右键点击行号或列标即可插入或删除行列。点击字体颜色或填充颜色图标可直接应用当前颜色，点击旁边的箭头可打开色板。

点击 **美化**，可为选区套用十款表格样式，首行作为表头。仅选一个单元格时，样式应用于整张工作表的已用数据区域。可切换配色、自定义颜色、调整行高列宽或适配窗口宽度。点击 **＋** 可使用与字体颜色、填充颜色相同的色板、自定义颜色和取色器。选择 **自动** 恢复默认蓝色。拖动面板左边缘可调节宽度。窄窗口中面板移至表格下方，可拖动上边缘调节高度。双击分隔线恢复默认大小。网格线开关只影响当前视图。CSV / TSV 请另存为 XLSX 以保留样式。

在 XLSX、CSV、TSV 中，点击表内单元格或框选区域，使用 **筛选**（`Ctrl+Shift+L`）在首行显示下拉按钮。可搜索、勾选值或组合多列条件。筛选仅在当前会话生效，保存时保留所有行。**排序** 会改变并保存记录顺序。使用 **自定义排序** 可指定是否包含标题、将单列选区扩展至相邻数据、设置多个关键字及优先级。按 `Ctrl+Z` 可撤销排序。

在选区内右键可保留选区，在选区外右键会选中目标单元格。菜单提供复制、粘贴、清空、排序和筛选等操作。右键单个行号或列标，可按像素设置行高或列宽、在下方插入行或在右侧插入列，也可以删除该行或列。右键 XLSX 工作表标签可新建或删除工作表。

编辑 XLSX、CSV 或 TSV 时，点击 **ƒx** 默认打开「常用函数」。可按名称或用途搜索整个函数库，也可从左侧选择类别。用 ↑ 和 ↓ 切换函数，底部同步显示参数格式，按回车或双击即可插入。

点击**字体颜色**或**填充颜色**图标，直接将图标下沿的颜色应用到选区。点击右侧箭头可选预设色、用 RGB、HSL 或 HEX 自定义颜色，或在支持的环境中用取色器吸取屏幕颜色。CSV 和 TSV 需另存为 XLSX 才能保留格式。

## 把文档片段直接嵌进笔记

无需学习新规则，直接沿用 Obsidian 的双链语法即可。内嵌内容在**阅读视图**和**实时预览**中为只读展示，点击预览上的打开按钮即可进入标签页编辑原文件。

| 目标内容 | 嵌入写法 |
| --- | --- |
| Word 指定章节 | `![[项目方案.docx#验收标准]]` |
| Excel 单元格区域（指定宽度） | `![[项目预算.xlsx#支出!A1:D8\|480]]` |
| PPT 单页幻灯片 | `![[设计评审.pptx#slide=3]]` |
| PDF 页码范围 | `![[调研报告.pdf#page=6~7]]` |

如果只想留一个跳转入口，去掉开头的 `!` 即可（例如 `[[设计评审.pptx#slide=3]]`）。演示 PPT 或阅读 PDF 时，也可以通过命令面板直接复制当前页链接。

<details>
<summary><strong>展开查看：尺寸控制、范围写法与外观设置</strong></summary>

- **尺寸参数**（写在片段之后）：`|480` 指定宽度，`|x240` 指定高度，`|480x240` 同时指定宽高，`|width:50%` 占笔记栏宽度的一半。
- **预览卡片**的操作适用于 Word、表格、PPT 和 PDF。顶栏可在标签页或系统默认应用中打开文件。实时预览下点击代码图标可选中当前卡片的嵌入链接。「更多操作」（⋯）可调整外观、查看来源路径，或设置鼠标悬停和键盘聚焦时才显示顶栏和底栏。双击正文会按「内嵌预览」中的默认跳转方式打开文件。折叠模式下可通过底栏展开或收起长预览。
- 在「设置 → Omni Office → 内嵌预览」中可开启「所有卡片悬停时显示顶栏和底栏」，默认关闭。切换后立即应用到所有已打开的卡片，仍可通过「更多操作」临时调整单张卡片。
- **更多操作 → 卡片内纵向滚动**可切换两种模式。开启时在卡片内上下滚动，不显示展开条。关闭后，长内容通过底栏「展开全部」和「收起」查看。PDF、Word、PPT 和指定高度的卡片默认滚动，未指定高度的表格默认折叠。宽表仍可左右滚动。
- **表格预览**会先隐藏空白行列，再应用预览行列上限。宽表默认等比缩小至最低 70%，仍超宽时可横向滚动。多工作表文件可在顶栏切换工作表，「更多操作」可调整缩放。底栏显示预览行数。写入 `|x240` 可固定高度并在表内滚动。
- **表格范围**：除了单元格区域，也可以只写工作表名 `#支出`，或用 `#5:20` 指定第 5 至 20 行。表格预览默认上限为 100 行 × 30 列，可在 **设置 → Omni Office → 内嵌预览** 中调整。
- **皮肤设置**：可在 **设置 → Omni Office → 外观与皮肤** 中分别调整标签页与内嵌预览的样式，支持浅色/深色纸张（PDF 另支持护眼米色），切换皮肤不会改变原 Excel 文件中的样式。
- 在表格编辑器或内嵌预览的 **外观与表格显示** 菜单中，可调整网格与边框、斑马纹、密度、圆角与外框、单元格配色。这些选项只影响显示。要为单元格套用样式，请用 **美化**。

</details>

## 安装与上手

仅支持 **Obsidian 桌面版 1.13.0 及以上**。

当前暂未上架社区插件市场，请通过 **GitHub Releases 手动安装**（正式上架后，可直接在 **设置 → 第三方插件 → 浏览** 中搜索 **Omni Office** 安装）：

1. 前往 [GitHub Releases](https://github.com/LuneVoilee/obsidian-omni-office/releases)，下载同一版本下的 `main.js`、`manifest.json` 和 `styles.css`。
2. 在知识库中新建目录 `.obsidian/plugins/omni-office/`，将三个文件放入其中。
3. 重启 Obsidian，在 **设置 → 第三方插件** 中启用 **Omni Office**。

在 **设置 → Omni Office** 中，可通过图标和简短说明找到六个设置分区。顶部横幅随 Obsidian 主题切换，离线也可显示。

**初次使用**：在文件列表中右键点击任意 Office 文档，选择 **在 Omni Office 中打开** 即可体验。如果你习惯继续使用 Obsidian 自带的 PDF 阅读器，可以在 **设置 → Omni Office → 格式接管与 PDF** 中关闭 PDF 接管。

## 常见问题与当前限制

<details>
<summary><strong>CSV 和 TSV 可以套用样式、使用函数吗？</strong></summary>

可以。编辑时与 Excel 表格一样支持公式和样式（出于兼容性考虑，原文件中以 `=` 开头的字段会按纯文本打开）。

由于 CSV / TSV 格式本身只存储纯文本，添加公式或样式后保存时会弹出三种选择：

- **另存为 XLSX**：在同目录新建并打开工作簿，完整保留公式、样式与行列尺寸（重名时自动编号），原文件保持在上次保存的状态。
- **继续保存为 CSV / TSV**：仅向文件写入数据与计算结果；当前标签页关闭前，公式和样式仍可继续编辑。确认一次后，后续同类修改会自动按此方式保存。
- **取消**：暂不写入，之后可按 `Ctrl+S` 重新选择。若直接关闭仍有未保存改动的标签页，插件会尝试在同目录生成一份 XLSX 恢复副本。

</details>

<details>
<summary><strong>文件会上传云端吗？能完全离线使用吗？</strong></summary>

所有文档均在本地处理，绝不上传。常用的中日韩 PDF 字符映射（CMap）已内置；仅遇到生僻编码时默认会尝试从 `unpkg` 下载缺失映射。如需彻底离线使用，在 **格式接管与 PDF** 中清空 CMap 网址或填入 `off` 即可。

</details>

<details>
<summary><strong>如果在 Excel 等外部软件里同时改了文件怎么办？</strong></summary>

Omni Office 检测到外部修改后会提示 **重新载入并恢复修改**：互不冲突的改动会自动合并，同一单元格发生冲突时由你选择保留哪一版。如果文件正被其他软件占用导致无法保存，关闭对应软件后点击工具栏的 **未保存 · 点击重试** 即可。

</details>

<details>
<summary><strong>目前有哪些编辑限制？</strong></summary>

- **Word**：含分栏符的文档目前以只读模式打开。
- **Excel**：锁定的数组区域可选中与复制，暂不可编辑；暂不支持重命名工作表；带角标的公式结果可能来自旧的 Excel 缓存（选中单元格可查看说明）。

</details>

## 参与贡献与开源协议

- 遇到 Bug 或有功能建议：[提交 Issue](https://github.com/LuneVoilee/obsidian-omni-office/issues)
- 欢迎提交 [Pull Request](https://github.com/LuneVoilee/obsidian-omni-office/pulls) 参与改进
- 开源协议：[GPL-3.0-only](LICENSE) · [第三方声明](THIRD_PARTY_NOTICES.md) · [第三方许可证](THIRD_PARTY_LICENSES.md)