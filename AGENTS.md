# AGENTS.md — Omni Office（单引擎二次开发仓库）

本仓库是单一 Obsidian 插件 **Omni Office**（id `omni-office`，v1.0.0 起）：

- 唯一底层引擎：Office Suite（GPL-3.0-or-later）→ `vendor/office-suite`（remote `upstream-office-suite`，branch `main`）。
- `.docx/.xlsx/.csv/.tsv/.pptx/.pdf` 的标签页编辑与 `![[...]]` 只读内嵌全部共用该引擎。Any Viewer 已移除（MIT 版权声明保留在 `THIRD_PARTY_NOTICES.md`）。
- 宿主代码在 `src/`：`main.ts`（插件入口 + `HostBridge`）、`settings.ts`（`format: 2` 配置与迁移）、`settings-tab.ts`（单一设置页）、`core/`（扩展名所有权 `extensions.ts`、外观 `appearance.ts`、打开 `open.ts`）、`embed/`（`controller.ts` 生命周期、`renderers/` 四类只读渲染器、`fragment.ts`）、`pdf/cmaps.ts`（离线 CMap）、`host.css`（`--omni-*` Token / 皮肤 / 表格层 / Style Settings）。

## 核心铁律

1. **不要直接手改 `vendor/`**。只通过 `git subtree` 或 `scripts/upstream.mjs` 更新；本仓库在 `vendor/office-suite` 上保留的宿主适配清单见下方「Vendor 补丁与上游同步」。
2. 二开功能写 `src/`；调整上游行为优先用宿主包装：`src/views.ts` 的四个视图子类 + `src/main.ts` 的 `HostBridge`（实现 `OfficeHost`）。
3. **硬红线**：`main.js` 与 `package.json` 生产依赖不得出现 `docx-preview`、`exceljs`、`xlsx`/`SheetJS`、`pptx-preview`、`mammoth`、`turndown`；不得新增第二个渲染器或恢复 Any Viewer。
4. **单一写入方**：扩展名映射只由 `ExtensionOwnership`（`src/core/extensions.ts`）写入；皮肤只通过 `--omni-*` + `data-omni-*` 生效，绝不在皮肤路径改写 `.xlsx` XML 样式。
5. 命令统一 `Omni Office:` 前缀，设置只保留 `OmniOfficeSettingTab` 一个标签页。

## 本地版本号

每完成一项独立任务，交付前必须在本地升版一次，并在交付说明中写明旧版本、新版本和改动级别。版本采用 `大.中.小` 三段数字，同一任务按最大改动级别计算一次，子步骤、测试和升版本身不重复计数。

### 版本级别判定铁律

用户明确指定版本号或改动级别时，以用户指定为准。否则默认按小改动处理。升版前先核对历史判例，说明用户在改动前后分别能完成哪些任务，再按以下顺序判断。相同性质的任务保持相同评级。

1. **大改动（主版本）**。涉及核心架构重构或不兼容变更，例如更换底层 Office 引擎、配置格式不再兼容旧版本。版本示例为 `1.1.1` → `2.0.0`。
2. **中改动（次版本）**。新增独立产品功能或显著扩大产品功能边界。必须能明确指出用户此前无法独立完成、现在可以完成的任务，例如首次支持 PDF 编辑或 OCR 文字识别。已有流程中新增的处理环节不满足此条件。版本示例为 `1.1.1` → `1.2.0`。
3. **小改动（修订版本）**。已有功能的补全、缺陷修复、性能优化、交互改善、文档或配置调整均默认归入此类。新增按钮、弹窗、提示、快捷键、设置项、自动恢复和异常处理等局部能力也默认归入此类。版本示例为 `1.1.1` → `1.1.2`。

禁止依据修改行数、文件数量、开发耗时、实现难度、技术复杂度、测试数量，或新增的类、函数、组件、内部算法及辅助机制提高版本级别。无法明确证明符合更高级别时，一律向下取级。

### 历史判例

- `1.1.2` → `1.1.3`（小改动）。表格保存冲突弹窗、内存暂存、重新载入、自动合并与恢复修改均属于原有保存流程的优化，合计按一次小改动处理。

### 版本同步与验证

以当前本地 `manifest.json` 为基准，结合 Git 标签、提交记录和已完成的本地任务核对，避免重复计算或覆盖尚未发布的版本。同步更新 `manifest.json`、`package.json`、`package-lock.json` 的顶层与 `packages[""]` 版本，并在 `versions.json` 追加新版本到 `manifest.minAppVersion` 的映射，保留历史记录。用新版本执行下方预检。仅在用户明确要求时创建 Git 标签、推送或发布。

## 本地 Git 提交

每完成一项有文件改动的独立任务，必须在升版和交付前门禁通过后、回复用户前自动执行一次本地 `git commit`，无需再次询问。将任务改动和版本更新合并为一次提交。纯问答或没有文件变化时不创建空提交。

- 开始前检查 `git status`，提交前核对差异。只提交本任务涉及的文件或变更片段，保留其他任务的工作区改动和暂存状态。
- 提交信息简明说明改动。提交后核对 `git show --stat -1` 和 `git status`，交付时附上提交短哈希。若提交失败，排查并重试，仍无法完成时明确说明原因。
- 自动提交仅限本地。只有用户明确要求时才创建标签、推送或发布。

## 交付前必跑门禁

```bash
npm run typecheck   # 覆盖 src 与 vendor/office-suite/src
npm run lint        # eslint .（宿主代码跑 obsidianmd recommended）
npm test            # pretest 会重建产物；tests/*.test.mjs（测真实构建产物与 esbuild 源码包）
npm run build       # 产出 main.js + styles.css + .build-metafile.json
npm run licenses    # 由 metafile 重新生成 THIRD_PARTY_LICENSES.md（随 Release 分发）
node scripts/preflight.mjs --skip-git-clean --tag X.Y.Z   # X.Y.Z 必须等于 manifest.version
```

`eslint .` 只扫描 `src/`（宿主代码），`vendor/` 由 `npm run typecheck` 与 `tests/` 覆盖；lint 警告会在 preflight 汇总里显式列出，不作为失败项。preflight 的通过结论仅代表本地结构与流水线检查，社区目录能否发现插件仍取决于把默认分支上对应的裸 `X.Y.Z` tag 发布为 GitHub Release。

改完 `vendor/` 子树同步后，先确认换行符为 LF（仓库 `.gitattributes` 强制 `eol=lf`，上游正则按 LF 匹配）。`src/host.css` 不允许 `!important`；`tests/audit.test.mjs` 会扫描产物纯度、Token 数量、监听配对与遗留插件标识。

## Vendor 补丁与上游同步

`vendor/office-suite` 是 `upstream-office-suite` 的 `main` 子树；以下本地适配以提交形式沉淀在仓库中，**不是**上游代码：

- 宿主桥接：PDF document options（离线 CMap / loading task 生命周期）、公式引擎显式 workbook 上下文与日期/整列引用修复、OOXML 补丁式保存与只读保护、编辑器保存队列/深链接/清理修复、DOCX 图片视图/表格菜单/表格网格、PPTX 放映与工具栏的监听泄漏修复（`pptx-slideshow.ts` `stop` 清空 presentation/delegate/stageEl/hudEl 等引用并取消转场定时器，只退出自身放映层的全屏，`destroy` 幂等且实例可复用启动；`pptx-view.ts` `cleanupSession` 幂等并走完整销毁）、PPTX 超链接协议白名单与选中描边消费 `--omni-accent`、`pdf-view.ts` 不再硬编码 `"office-suite"`。
- 保真与无损保存：`xlsx-document.ts`（编辑基线 `baselineById` 仅重建脏单元格、新 Sheet 登记可编辑 DOM、缺 worksheet part 抛错、SST DOM/文本与 baseline 同次保存提交并按全部工作表实际引用更新 SST count，复用或清空字符串也更新）、`docx-document.ts`（`blockSources` 复用未改块原 XML、段落/字体/表格属性往返校验只读、分栏符 `w:br w:type="column"` 与 `w:br/@w:clear` 只读保护、`save` 拒绝只读文档）、`ooxml-parser.ts` / `ooxml-serializer.ts`（`registerBlockSource` / `getOriginalBlockElement`、高亮色映射回 `ST_HighlightColor`）、`style.ts`（`HIGHLIGHT_COLOR_NAMES`）、`cell.ts` / `workbook.ts` / `csv-service.ts`（`rawSource`、源字段与行尾边界、引号外分隔符识别、追加行非末记录强制 EOL、单 Sheet 序列化强校验、单次遍历行索引、行列增删同步 `csvSource` 并保留文件尾换行偏好）、`spreadsheet-view.ts`（`applyEditedValue` 无损编辑三入口、按文件重算 `readOnly`、ephemeral subpath 交接、CSV 隐藏 `+` 并拦截多 Sheet 写盘、XLSX 通过 `src/formula/` 管理 HyperFormula 会话、共享公式、数组区域保护和安全结构编辑、CSV 结构编辑走 `csv-service` 源同步）、`spreadsheet-tabs.ts`（`allowAddSheet` 选项隐藏新增按钮）。
- 会话与计算：`pdf-view.ts`（外部同步与保存共用 `saveQueue`/`editRevision`、冲突保留本地并阻断 `requestSave`/自动保存/失焦保存写盘、序列化后按 TFile 串行复核磁盘字节并写入，成功写盘始终更新基线，冲突授权绑定文档与磁盘快照，关闭未解决冲突时保存同目录恢复副本，接管外部版本清除撤销历史、冲突弹窗提供覆盖/另存副本/保留磁盘三种显式处置、`modify` 事件按实际写入字节判重替代 2.5s 时间窗、`vault.offref` 退订、重载串行绑定会话）、`pdf-document-adapter.ts`（`getPersistedBytes` / `recordPersistedBytes` 读写磁盘基线且不清除新编辑）、`formula-engine.ts`（XLSX 由宿主适配器求值，CSV 及显示格式保留原路径）、`spreadsheet-grid.ts` / `spreadsheet-history.ts` / `spreadsheet-tabs.ts`（公式交互、增量同步及工作表增删）。

同步流程：`node scripts/upstream.mjs fetch` → `node scripts/upstream.mjs status` 查看未合并提交 → `pull` / `pick <sha>` 时逐个比对上述文件，保留本地适配并变基到新上游代码（不要整文件覆盖）→ 检查 LF 与 `git diff --check` → `npm run verify && npm run build && node scripts/preflight.mjs --skip-git-clean --tag X.Y.Z`，其中 `tests/save-fidelity.test.mjs` 覆盖上述 P0 保真回归。长期应将可泛化的修复回推上游以减少本地补丁面。

## 构建约束

- 运行时仅 3 个文件：`main.js`、`manifest.json`、`styles.css`（已无 `exceljs.js` / `pptx.js` / `docx-md.js`）。
- `buildStyles()` 只拼接 `vendor/office-suite/styles.css` 与 `src/host.css`；修改构建时不要全局把 `stream` alias 到空 stub（桌面端需要真实 Node `stream`）。

## 许可证

包含 `hyperformula@3.5.0` 的组合包按 `GPL-3.0-only` 分发；`LICENSE` 保留 Office Suite 的 GPL 全文，`THIRD_PARTY_NOTICES.md` 保留 Office Suite 署名、Any Viewer（MIT）历史版权声明、PDF.js/Adobe CMap 与打包 JS 库清单，`THIRD_PARTY_LICENSES.md` 为 `npm run licenses` 生成的完整许可证文本（随 Release 附件分发）。面向用户的文案遵守仓库既有中英双语 README 同步更新要求。
