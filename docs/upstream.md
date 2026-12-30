# Office Suite 上游同步与本地适配

## 子树边界

保留完整子树，便于按提交同步上游。根构建从 `src/main.ts` 进入引擎源码，另行拼接上游样式。子树中的独立入口、设置页、预构建 `main.js` 和发布脚本用于上游项目，不进入宿主发布包。`view-fragment.ts` 等类型文件仍参与类型检查。

用 `npm run build` 生成的 `.build-metafile.json` 核对 `outputs["main.js"].inputs`。XLSX、CSV 和 TSV 编辑器共用 HyperFormula。`src/core/sheet-csv.ts` 接管文本表格的编辑、重绘和保存，避免网格重绘再次调用旧求值器。同步时核对 `renderGrid`、`changed`、`refreshValues`、`performSave` 和 `releaseSession`，验证 `sheet-text-storage.ts` 导出的 XLSX 仍能重开。PDF 配色由引擎的 `normalizeSettings` 校验，宿主负责旧版迁移。

## 同步时逐项核对

`vendor/office-suite` 是 `upstream-office-suite` 的 `main` 子树；以下本地适配以提交形式沉淀在仓库中，**不是**上游代码：

- 宿主桥接：PDF document options（离线 CMap / loading task 生命周期）、公式引擎显式 workbook 上下文与日期/整列引用修复、OOXML 补丁式保存与只读保护、编辑器保存队列/深链接/清理修复、DOCX 图片视图/表格菜单/表格网格、PPTX 放映与工具栏的监听泄漏修复（`pptx-slideshow.ts` `stop` 清空 presentation/delegate/stageEl/hudEl 等引用并取消转场定时器，只退出自身放映层的全屏，`destroy` 幂等且实例可复用启动；`pptx-view.ts` `cleanupSession` 幂等并走完整销毁）、PPTX 超链接协议白名单与选中描边消费 `--omni-accent`、`pdf-view.ts` 不再硬编码 `"office-suite"`。
- 保真与无损保存：`xlsx-document.ts`（编辑基线 `baselineById` 仅重建脏单元格、新 Sheet 登记可编辑 DOM、缺 worksheet part 抛错、SST DOM/文本与 baseline 同次保存提交并按全部工作表实际引用更新 SST count，复用或清空字符串也更新）、`docx-document.ts`（`blockSources` 复用未改块原 XML、段落/字体/表格属性往返校验只读、分栏符 `w:br w:type="column"` 与 `w:br/@w:clear` 只读保护、`save` 拒绝只读文档）、`ooxml-parser.ts` / `ooxml-serializer.ts`（`registerBlockSource` / `getOriginalBlockElement`、高亮色映射回 `ST_HighlightColor`）、`style.ts`（`HIGHLIGHT_COLOR_NAMES`）、`cell.ts` / `workbook.ts` / `csv-service.ts`（`rawSource`、源字段与行尾边界、引号外分隔符识别、追加行非末记录强制 EOL、单 Sheet 序列化强校验、单次遍历行索引、行列增删同步 `csvSource` 并保留文件尾换行偏好）、`spreadsheet-view.ts`（`applyEditedValue` 无损编辑三入口、按文件重算 `readOnly`、ephemeral subpath 交接、CSV 隐藏 `+` 并拦截多 Sheet 写盘、XLSX 通过 `src/formula/` 管理 HyperFormula 会话、共享公式、数组区域保护和安全结构编辑、CSV 结构编辑走 `csv-service` 源同步）、`spreadsheet-tabs.ts`（`allowAddSheet` 选项隐藏新增按钮）。
- 会话与计算：`pdf-view.ts`（外部同步与保存共用 `saveQueue`/`editRevision`、冲突保留本地并阻断 `requestSave`/自动保存/失焦保存写盘、序列化后按 TFile 串行复核磁盘字节并写入，成功写盘始终更新基线，冲突授权绑定文档与磁盘快照，关闭未解决冲突时保存同目录恢复副本，接管外部版本清除撤销历史、冲突弹窗提供覆盖/另存副本/保留磁盘三种显式处置、`modify` 事件按实际写入字节判重替代 2.5s 时间窗、`vault.offref` 退订、重载串行绑定会话）、`pdf-document-adapter.ts`（`getPersistedBytes` / `recordPersistedBytes` 读写磁盘基线且不清除新编辑）、`formula-engine.ts`（XLSX 由宿主适配器求值，CSV 及显示格式保留原路径）、`spreadsheet-grid.ts` / `spreadsheet-history.ts` / `spreadsheet-tabs.ts`（公式交互、增量同步及工作表增删）。
