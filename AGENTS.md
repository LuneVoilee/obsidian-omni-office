# AGENTS.md — OmniOffice（单引擎二次开发仓库）

本仓库是单一 Obsidian 插件 **OmniOffice**（id `omni-office`，v1.0.0 起）：

- 唯一底层引擎：Office Suite（GPL-3.0-or-later）→ `vendor/office-suite`（remote `upstream-office-suite`，branch `main`）。
- `.docx/.xlsx/.csv/.tsv/.pptx/.pdf` 的标签页编辑与 `![[...]]` 只读内嵌全部共用该引擎。Any Viewer 已移除（MIT 版权声明保留在 `THIRD_PARTY_NOTICES.md`）。
- 宿主代码在 `src/`：`main.ts`（插件入口 + `HostBridge`）、`settings.ts`（`format: 2` 配置与迁移）、`settings-tab.ts`（单一设置页）、`core/`（扩展名所有权 `extensions.ts`、外观 `appearance.ts`、打开 `open.ts`）、`embed/`（`controller.ts` 生命周期、`renderers/` 四类只读渲染器、`fragment.ts`）、`pdf/cmaps.ts`（离线 CMap）、`host.css`（`--omni-*` Token / 皮肤 / 表格层 / Style Settings）。

## 核心铁律

1. **不要直接手改 `vendor/`**。只通过 `git subtree` 或 `scripts/upstream.mjs` 更新；已记录的宿主适配只包括：Host 注入的 PDF document options（离线 CMap）、公式引擎显式 workbook 上下文、DOCX 图片视图/表格网格/PPTX 放映的监听泄漏修复、`pdf-view.ts` 不再硬编码 `"office-suite"`。
2. 二开功能写 `src/`；调整上游行为优先用宿主包装：`src/views.ts` 的四个视图子类 + `src/main.ts` 的 `HostBridge`（实现 `OfficeHost`）。
3. **硬红线**：`main.js` 与 `package.json` 生产依赖不得出现 `docx-preview`、`exceljs`、`xlsx`/`SheetJS`、`pptx-preview`、`mammoth`、`turndown`；不得新增第二个渲染器或恢复 Any Viewer。
4. **单一写入方**：扩展名映射只由 `ExtensionOwnership`（`src/core/extensions.ts`）写入；皮肤只通过 `--omni-*` + `data-omni-*` 生效，绝不在皮肤路径改写 `.xlsx` XML 样式。
5. 命令统一 `OmniOffice:` 前缀，设置只保留 `OmniOfficeSettingTab` 一个标签页。

## 交付前必跑门禁

```bash
npm run typecheck   # 覆盖 src 与 vendor/office-suite/src
npm run lint        # eslint .（宿主代码跑 obsidianmd recommended）
npm test            # tests/*.test.mjs（测真实构建产物与 esbuild 源码包）
npm run build       # 产出 main.js + 合并 styles.css（无 lazy chunks）
node scripts/preflight.mjs --skip-git-clean
```

改完 `vendor/` 子树同步后，先确认换行符为 LF（仓库 `.gitattributes` 强制 `eol=lf`，上游正则按 LF 匹配）。`src/host.css` 不允许 `!important`；`tests/audit.test.mjs` 会扫描产物纯度、Token 数量、监听配对与遗留插件标识。

## 构建约束

- 运行时仅 3 个文件：`main.js`、`manifest.json`、`styles.css`（已无 `exceljs.js` / `pptx.js` / `docx-md.js`）。
- `buildStyles()` 只拼接 `vendor/office-suite/styles.css` 与 `src/host.css`；修改构建时不要全局把 `stream` alias 到空 stub（桌面端需要真实 Node `stream`）。

## 许可证

整体按 `GPL-3.0-or-later` 分发；`LICENSE` 保留 Office Suite 的 GPL 全文，`THIRD_PARTY_NOTICES.md` 保留 Office Suite 署名、Any Viewer（MIT）历史版权声明、PDF.js/Adobe CMap 与打包 JS 库清单。面向用户的文案遵守仓库既有中英双语 README 同步更新要求。
