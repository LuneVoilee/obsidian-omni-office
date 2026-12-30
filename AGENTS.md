# AGENTS.md — Office Any Viewer（合并二次开发仓库）

本仓库把两个上游 Obsidian 插件合并为一个可本地持续二次开发的插件：

- Any Viewer（MIT）→ `vendor/any-viewer`（remote `upstream-any-viewer`，branch `main`）
- Office Suite（GPL-3.0-or-later）→ `vendor/office-suite`（remote `upstream-office-suite`，branch `main`）

## 核心铁律：不要直接手改 vendor/

1. `vendor/` 只通过 `git subtree` 或 `scripts/upstream.mjs` 更新，保持与上游逐字节一致，让后续合并几乎零冲突。
2. 二开功能写根目录 `src/`；要调整上游行为，在 `src/main.ts` 里通过包装/覆盖子插件实例的方法实现（参考当前对 `applyFormatToggles`、`registerExtensions`、`loadData/saveData` 的包装方式）。
3. 上游子插件生命周期必须用 `loadSubPlugin()`（先 `sub.load()` 再 `await` 被记忆化的 `onload()` Promise），卸载必须调用 `sub.unload()`（先 `onunload` 后 disposer）。卸载末尾必须显式恢复原生 `pdf -> "pdf"`（因为 disposer 在 `onunload` 之后才执行）。
4. 所有扩展名映射的唯一写入方是宿主的 `syncExtensions()`（纯逻辑计算在 `src/core/routing.ts`）；不要在子插件里直接各自 `registerExtensions`。

## 交付前必跑门禁

```bash
npm run typecheck   # 覆盖 src 与两个 vendor/*/src
npm run lint        # eslint .（宿主代码跑 obsidianmd recommended）
npm test            # 宿主测试（tests/，测真实构建产物）+ 两个上游 Node 测试
npm run build       # 产出 main.js + exceljs.js + pptx.js + docx-md.js + 合并 styles.css
node scripts/preflight.mjs --skip-git-clean
```

改完 `vendor/` 子树同步后，先确认换行符为 LF（仓库 `.gitattributes` 强制 `eol=lf`，上游正则按 LF 匹配）。

## 懒加载 chunk 约束

- `exceljs.js` / `pptx.js` / `docx-md.js` 必须和 `main.js` 放在同一插件目录；宿主传给子插件的 `manifest.dir` 必须保持宿主插件的真实目录（只改子 manifest 的 `id`/`name` 用于设置页 ID 与命令前缀隔离）。
- 修改 esbuild 构建时不要全局把 `stream` alias 到空 stub（`src` 里的 SheetJS 在桌面端要用真实 Node `stream`）。

## 许可证

合并作品整体按 `GPL-3.0-or-later` 分发；保留 Any Viewer 的 MIT 版权声明与上游来源说明。面向用户的文案遵守仓库既有中英双语 README 同步更新要求。
