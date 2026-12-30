# Omni Office

**English** | [简体中文](README.zh-CN.md)

**Inline preview with `![[...]]` fragments and full native Office editing in one plugin.** Omni Office merges [Any Viewer](https://github.com/tingke/obsidian-any-viewer) (inline embeds, reader view, HTML/iWork/text preview, docx→Markdown) and [Office Suite](https://github.com/VishalRashmika/office-suite) (WYSIWYG Word editor, spreadsheet formula grid, PowerPoint slideshow & notes, PDF annotations & color schemes) into a single plugin with unified file-type routing and synchronized upstream subtrees.

## Screenshots

![Mixed inline embeds of PPTX, XLSX and DOCX inside a note](docs/screenshots/any-viewer-mixed-embeds.png)

*Inline mixed embeds (PPTX fragment `#第3页`, XLSX sheet `预算总览`, DOCX page) — real screenshot from upstream Any Viewer promo assets; the embed pipeline and syntax are shipped unchanged in Omni Office. Capture checklist for build-fresh screenshots: [docs/screenshots/CAPTURE.md](docs/screenshots/CAPTURE.md).*

![Host and subtree routing architecture schematic](docs/screenshots/routing-architecture.svg)

*Schematic illustration (not a UI screenshot) of the host plugin and the two unmodified upstream subtrees.*

## Features

- **Inline preview plus WYSIWYG editing** — `![[file.docx#page=2|300]]` embeds always render through Any Viewer's preview engine, while double-clicking files in the explorer opens Office Suite editors by default.
- **Unified file-type routing** — Choose per format (`docx`, `xlsx`, `csv`, `tsv`, `pptx`, `pdf`) between Office Suite, Any Viewer reader, or (for PDF) the native reader. Changes apply live without restarting.
- **Anytime cross-open, without losing edits** — Right-click menu entries and command-palette commands open the active file in the other view in a fresh tab, never unloading a dirty editor buffer in place.
- **Reader ergonomics on top of editors** — Any Viewer's reader view brings thumbnail/outline sidebars, pagination, zoom, in-document search, reading-position memory, and fragment navigation alongside Office Suite's editors.
- **Formats Office Suite doesn't cover** — HTML (`.html`, `.htm`, `.shtml`, `.xht`, `.xhtml`), plain text (`.txt`), legacy Excel (`.xls`) and Apple iWork (`.pages`, `.key`, `.numbers`, opt-in) go straight to Any Viewer.
- **Safe PDF handoff** — PDF defaults to Office Suite's annotation/color-scheme view and cleanly restores Obsidian's native `pdf` view when switched back or when the plugin unloads.
- **Isolated, race-free settings storage** — One `data.json` with separate `routing`, `anyViewer` and `officeSuite` sections and a serialized write queue so two upstream modules never overwrite each other.
- **Upstream-merge friendly layout** — Both upstream repositories are preserved as real git subtrees with full history and dedicated remotes; upstream code in `vendor/` is not patched by hand, so future updates merge cleanly.

## Installation

### Option A: Local build into your vault (recommended for development)

From this repository:

```bash
npm install
npm run deploy
```

`npm run deploy` builds and copies the plugin to the default vault configured in `scripts/deploy.mjs` (`D:/UnityProjects/MoeStudio/Assets/策划库`). Override the vault or skip config changes with:

```bash
node scripts/deploy.mjs --vault "D:/path/to/your/Vault"
node scripts/deploy.mjs --no-config
```

By default the deploy script:

1. Copies all six runtime files into `<vault>/.obsidian/plugins/omni-office/`.
2. Backs up `community-plugins.json` to `community-plugins.json.before-omni-office.bak`.
3. Removes `any-viewer`, `office-suite` and the old merged id `office-any-viewer` from the enabled list and adds `omni-office` — **legacy plugin folders are left on disk untouched**.

Then, in Obsidian (it caches the plugin list in memory while running): save your notes and run the command **"Reload app without saving"**, or restart Obsidian manually.

### Option B: Manual installation from release files

Download the release assets (or build them) and place all six files together in your vault's plugin folder `.obsidian/plugins/omni-office/` (on Windows: `.obsidian\plugins\omni-office\`):

- `main.js`
- `manifest.json`
- `styles.css`
- `exceljs.js` *(lazy chunk — styled Excel preview)*
- `pptx.js` *(lazy chunk — PPTX preview with charts)*
- `docx-md.js` *(lazy chunk — docx→Markdown conversion)*

Then open **Settings → Community plugins**, make sure standalone **Any Viewer** and **Office Suite** are disabled (they conflict over extension registrations), and enable **Omni Office**.

> **Important:** because three libraries load lazily from sibling files, `main.js`, `manifest.json`, `styles.css` alone are not the complete runtime set — always ship the three `.js` chunks too.

## Usage

### Default opening behavior

| Extension | Default on double-click | Alternative via context menu / commands |
| --- | --- | --- |
| `.docx` | Office Suite Word editor (`docx-editor-view`) | Any Viewer reader |
| `.xlsx`, `.csv`, `.tsv` | Office Suite spreadsheet editor (`spreadsheet-editor-view`) | Any Viewer reader |
| `.pptx` | Office Suite presentation view (`pptx-view`, slideshow, notes) | Any Viewer reader |
| `.pdf` | Office Suite PDF view (`pdf-editor-view`, annotations & schemes) | Obsidian native PDF reader |
| `.xls`, `.html` (and variants), `.txt` | Any Viewer (`any-viewer-file`) | — |
| `.pages`, `.key`, `.numbers` | Native/unclaimed (enable iWork in Any Viewer settings to claim) | Any Viewer reader via context menu |

- **Right-click any supported file** in the file explorer to see **"Open in Office Suite editor"** and/or **"Open in Any Viewer reader"**.
- **Command palette**: `Open current file in Office Suite editor` and `Open current file in Any Viewer reader` (Chinese locale shows bilingual names; assign hotkeys in Settings → Hotkeys). Both open in a new tab for data safety.

### Inline embeds and fragments

Inline embeds always use Any Viewer and respect Any Viewer's format toggles in the Any Viewer settings tab:

```markdown
![[项目需求说明书.docx#page=2|300]]      ! 尺寸 + 片段必须放在 `|` 之前
![[项目需求说明书.docx#page=2~5]]
![[市场预算.xlsx#预算总览!A1:D10|400]]
![[发布计划.pptx#page=3|320]]
![[活动页.html#hero]]
```

Syntax rule inherited from Any Viewer: write the fragment **before** `|` (`|300#page=2` is not valid syntax). See [vendor/any-viewer/README.md](vendor/any-viewer/README.md) for the full fragment grammar.

### Settings tabs

Three tabs appear in Obsidian Settings (all prefixed `Omni Office`):

1. **Omni Office** — per-extension default handler dropdowns. Indexed in settings search.
2. **Omni Office (Any Viewer)** — original Any Viewer settings (language auto/zh/en, attachment location, paste/drop interception, per-format toggles, embed height, HTML script permission). Note: turning a format off in Any Viewer settings also disables its inline embed; if Any Viewer is the chosen tab handler for that format, its extension claim is released too.
3. **Omni Office (Office Suite)** — original Office Suite settings (PDF color scheme templates, default PDF profile, per-file schemes).

### Upstream sync (selective merge)

Two git remotes are already configured in this repo:

- `upstream-any-viewer` → `https://github.com/tingke/obsidian-any-viewer.git` (subtree at `vendor/any-viewer`, branch `main`)
- `upstream-office-suite` → `https://github.com/VishalRashmika/office-suite.git` (subtree at `vendor/office-suite`, branch `main`)

Because non-squashed subtree merges preserve upstream commit objects in your history, both bulk merges and individual commit picks work:

```bash
# 1. See what is new upstream without merging anything
npm run upstream:status
# (or fetch offline-only status with: node scripts/upstream.mjs status --no-fetch)

# 2a. Merge ALL new commits of one upstream cleanly (run with a clean working tree)
node scripts/upstream.mjs pull any-viewer
node scripts/upstream.mjs pull office-suite

# 2b. Or merge ONLY a specific upstream commit (e.g. one bugfix you want)
node scripts/upstream.mjs pick any-viewer <commit-sha>
node scripts/upstream.mjs pick office-suite <commit-sha>

# 3. Verify and rebuild after any upstream merge/pick
npm run verify
npm run build
```

**Maintenance convention that keeps merges conflict-free:**

- Treat `vendor/` as **read-only** (managed by `git subtree` / `git apply --directory`). Put your二次开发 features in root `src/`, and adapt upstream behavior by extending/wrapping sub-plugin instances in `src/main.ts`.
- View type ids and upstream extension lists are guarded by `tests/core.test.mjs` — if an upstream rename breaks a constant, the test fails immediately and points you to the mapping to update.
- To push your merged fork to your own GitHub repository: create an empty repo on GitHub, then `git remote add origin <your-repo-url>` and `git push -u origin main` (the two `upstream-*` remotes stay separate for tracking).

## Limitations, privacy & license

- **Desktop only** (`isDesktopOnly: true`, minimum App version `1.13.0`). Office Suite editors rely on desktop ProseMirror/DOM and Node capabilities. Any Viewer standalone supports mobile, but the merged plugin is gated to desktop because Office Suite's editor views are registered alongside it. Any Viewer's declarative settings require App `1.13.0`+.
- **External network request in PDF view (inherited from Office Suite):** Office Suite's PDF viewer fetches CJK font maps (`cmaps`) from `https://unpkg.com/pdfjs-dist@3.11.174/cmaps/` at PDF load time. PDF text/layout data itself is read locally; no document content is uploaded. Inline previews and Office Suite document editors do not require a server backend.
- **Deep links with fragments:** Any Viewer's `[[file.docx#page=2]]` deep links open files via `leaf.openFile`, which respects the default extension owner. If `.docx` belongs to Office Suite, the file opens in the editor without applying `#page=N` locate mode (right-click → "Open in Any Viewer reader" or set `.docx` default to Any Viewer when using page deep-links frequently).
- **Data storage & migration:** Everything lives in `<vault>/.obsidian/plugins/omni-office/data.json` (namespaced sections `routing`, `anyViewer`, `officeSuite`). On first launch, if a section is absent, existing `data.json` files from the previous merged plugin folder `office-any-viewer` and from legacy `any-viewer` / `office-suite` folders are imported automatically (never overwriting data already saved in the new plugin). No credentials or network accounts are used.
- **Testing & quality gates:**
  - `npm run typecheck` — TypeScript check across `src/` and both upstream `src/` trees.
  - `npm run lint` — `obsidianmd.configs.recommended` + project TS rules on host code (`eslint .`).
  - `npm test` — host unit/integration/lazy-chunk tests against the real built bundles + both upstreams' Node test suites (browser Chrome E2E tests skip when Chrome is absent).
  - `npm run build` — production bundles (`main.js`, `exceljs.js`, `pptx.js`, `docx-md.js`, `styles.css`).
  - `npm run preflight` — community-review preflight gate (`scripts/preflight.mjs`). Pass `--skip-git-clean` before committing a version bump.
- **License: GPL-3.0-or-later.** Office Suite is licensed under `GPL-3.0-or-later`; combining it with Any Viewer (MIT, GPL-compatible) makes the combined work subject to GPL-3.0-or-later when distributed. Keep full source and copyright notices when sharing builds.
  - Office Suite — Copyright Vishal Rashmika, `vendor/office-suite/LICENSE` (copied to root `LICENSE`).
  - Any Viewer — Copyright (c) 2026 tingke, MIT License, `vendor/any-viewer/LICENSE`.
