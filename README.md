# Omni Office

**English** | [简体中文](README.zh-CN.md)

**One plugin, one Office engine, one skin system.** Omni Office (`omni-office`)
opens and edits Word, Excel, PowerPoint, CSV/TSV and PDF files directly in
Obsidian, previews them read-only inside notes with `![[file#fragment|size]]`,
and lets every surface share the same CSS-token skin layer. There is no second
renderer: tab editors and inline embeds are both built on the bundled
[Office Suite](https://github.com/VishalRashmika/office-suite) stack.

## Screenshots

![Omni Office single-engine architecture schematic](docs/screenshots/architecture.svg)

*Architecture schematic (not a UI screenshot): tab editors and read-only inline
embeds share the single Office Suite engine and the unified `--omni-*` skin
layer. A checklist for capturing real UI screenshots from your build lives in
[docs/screenshots/CAPTURE.md](docs/screenshots/CAPTURE.md).*

## Features

- **Single engine for every Office format** — `.docx`, `.xlsx`, `.csv`, `.tsv`,
  `.pptx` and `.pdf` tabs use the Office Suite editors (WYSIWYG Word, formula
  spreadsheet grid, slide editor / slideshow / notes, PDF annotations and color
  schemes). Editing and embeds share parsers, formula evaluation and document
  models, so the same file never renders through two different pipelines.
- **Read-only inline embeds** — write `![[report.docx#page=2|300]]` and the note
  shows that page inside a lightweight read-only frame without leaving reading
  or live preview mode. Embeds are lazy (rendered when scrolled near), bounded
  (at most 2 concurrent renders), cancellable (stale results never touch the
  DOM), and fully disposed when the note closes. A takeover budget makes the
  plugin yield instead of fighting another embed plugin.
- **Fragment-aware embeds** — pages (`#page=2`, `#page=2~5`, `#2~`), spreadsheet
  sheets and ranges (`#Budget`, `#Budget!A1:D10`, `#5:20`), DOCX headings
  (`#Introduction`), and slide/page ranges for `.pptx` (`#slide=3` or `#page=3`)
  and `.pdf`; sizes accept `|300`, `|x200`, `|300x200` or CSS declarations such
  as `|width:50%`.
- **Unified skin system** — select `office-native`, `obsidian-native` or
  `compact-flat` independently for tab editors and for inline embeds; switch
  paper between `light`, `dark` and `sepia`; restyle tables with
  `spreadsheet` / `horizontal` / `minimal` grid styles, zebra stripes, density,
  corner radius and a `preserve` / `theme` cell-color override. Skins are pure
  CSS (`--omni-*` tokens + `data-omni-*` attributes) and **never rewrite
  `.xlsx` XML styles**.
- **Style Settings friendly** — the bundled `/* @settings */` block (id
  `omni-office`) exposes accent, surfaces, borders, table palette, radii, cell
  padding and table font size to the Style Settings plugin. Values are written
  to external `--omni-ss-*` variables that take precedence in every paper mode
  and skin.
- **Offline-first PDF CJK** — the Adobe CMap tables needed by common
  Chinese/Japanese/Korean encodings (including the Adobe-GB1/CNS/Japan/Korea
  CID→Unicode maps) are embedded in the bundle, so those PDFs render with no
  network. The configurable CMap URL is only a fallback for uncommon encodings;
  if it fails the view retries without CMaps and shows a one-time notice instead
  of a blank page. Leave the URL empty or set it to `off` to disable fallback
  requests entirely and run strictly offline.
- **Safe PDF ownership** — Omni Office owns the `.pdf` extension by default and
  restores Obsidian's native `pdf` view when you turn the toggle off, when the
  extension is claimed by someone else, or when the plugin unloads. Turning
  ownership or the PDF embed preview off also hands already-claimed PDF embeds
  back to Obsidian's native embed.
- **Settings menu** — one **Omni Office** tab with six categories
  (General & Language, Appearance & Skins, Inline Embeds, Formats & PDF,
  Presentation, Spreadsheet shortcuts) replaces the old multi-tab setup. Existing v0.1 `data.json`
  files migrate automatically.

## Installation

### Option A: Community plugins (recommended for users)

1. Open **Settings → Community plugins → Browse**.
2. Search for **Omni Office** and install it.
3. Enable **Omni Office** in **Settings → Community plugins**.

### Option B: Manual installation from release files

Download the release assets and place these three files together in your
vault's plugin folder `.obsidian/plugins/omni-office/` (on Windows:
`.obsidian\plugins\omni-office\`):

- `main.js`
- `manifest.json`
- `styles.css`

Enable **Omni Office** under **Settings → Community plugins**. If a file type is already claimed, disable that format in the conflicting plugin and reload Obsidian.

### Option C: Build from source (development)

```bash
npm install
npm run build
npm run deploy        # copies main.js, manifest.json, styles.css into your vault
```

`npm run build` also writes `.build-metafile.json`; run `npm run licenses` to
regenerate `THIRD_PARTY_LICENSES.md` from it.

`npm run deploy` targets the vault configured in `scripts/deploy.mjs`
(`D:/UnityProjects/MoeStudio/Assets/策划库`). Override it or skip config edits:

```bash
node scripts/deploy.mjs --vault "D:/path/to/your/Vault"
node scripts/deploy.mjs --no-config
```

The deploy script copies the three runtime files, backs up
`community-plugins.json`, and enables `omni-office` (disabling legacy ids
`any-viewer`, `office-suite` and `office-any-viewer` without deleting their
folders). Reload Obsidian via **"Reload app without saving"** afterwards.

### Upgrading from 0.1.x

Keep `data.json` for automatic migration. You can remove `exceljs.js`, `pptx.js` and `docx-md.js` from the Omni Office plugin folder. Disable standalone Any Viewer or Office Suite installations that handle the same formats.

## Usage

### Default opening behavior

Double-clicking a supported file (or using the **Omni Office: Open current file
in Omni Office** command, or the file-explorer context menu **Open in
Omni Office**) opens it in a tab:

| Extension | View type | Capabilities |
| --- | --- | --- |
| `.docx` | `docx-editor-view` | WYSIWYG editing, formatting toolbar, tables, images |
| `.xlsx`, `.csv`, `.tsv` | `spreadsheet-editor-view` | Formula grid, merged cells, cell styles, CSV/TSV round-trip |
| `.pptx` | `pptx-view` | Slide editing, slideshow, speaker notes, thumbnails, Markdown export |
| `.pdf` | `pdf-editor-view` | pdf.js rendering, annotations, color schemes/tags, page rotation |

If the `.pdf` toggle is off (or another plugin owns the extension), `.pdf` files
stay in Obsidian's native reader. Formats outside this list (`.html`, `.txt`,
`.pages`, `.key`, `.numbers`, etc.) are not handled by Omni Office.

### Inline embeds and fragments

All six formats can be embedded read-only in any note:

```markdown
![[项目需求说明书.docx#page=2|300]]
![[项目需求说明书.docx#page=2~5]]
![[项目需求说明书.docx#Introduction]]
![[市场预算.xlsx#预算总览!A1:D10|400]]
![[市场预算.xlsx#5:20]]
![[发布计划.pptx#3|x200]]
![[发布计划.pptx#slide=3|x200]]
![[附件.pdf#page=1|width:50%]]
```

Rules:

- Fragments go **before** the `|alias` (`|300#page=2` is not parsed); ranges use
  `~` (a `-` is also accepted), and a trailing `~` means "to the end".
- Sizes accept `300` (width), `x200` (height), `300x200`, or CSS declarations
  (`width:50%`, `min-width:300px`, `max-height:400px`).
- Hover over a spreadsheet or focus its controls to switch sheets or open the current range in the editor. **⋯** offers external opening, appearance, filename and row/column headings. The last two switches apply to this preview. Explicit workbook colors stay visible in previews.
- The spreadsheet editor follows Obsidian by default. Use **⋮** beside the save indicator to choose a paper color. Narrow panes move tools into **⋯**. Use **≡** to search sheets, right-click a tab to delete it, or right-click a row or column heading to insert or delete.
- For other formats the embed header shows the file icon, name, a fragment badge and buttons to
  open the file in a tab or externally; the header can be hidden in settings.
- Sheet embeds are capped (default 100 rows × 30 columns); larger ranges show a
  hint with an **Open in tab** button instead of rendering everything. Ranges
  that point past the data clamp to the last used row/column; a missing sheet
  name shows a notice and falls back to the active sheet.
- `.pptx` fragments accept `#slide=N` (the syntax emitted by PPTX copy-deep-link
  and Markdown export) as well as `#page=N` / `#N`.
- Embeds respect each format's toggle in **Settings → Omni Office → Inline
  Embeds**; a disabled DOCX/sheet/PPTX embed falls back to a compact file card,
  while PDF embeds stay with Obsidian's native embed (or restore it when the
  toggle/ownership is turned off).

### Settings

Open **Settings → Omni Office** and select a category to view its settings. Use the back arrow to return to the menu.

1. **General & Language** — interface language (`auto` / 中文 / English).
2. **Appearance & Skins** — tab skin, embed skin, default paper, and table
   style (style, stripes, density, radius, cell-color override).
3. **Inline Embeds** — per-format embed toggles (DOCX, sheets, PPTX, PDF),
   header visibility, max height, and read-only row/column caps.
4. **File ownership & PDF** — PDF tab ownership toggle, PDF auto-save, default PDF
   color-scheme profile, and the fallback CMap URL.
5. **Presentation** — PPTX default view mode, transitions, speed and slide
   badge display.
6. **Spreadsheet shortcuts** — click a binding and press the new keys. Use × to disable it or the reset arrow to restore the default. Ctrl also accepts Cmd on macOS.

In an XLSX, CSV or TSV tab, hold Ctrl over the grid and scroll up to zoom in or down to zoom out. Zoom changes by 10 percentage points from 10% to 400%. Click the percentage at the bottom to reset to 100%. Each sheet remembers its zoom while the file is open. Zoom never changes the file.

| Grid shortcut | Action |
| --- | --- |
| Ctrl+F | Find values or formulas in this sheet. Use Enter / Shift+Enter to cycle through matches and Esc to return to the grid. |
| Ctrl+G or F5 | Type a cell address and press Enter to go there. |
| Shift+Space / Ctrl+Space | Select entire rows / columns. |
| Home / Ctrl+Home / Ctrl+End | Go to the first column / A1 / bottom right of the used range. Add Shift to extend the selection. |
| PageUp / PageDown | Move up / down a page. Add Shift to extend the selection. |
| Ctrl+PageUp / Ctrl+PageDown | Switch to the previous / next sheet. |
| Ctrl+S | Save the workbook. |

Drag across cells to follow the selection outline and highlighted headers. Click or drag row numbers or column letters to select entire rows or columns. Ctrl+Arrow moves to the edge of contiguous data. Across a gap it finds the next populated cell, or the sheet boundary if none remains. Ctrl+Shift+Arrow extends from the same anchor using those stops.

Active editors and live embeds update immediately when settings change — skin
and paper tokens, embed height/row/column caps, per-format embed toggles, CMap
options (existing PDF viewers reload), and PPTX presentation defaults — no
Obsidian restart is needed.

### Commands

All commands are prefixed `Omni Office:`:

- `Omni Office: Open current file in Omni Office`
- `Omni Office: PPTX: Start fullscreen slideshow` / `Next slide` / `Previous slide`
  / `Toggle speaker notes` / `Toggle slide thumbnails` / `Export presentation to
  Markdown` / `Copy deep link to current slide`
- `Omni Office: PDF: Export annotations to Markdown` / `Customize color scheme &
  tags` / `Copy Obsidian deep link to current page` / `Save changes` / `Rotate
  current page 90° clockwise`

### Upstream sync

Office Suite is the only engine subtree. The host imports source from `vendor/office-suite/src` and combines the engine and host styles. The standalone engine bundle stays out of the plugin build. See the [local patch inventory](docs/upstream.md) before syncing. In a fresh clone, add the upstream remote once with `git remote add upstream-office-suite https://github.com/VishalRashmika/office-suite.git` (branch `main`).

```bash
npm run upstream:status                         # see new upstream commits
node scripts/upstream.mjs pull                  # merge all new upstream commits
node scripts/upstream.mjs pick <commit-sha>   # cherry-pick one fix
npm run verify && npm run build
```

Keep `vendor/` read-only: host features live in `src/`, and upstream behavior is
adapted through the host wrappers (`HostBridge`, view subclasses) rather than by
editing vendor files.

## Limitations, privacy & license

- **Desktop only** (`isDesktopOnly: true`, minimum app version `1.13.0`): the
  editors rely on desktop ProseMirror/DOM and Node capabilities.
- **XLSX formulas.** Double-click a cell or press F2 to edit the original formula, even when the result is `#NAME?`. The cell and formula bar share a draft. Suggestions follow the focused editor. Type `=` or click **fx** to search functions and workbook or sheet names. After `=`, an operator or `(`, click a cell or drag a range on any sheet. Click again to replace it, Shift-click to extend it or Ctrl/Cmd-click to add another argument. Enter can close trailing parentheses after a pick. F4 cycles absolute references. Enter commits and Esc returns to the original cell. A small corner marker indicates an imported Excel result that may be stale. Select it to see the cache note. Editing the formula replaces its cached result.
- **Editing safely.** Regular shared formulas are editable. Protected array ranges can be selected and copied. Row, column and sheet changes are checked before they run. Complex references and objects may prevent a change. Renaming sheets remains disabled. CSV/TSV files stay single-sheet. DOCX files with column breaks open read-only.
- **Browser tests.** After building, run `npm run test:browser` with a local Chromium browser. Set `CHROME_PATH` if needed. This uses the spreadsheet UI with a simulated Obsidian host.
- **Spreadsheet save errors.** If a file is busy (`EBUSY`), close that workbook in WPS or Excel or wait for sync to finish, then click **Unsaved · Retry** in the spreadsheet toolbar. The notice gives separate guidance for permission, storage and file conflict errors.
- **Reloading spreadsheets.** When saving detects an external change to XLSX, CSV or TSV, choose **Reload and restore edits**. Omni Office keeps your edits in memory, loads the disk version, merges non-overlapping edits and resumes autosaving without creating a copy. For overlapping edits, choose which version to keep. **Later** leaves the tab open. Click the retry button to return to the dialog. If the layout is incompatible or loading fails, the tab retains your edits.
- **Saving Office files.** DOCX, XLSX, PPTX, CSV and TSV tabs check the disk version before writing. If another tab or application saved changes first, Omni Office leaves that version intact. Closing or switching files retries the save and writes any remaining edits to `name.recovery-<timestamp>.ext` alongside the original. Compare the two files manually. If recovery also fails, keep the app open, restore write access and retry.
- **Spreadsheet controls.** In XLSX, press Enter or Tab to accept the highlighted suggestion. A crosshair shows when you can drag to insert a range. Drag a row or column divider to preview its size between two dashed lines. Release to apply or press Esc to cancel.
- **Large sheets.** The grid renders a window of rows and columns. Increase the row height to see clipped text. Copy, paste and formatting operations support up to 250,000 cells at a time. Undo stores up to 50 changes per stack with a memory limit. An oversized structural edit can reset undo history. CSV and TSV preserve the text data only, including when you adjust decimal places for display.
- **Live embeds.** Changing a file refreshes its matching previews. PDF embeds use Omni Office only while it holds the PDF extension in the live registry.
- **PDF conflicts**. Before writing, the editor checks the file for external changes.
  If it detects a change, saving pauses until you overwrite the disk version or
  keep it and discard your edits. You can also save a separate copy. Closing or
  switching files with unresolved edits saves a `name (local copy).pdf` beside
  the original, adding a number if needed. If recovery fails, the editor warns
  you. Keep the app open and retry after restoring write access or freeing space.
- **Network:** document files are read locally and never uploaded. The only
  network access is the optional fallback CMap fetch for uncommon PDF CJK
  encodings, and only when the embedded tables do not cover an encoding and the
  user-configured `pdfCmapUrl` (default
  `https://unpkg.com/pdfjs-dist@3.11.174/cmaps/`) is reachable. Set the URL to
  an internal mirror, or leave it empty / set `off` for strict offline mode (no
  fallback request is made; only bundled tables are used).
- **Deep links with fragments:** `[[file.docx#page=2]]`,
  `[[deck.pptx#slide=3]]` or `[[sheet.xlsx#Budget!A1:C5]]` opens the file in its
  assigned tab view (an existing tab for the same file is reused) and jumps to
  the fragment; native PDFs receive `#page=N` through the ephemeral subpath.
  Fragments work for both inline embeds and tab views; PDF/PPTX links copied
  from Omni Office point to the current page/slide.
- **Data storage & migration:** settings live in
  `<vault>/.obsidian/plugins/omni-office/data.json` (`format: 2`). On first
  launch, an existing v0.1 `data.json` (including `routing`, `anyViewer`,
  `officeSuite` sections) is migrated and sanitized values are written back,
  with a `legacySnapshot` of the original envelope preserved (and kept intact
  across subsequent launches and saves). No accounts or
  credentials are used.
- **Testing & quality gates:**
  - `npm run typecheck` — TypeScript check for `src/` and `vendor/office-suite/src/`.
  - `npm run lint` — `eslint .` with `obsidianmd.configs.recommended` on host code.
  - `npm test` — Node test suite against the real built `main.js`, covering
    fragment parsing and deep links, embed lifecycle/concurrency/removal,
    OOXML/CSV round-trip fidelity and read-only guards, save-queue races,
    formula/date semantics, cross-sheet formulas, lifecycle/unload, legacy
    migration, extension conflicts, and bundle/CSS/license audits.
  - `npm run build` — production `main.js` and merged `styles.css`.
  - `npm run preflight` — community-review preflight gate
    (`scripts/preflight.mjs`); pass `--skip-git-clean` before committing a
    version bump.
- **License:** **GPL-3.0-only** (full text in `LICENSE`). The combined build includes
  HyperFormula 3.5.0 (GPL-3.0-only) and Office Suite (GPL-3.0-or-later). See `THIRD_PARTY_NOTICES.md` for the Office Suite attribution, the
  retained Any Viewer (MIT) notice from pre-1.0 releases, PDF.js / Adobe CMap
  licenses, and bundled JavaScript libraries. `THIRD_PARTY_LICENSES.md`
  (generated by `npm run licenses` from the build metafile) carries the complete
  license texts and is attached to every GitHub Release. When sharing builds,
  publish the complete corresponding source (this repository including
  `vendor/office-suite/`).
