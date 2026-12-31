# Changelog

## 1.4.1

- Documented the commit message convention in `AGENTS.md` and normalized historical commit messages; no runtime behavior changed.

## 1.4.0

- The spreadsheet editor grew a full formatting suite: a formatting panel with ten table styles and typography options, font and fill color split buttons with palettes and custom color pickers, border presets for the selection or whole sheet, and row header width and column header height controls.
- Added header filters, quick sort and multi-key sort, plus number format switching with a way back to General.
- Replaced the formula shortcut menu with a searchable function dialog grouped by category and showing common functions first; the insert function dialog opens on common functions with two-column category navigation.
- Unified context menus for cells, row and column headers and sheet tabs, and kept filter and sort ranges in sync after appending data.
- Refined the settings home with light/dark theme banners and responsive icon navigation, simplified appearance settings, and fixed the blank General settings page after switching languages.
- CSV and TSV files share the formula editor, with the option to save calculated results or save as a new XLSX workbook.

## 1.3.0

- CSV and TSV now share the XLSX formula editor and HyperFormula calculation engine. Existing fields that start with an equals sign open as text.
- Save results to the original text format after confirmation, or save a new XLSX workbook with live formulas, formatting and dimensions. Closing a paused edit creates an XLSX recovery copy.

## 1.2.2

- Updated the English and Chinese guides and light and dark artwork.

## 1.2.1

- Removed unused root dependencies, overrides, translations and styles. The build audit now checks that each direct runtime dependency contributes to the bundle.
- Shared column conversions across spreadsheet selection, formulas, embeds and links. Consolidated PDF profile validation and PDF/PPTX command registration.
- Generalized extension conflict notices. Kept migration for older settings and conflict handling for existing embeds.

## 1.2.0

- Opened the 1.2 development cycle with a version update.

## 1.1.0–1.1.13

- **1.1.13** grouped settings into six native submenus.
- **1.1.12** added live row and column resize previews and checked pointer interaction with formula suggestions and selections.
- **1.1.11** added Ctrl-wheel zoom and shortcuts for search, navigation, selection and switching sheets.
- **1.1.10** checked references from other sheets before deleting a worksheet.
- **1.1.9** aligned cell and range borders with the header accent.
- **1.1.8** synchronized selection outlines with headers and added row and column selection and shortcut settings.
- **1.1.7** refined sheet deletion checks for panes and improved delete button contrast.
- **1.1.6** simplified embed cards and the spreadsheet toolbar and preserved selected cell colors.
- **1.1.4–1.1.5** documented version classification and local commit conventions.
- **1.1.3** added reload and recovery for unsaved spreadsheet changes after conflicts.
- **1.1.2** added lockfile version checks.
- **1.1.1** explained spreadsheet save failures and offered retry.
- **1.1.0** integrated HyperFormula for XLSX, including formula editing, reference selection and guarded structural edits.

## 1.0.0 — 2026-12-30

Single-engine architecture, unified skin system, and read-only inline embeds.

### Architecture

- **One engine only**: all `.docx`, `.xlsx`, `.csv`, `.tsv`, `.pptx` and `.pdf`
  editing — and every `![[...]]` inline embed — now runs through the Office
  Suite stack. Any Viewer was removed together with its reader views, its lazy
  chunks (`exceljs.js`, `pptx.js`, `docx-md.js`), the `.html` / `.txt` /
  `.pages` / `.key` / `.numbers` formats, the non-Office fallback card, and the
  old dual-view routing (`src/core/routing.ts`).
- **Bundle purity**: `main.js` and production dependencies no longer contain
  `docx-preview`, `exceljs`, `xlsx`/SheetJS, `pptx-preview`, `mammoth` or
  `turndown`.
- **Lossless OOXML/CSV saving**: XLSX and DOCX are patched in place on the
  original package/XML (keeping `date1904`, defined names, hidden rows/columns
  and sheets, theme relationships, rich-text shared strings, cached formula
  types `t="str"`/`t="e"`, `cellStyleXfs`, `dxfs`, bookmarks/content controls
  where representable). Workbooks with sheet types or formulas the editor
  cannot safely rewrite, and DOCX files containing unsupported structures,
  open read-only instead of risking data loss. CSV/TSV keep delimiter, EOL and
  the raw text of unedited fields, and preserve precision-unsafe or
  identifier-like values (`000123`, 16+ digit integers) as strings.
- **Serialized saves**: every editor view queues writes per file, captures the
  target file and edit revision when a save starts, only clears dirty after a
  successful write of that revision, and flushes pending saves on unload/close.
  PDF previews (`getBytes()`) no longer mark annotations as saved before the
  write succeeds.
- **Formula engine**: explicit workbook context (no module singleton); 1900 and
  1904 date epochs; fractional serial `NOW()`/`TODAY()` values; whole-column /
  whole-row references (`A:A`, `1:1`); sparse bounded range evaluation; formula
  cached result types on save.
- **Core leak fixes**: DOCX input-rule singleton state, DOCX image-view document
  click listeners, DOCX table-menu and PPTX toolbar dropdown listeners, the
  Spreadsheet grid `window.onmouseup` overwrite and drag listeners, PPTX
  slideshow anonymous resize listener, and the hard-coded `office-suite` plugin
  lookup.

### Read-only inline embeds

- New `EmbedController` governs `![[file.docx|...]]`, `![[book.xlsx|...]]`,
  `![[deck.pptx|...]]` and `![[doc.pdf|...]]` in both reading and live preview:
  per-span claim markers resolved against the owning leaf/note, generation
  tokens for stale renders, a bounded concurrency queue (2), an
  `IntersectionObserver` lazy trigger, retryable unresolved links, a takeover
  budget that yields to other embed plugins after checking their markers, and
  full disposal — records, observers per document, vault/workspace events,
  PDF tasks and DOM — when nodes are removed (including ancestor-only removal),
  on layout/leaf changes, or on plugin unload.
- PDF embeds stay with Obsidian's native embed when Omni Office's PDF preview or
  PDF ownership is turned off, and already-claimed PDF embeds are released back
  to the native renderer.
- Size syntax `|300`, `|x200`, `|300x200` and `|width:50%`; fragment badges and
  open-in-tab / open-external actions. Sheet windows tighten to the occupied
  range, clamp out-of-range fragments, report the real used size in the cap
  hint, and show explicit notes for empty sheets or missing sheet names.
- Lightweight renderers: DOCX via `DOMSerializer`, sheet grids capped at
  100 × 30 cells with an "open in tab" hint, PPTX single-slide rendering, and
  single-page PDF rendering (DPR capped at 2) with serialized renders,
  latest-wins request sequencing, loading-task ownership/destruction and
  strict `renderTask.cancel()` → `page.cleanup()` → `pdfDoc.destroy()`
  teardown.
- **Offline PDF CJK**: the Adobe CMap tables needed by common CJK encodings
  (including Adobe-GB1/GB1-UCS2, CNS, Japan, Korea CID→Unicode maps) are
  embedded, so CJK PDFs render without network on both PDF.js 3.x and the
  Worker-based 5.x shipped with current Obsidian. The configurable CMap URL is
  only a fallback for uncommon encodings; a failed fetch retries without CMaps
  and shows a one-time notice. Empty URL or `off` disables fallback requests
  entirely (strict offline).

### Skins, tokens and tables

- New `--omni-*` token layer plus `data-omni-*` state attributes: three skins
  (`office-native`, `obsidian-native`, `compact-flat`) selectable independently
  for tabs and embeds, three paper modes (`light`, `dark`, `sepia`), and a
  table layer with `spreadsheet` / `horizontal` / `minimal` styles, stripes,
  density, corner radius and a `preserve` / `theme` cell-color override.
- Precedence is explicit: paper tokens override skin tokens, and Style Settings
  writes external `--omni-ss-*` variables consumed by every `--omni-*` default
  (`var(--omni-ss-*, …)`), so user overrides stay effective in all paper modes
  and skins. Host selectors use same-element compounds matching the actual
  `data-omni-surface` / theme-class DOM.
- Cell fills and font colors are emitted as `--omni-cell-fill` /
  `--omni-cell-color` with `data-has-fill` / `data-has-color`; the underlying
  `.xlsx` XML styles are never rewritten by skin choices. Source borders travel
  as `--omni-cell-border-*` variables, are consumed by the `spreadsheet` grid
  style, and are simplified explicitly by `horizontal`/`minimal`. Selection
  styling wins over stripes/hover/theme blending, and a persistent hint beside
  the Fill control states when theme blending hides source colors.
- Embed row heights/column widths are CSS custom properties scaled by density;
  the PDF editor's page frame and reader theme follow the host paper setting;
  PPTX selection outlines use `--omni-accent`.
- Host stylesheet carries no `!important` overrides.

### Settings, commands and ownership

- Single settings tab **Omni Office** with five groups: General & Language,
  Appearance & Skins, Inline Embeds, Formats & PDF, Presentation.
- Settings changes apply to already-open content: skin/paper tokens refresh live,
  embed height and row/column caps re-render live embeds, per-format embed
  toggles refresh records, CMap changes reload open PDF viewers, and PPTX view
  mode / transition / speed / slide-number badge are consumed by the PPTX view,
  stage and slideshow.
- One extension owner (`ExtensionOwnership`) uses Obsidian's real registry
  contract (`getTypeByExtension` / `registerExtensions`), records the original
  mapping, only releases mappings it still owns, and restores Obsidian's native
  `pdf` view at unload.
- All 13 commands use the `Omni Office:` prefix; legacy command ids and names
  removed.
- Deep links: tab opening reuses an existing leaf for the same file, hands the
  fragment to the view once ready via `applyFragment()` / ephemeral state
  (`#page=N`, `#slide=N`, DOCX headings, sheet ranges) instead of persisting a
  `subpath` that `FileView.setState()` ignores, handles `eState.subpath`, and
  native PDFs receive `#page=N` via `eState`. PPTX copy-link/Markdown export
  syntax `#slide=N` is parsed by both embeds and tab opening.
- Legacy v0.1 `data.json` envelopes migrate into the new `format: 2` settings
  shape (language, table stripes, PDF ownership, Office Suite PDF/PPTX prefs),
  invalid values fall back to defaults, and migrated/sanitized settings are
  persisted on first launch with a `legacySnapshot` preserved.

### Security and release engineering

- PPTX hyperlinks resolve `r:id` through slide relationships, only allow
  `http:`/`https:`/`mailto:` URLs, and render other actions (`ppaction://`,
  `javascript:`, `file:`, …) as plain text; Markdown export applies the same
  allow-list.
- Release workflow triggers on and validates the bare `X.Y.Z` tag against
  `manifest.version` (Obsidian's community directory requirement),
  checks `versions.json[version] === minAppVersion`, verifies the default
  branch HEAD carries the same manifest version, runs preflight with `--tag`,
  and publishes `THIRD_PARTY_NOTICES.md`, `THIRD_PARTY_LICENSES.md` and
  `LICENSE` alongside the three runtime files.
- `npm run build` records `.build-metafile.json`; `npm run licenses` generates
  `THIRD_PARTY_LICENSES.md` with complete license texts for all 18 bundled
  packages plus the embedded Adobe CMap resources. Upstream tags live in an
  isolated `refs/remotes/upstream-office-suite/tags/*` namespace.

### Second-audit remediation

- Fixed the release tag rule across the workflow, preflight and tests so only
  bare `X.Y.Z` matching `manifest.version` is accepted; `vX.Y.Z` is rejected.
- XLSX: newly created sheets register their editable worksheet DOM so
  subsequent saves persist edits and renames; missing worksheet parts fail the
  save instead of being silently skipped; saving rewrites only dirty cells and
  imports untouched rows/cells verbatim (inline rich text, static error cells,
  styles and formulas stay intact).
- DOCX: untouched paragraphs/tables reuse their original XML via
  `blockSources`; unsupported paragraph, run and table properties that cannot
  round-trip open read-only instead of being silently stripped; `w:highlight`
  writes the named OOXML enum value.
- CSV/TSV: formula bar, cell edit and paste all use lossless value parsing and
  keep the exact user-entered text; delimiter detection ignores quoted
  separators and serializing preserves original field boundaries, empty fields,
  empty lines and `\r` / `\n` / `\r\n` endings.
- PDF: external sync shares the save queue and edit revision, keeps local
  unsaved annotations on conflict, re-checks the file/session after async reads,
  and unsubscribes via `vault.offref`; embed loading tasks register their
  disposer before starting so closing an unfinished embed destroys it at once.
- Deep links hand fragments to DOCX/PDF/PPTX/spreadsheet views via
  `applyFragment()` or ephemeral subpaths; native PDF embeds are restored by
  re-rendering the reading view or refreshing Live Preview; closed popout
  observers are pruned; default `--omni-*` tokens evaluate on the Office
  container so Style Settings overrides work in the light skin; spreadsheet
  `readOnly` is recomputed on every file load; large formula ranges keep their
  size with sparse evaluation.

### Verification

- Node test suite runs against the real built `main.js`: fragment parsing and
  `#slide=N` deep links, embed controller lifecycle/concurrency/removal and PDF
  release, OOXML/CSV round-trip fidelity and read-only guards, save-queue races
  and PDF retry-after-failure, formula/date/whole-column semantics, style and
  rich-text preservation, PDF.js 3.x/5.x CMap compatibility, lifecycle/unload,
  legacy migration, extension conflict rollback, hyperlink sanitization, and
  bundle/CSS/license purity audits.

## 0.1.1 — 2026-12-30

- Spreadsheet formula engine: COUNTIF and cross-sheet references.
- Fixed grid editor column blow-out and merged-cell loss.

## 0.1.0

- Initial merged preview: Any Viewer embeds + Office Suite editors under one
  plugin id.
