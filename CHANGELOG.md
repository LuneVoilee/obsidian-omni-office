# Changelog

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
- **Core leak fixes**: DOCX input-rule singleton state, DOCX image-view document
  click listeners, Spreadsheet grid `window.onmouseup` overwrite, PPTX slideshow
  anonymous resize listener, and the PDF view's hard-coded `office-suite`
  plugin lookup.
- **Formula engine**: evaluation now takes an explicit workbook context so
  cross-sheet references resolve against the loaded document instead of a
  module-level singleton.

### Read-only inline embeds

- New `EmbedController` governs `![[file.docx|...]]`, `![[book.xlsx|...]]`,
  `![[deck.pptx|...]]` and `![[doc.pdf|...]]` in both reading and live preview:
  per-span claim markers, generation tokens for stale renders, a bounded
  concurrency queue (2), an `IntersectionObserver` lazy trigger, a takeover
  budget that yields after two re-attachment attempts, and full disposal on
  node removal or plugin unload.
- Size syntax `|300`, `|x200`, `|300x200` and `|width:50%`; fragment badges and
  open-in-tab / open-external actions.
- Lightweight renderers: DOCX via `DOMSerializer`, sheet grids capped at
  100 × 30 cells with a "open in tab" hint, PPTX single-slide rendering, and
  single-page PDF rendering (DPR capped at 2) with strict
  `renderTask.cancel()` → `page.cleanup()` → `pdfDoc.destroy()` teardown.
- **Offline PDF CJK**: common CMap tables are embedded as compressed base64, so
  CJK PDFs render without network access; the configurable CMap URL is only a
  fallback and a failed fetch retries without CMaps plus a visible notice.

### Skins, tokens and tables

- New `--omni-*` token layer plus `data-omni-*` state attributes: three skins
  (`office-native`, `obsidian-native`, `compact-flat`) selectable independently
  for tabs and embeds, three paper modes (`light`, `dark`, `sepia`), and a
  table layer with `spreadsheet` / `horizontal` / `minimal` styles, stripes,
  density, corner radius and a `preserve` / `theme` cell-color override.
- Cell fills and font colors are emitted as `--omni-cell-fill` /
  `--omni-cell-color` with `data-has-fill` / `data-has-color`; the underlying
  `.xlsx` XML styles are never rewritten by skin choices.
- Style Settings integration (`/* @settings */`, id `omni-office`) exposes the
  main tokens (accent, surfaces, borders, table palette, radius, cell padding,
  table font size).
- Host stylesheet carries no `!important` overrides.

### Settings, commands and ownership

- Single settings tab **OmniOffice** with five groups: General & Language,
  Appearance & Skins, Inline Embeds, Formats & PDF, Presentation.
- One extension owner (`ExtensionOwnership`) with conflict detection and a
  single notice; releasing `.pdf` restores Obsidian's native reader at unload.
- All 13 commands use the `OmniOffice:` prefix; legacy command ids and names
  removed.
- Legacy v0.1 `data.json` envelopes migrate into the new `format: 2` settings
  shape (language, table stripes, PDF ownership, Office Suite PDF/PPTX prefs).

### Verification

- New Node test suite covering fragment parsing, embed controller lifecycle /
  concurrency / stale tokens, cross-sheet formulas, lossless table styling,
  lifecycle/unload, legacy migration, extension conflicts, and bundle/CSS
  purity audits. All tests run against the real built `main.js` or esbuild
  bundles of `src/` and `vendor/office-suite/src/`.

## 0.1.1 — 2026-12-30

- Spreadsheet formula engine: COUNTIF and cross-sheet references.
- Fixed grid editor column blow-out and merged-cell loss.

## 0.1.0

- Initial merged preview: Any Viewer embeds + Office Suite editors under one
  plugin id.
