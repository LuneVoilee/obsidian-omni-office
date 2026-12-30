# Screenshot checklist

Files currently referenced by `README.md` / `README.zh-CN.md`:

1. `any-viewer-mixed-embeds.png` — **Real upstream UI screenshot** (from Any Viewer `promo/assets/static-mixed-embeds.png`) showing inline mixed embeds (PPTX fragment, XLSX sheet range, DOCX page). The embed engine and syntax are shipped unchanged in Office Any Viewer. Replace it with your own screenshot from the deployed build when convenient (keep the exact filename or update both READMEs together).
2. `routing-architecture.svg` — **Labeled architecture schematic** (explicitly described as a schematic in captions, not a UI screenshot).

## Real screenshots to capture from your Obsidian build

Capture these in Obsidian after reloading with `Office Any Viewer` enabled and save into `docs/screenshots/`:

- `settings-routing.png` — Settings → Office Any Viewer, showing the six dropdowns for `.docx`, `.xlsx`, `.csv`, `.tsv`, `.pptx`, `.pdf` default handlers.
- `editor-and-reader.png` — Two side-by-side panes on the same `.docx` or `.xlsx`: left Office Suite editor view, right Any Viewer reader view (with thumbnail/outline sidebar open).
- `context-menu.png` — Right-click context menu on an Office file in the file explorer showing the "Open in Office Suite editor" and "Open in Any Viewer reader" items.

Once saved, insert them into both READMEs right after the existing Screenshots entries, using the matching captions in your language, and verify every `![](...)` path exists.
