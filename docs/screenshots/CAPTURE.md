# Screenshot checklist

Files currently referenced by `README.md` / `README.zh-CN.md`:

1. `architecture.svg` — **Labeled architecture schematic** of the v1.0.0
   single-engine design (explicitly described as a schematic in captions, not a
   UI screenshot). Edit this file if the architecture diagram needs updating;
   keep the same path in both READMEs.

## Real UI screenshots to capture from a deployed build

Capture these in Obsidian after reloading with **Omni Office** enabled and save
them into `docs/screenshots/`, then insert them into both READMEs right after
the existing screenshot entry using matching captions (verify every `![](...)`
path exists — the preflight gate fails on dead image links):

- `editor-tabs.png` — `.docx`, `.xlsx`, `.pptx` and `.pdf` tabs open side by
  side, showing the unified toolbar palette and the appearance button.
- `embed-mix.png` — a note with mixed read-only embeds: `![[report.docx#page=2|300]]`,
  `![[budget.xlsx#Budget!A1:D8]]`, `![[deck.pptx#3|x200]]`, each with its header
  badge and open-in-tab button.
- `skin-compare.png` — the same spreadsheet shown with `office-native` vs
  `compact-flat` skin, and `light` vs `dark` paper.
- `table-styles.png` — a sheet embed in `spreadsheet`, `horizontal` and
  `minimal` table styles (Settings → Omni Office → Appearance & Skins).
- `settings-panel.png` — the single **Omni Office** settings tab showing its
  five groups.
- `style-settings.png` — the Style Settings plugin panel listing the
  `Omni Office` token group.
