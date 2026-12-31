<div align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="https://raw.githubusercontent.com/LuneVoilee/obsidian-omni-office/main/resources/library-banner-night.jpg">
    <img src="https://raw.githubusercontent.com/LuneVoilee/obsidian-omni-office/main/resources/library-banner-day.jpg" width="680" alt="Omni Office">
  </picture>
  <p><strong>Your Office suite, right where you think.</strong></p>
  <p>Open, edit, and embed Office files natively—true first-class citizens in your Obsidian vault.</p>
  <p>
    <img alt="Obsidian" src="https://img.shields.io/badge/OBSIDIAN-v1.13.0%2B-7C3AED?style=for-the-badge&logo=obsidian&logoColor=white" />
    <a href="https://github.com/LuneVoilee/obsidian-omni-office/releases"><img alt="Version" src="https://img.shields.io/github/v/release/LuneVoilee/obsidian-omni-office?style=for-the-badge&label=VERSION&color=007EC6" /></a>
    <img alt="Community Plugins" src="https://img.shields.io/badge/COMMUNITY_PLUGINS-COMING_SOON-F59E0B?style=for-the-badge&logo=obsidian&logoColor=white" />
    <!-- After listing on Community Plugins: remove COMING_SOON above and uncomment the two lines below
    <img alt="Downloads" src="https://img.shields.io/badge/dynamic/json?url=https%3A%2F%2Fraw.githubusercontent.com%2Fobsidianmd%2Fobsidian-releases%2Fmaster%2Fcommunity-plugin-stats.json&query=%24%5B%22omni-office%22%5D.downloads&label=DOWNLOADS&style=for-the-badge&color=7C3AED&logo=obsidian&logoColor=white" />
    <a href="https://obsidian.md/plugins?id=omni-office"><img alt="Community Plugins" src="https://img.shields.io/badge/COMMUNITY_PLUGINS-AVAILABLE-4CAF50?style=for-the-badge&logo=obsidian&logoColor=white" /></a>
    -->
  </p>
  <p>
    <img alt="Language" src="https://img.shields.io/badge/LANGUAGE-TYPESCRIPT-3178C6?style=for-the-badge&logo=typescript&logoColor=white" />
    <a href="LICENSE"><img alt="License" src="https://img.shields.io/badge/LICENSE-GPL--3.0--ONLY-D97706?style=for-the-badge" /></a>
    <a href="https://github.com/LuneVoilee/obsidian-omni-office/pulls"><img alt="PRs Welcome" src="https://img.shields.io/badge/PRS-WELCOME-4CAF50?style=for-the-badge" /></a>
  </p>
  <p>
    <a href="#five-office-formats-one-plugin">Formats</a> ·
    <a href="#embed-fragments-directly-in-your-notes">Embed syntax</a> ·
    <a href="#installation">Installation</a> ·
    <a href="#faq--known-limits">FAQ</a> ·
    <a href="README.zh-CN.md">简体中文</a>
  </p>
</div>

> **Maintenance & Feedback**: Omni Office is actively maintained for the long term. Office document formats are complex and full of edge cases—if you run into layout glitches, editing errors, or have a feature request, please open an [Issue](https://github.com/LuneVoilee/obsidian-omni-office/issues). [Pull Requests](https://github.com/LuneVoilee/obsidian-omni-office/pulls) are also very welcome.

## Why Omni Office?

Obsidian is built for Markdown, which often leaves everyday Word, Excel, PowerPoint, and PDF files stuck as passive attachments. Viewing or editing them requires external apps, and referencing their key content inside your notes is rarely straightforward.

**Omni Office brings reading, editing, and embedding together in one plugin:**

- **Native editing, stay in flow** — Open and edit Word, Excel, PowerPoint, CSV, and PDF files directly in Obsidian tabs without bouncing back and forth to external office apps.
- **Live embeds, always in sync** — Use familiar `![[...]]` syntax to embed specific sections, cell ranges, slides, or PDF pages. Update the source file once and every note that embeds it refreshes automatically.
- **Unified look, theme-aware** — One skin system covers all five formats in both light and dark modes. Customize tab and inline embed appearances independently without altering your original file styles.
- **Local-first, under your control** — All files are processed locally and never uploaded, with full offline support. When an external app (such as Excel) edits the same file, Omni Office merges independent changes and lets you resolve cell-level conflicts.

## Five Office Formats, One Plugin

| Format | Core Capabilities |
| --- | --- |
| **Word** · `.docx` | Format paragraphs, tables, and images · Embed specific sections by heading |
| **Excel** · `.xlsx` | Formulas and cross-sheet range selection · Borders for a selection or the entire data range · Embed ranges and jump back to source cells |
| **PowerPoint** · `.pptx` | Edit slides, speaker notes, and present full screen · Embed single slides · Export to Markdown |
| **PDF** · `.pdf` | Multi-color and labeled annotations · Embed page ranges · Export annotations with backlinks to pages |
| **CSV / TSV** · `.csv` `.tsv` | Edit in place with formula and style support · Save as original format or Save as XLSX |

Editors share a single toolbar row. In narrow panes, open **…** to find the remaining tool groups. Save status and appearance controls move from the header to the toolbar when the header is hidden. Zoom is at the bottom right. The bottom bar also holds paper controls in Word, views and notes in PowerPoint, and page navigation in both PowerPoint and PDF.

In **Appearance & skins → Spreadsheet editor headers**, adjust the width of the row numbers (36 px by default) and height of the column letters (24 px by default). These settings leave workbook dimensions and embeds unchanged.

Use **Number format** to choose General, Integer, Number, Currency, Percent or Text. Switching from 25% to **General** displays 0.25 and preserves the value and other styling. Save CSV or TSV as XLSX to keep formatting.

Right-click a row number or column letter to insert or delete a row or column. For text and fill colors, click the icon to apply the current color or the arrow to open the palette.

Click **Beautify** to apply one of ten table styles to a selection, or click a single cell to style the entire used data range. The first row becomes the header. Choose a preset or custom color, adjust spacing or fit column widths to the view. Click **+** for the same palette, custom colors and eyedropper as Text color and Fill color. **Automatic** restores the default blue. Drag the panel’s left edge to change its width. In narrow panes, drag its top edge to adjust its height. Double-click the divider to reset it. Gridlines are a view setting. Save CSV or TSV as XLSX to keep formatting.

In XLSX, CSV and TSV, click a cell in a table or select a range. **Filter** (`Ctrl+Shift+L`) adds dropdowns to the first row. Search, check values or combine conditions across columns. Filters last for the current session and keep all rows in the file. **Sort** reorders records and saves the new order. Use **Custom sort** to choose headers, expand a single column to adjacent data or prioritize several columns. Undo with `Ctrl+Z`.

Right-click inside a selection to keep it, or outside to select a new cell. The menu includes copy, paste, clear, sort and filter. Right-click a single row number or column letter to set its height or width in pixels, insert below or to the right, or delete it. Right-click an XLSX sheet tab to add or delete a sheet.

In XLSX, CSV, and TSV files, click **ƒx** to open Common functions. Search by name or description across the library, or choose a category on the left. Use ↑ and ↓ to preview arguments at the bottom, then press Enter or double-click to insert.

Click the **Text color** or **Fill color** icon to apply its underlined color to the selection. Open the arrow to choose a preset, enter a custom RGB, HSL, or HEX color, or sample the screen where supported. Save CSV or TSV as XLSX to keep formatting.

## Embed Fragments Directly in Your Notes

No new syntax to memorize—just use standard Obsidian wikilinks. Embeds are read-only in **Reading view** and **Live Preview**; click the open button on the preview to edit the source file in a tab.

| Target | Embed Syntax |
| --- | --- |
| Word section | `![[Project Brief.docx#Acceptance criteria]]` |
| Excel range (with width) | `![[Project Budget.xlsx#Expenses!A1:D8\|480]]` |
| Single PowerPoint slide | `![[Design Review.pptx#slide=3]]` |
| PDF page range | `![[Research Report.pdf#page=6~7]]` |

Prefer a plain link? Drop the leading `!` (e.g., `[[Design Review.pptx#slide=3]]`). While viewing a presentation or PDF, you can also copy a link to the current slide or page from the command palette.

<details>
<summary><strong>Size, range, and appearance options</strong></summary>

- **Size** (placed after the fragment): `|480` for width, `|x240` for height, `|480x240` for both, or `|width:50%` for half the note width.
- **Preview cards** for Word, spreadsheets, PowerPoint and PDF share the same controls. Open the file in a tab or the default app from the top bar. In Live Preview, the code icon selects the embedded link for editing. **More actions** (⋯) lets you change the appearance, show the source path or reveal both bars on hover and keyboard focus. Double-click the content to open the file in the destination set under **Inline embeds**. In folding mode, use the bottom bar to expand or collapse long previews.
- **Show header and footer on hover for all cards** is off by default under **Settings → Omni Office → Inline embeds**. Changing it updates all open cards. Use **More actions** for a temporary override on one card.
- **More actions → Scroll vertically inside card** switches between two modes. When enabled, scroll inside the card without a bottom bar. When disabled, use **Show all** or **Collapse** for long previews. PDF, Word, PowerPoint and fixed-height previews default to scrolling. Tables without a height default to folding and can still scroll horizontally.
- **Table previews** hide empty rows and columns before applying preview limits, then shrink to fit the card. If the table still overflows at 70% scale, scroll horizontally. Use the sheet picker for multi-sheet files and **More actions** for scaling. The bottom bar shows the preview row count. Use `|x240` for a fixed, scrollable height.
- **Spreadsheet range**: Use a sheet name like `#Expenses` or a row range like `#5:20`. Inline previews show up to 100 rows × 30 columns by default, configurable under **Settings → Omni Office → Inline embeds**.
- **Appearance & skins**: Configure tab and inline preview styles separately under **Settings → Omni Office → Appearance & skins**. Supports light and dark paper (plus sepia for PDFs) without modifying styles in your Excel files.
- Use **Appearance & table display** in the spreadsheet editor or an embed to adjust borders, zebra stripes, density, corners and cell color display. These preferences leave the file unchanged. Use **Beautify** to format cells.

</details>

## Installation

Requires **Obsidian desktop 1.13.0 or later**.

Omni Office is not yet listed in the Community Plugins directory. Please install it **manually from GitHub Releases** (once listed, you will be able to install it directly from **Settings → Community plugins → Browse**):

1. Download `main.js`, `manifest.json`, and `styles.css` from the same release on [GitHub Releases](https://github.com/LuneVoilee/obsidian-omni-office/releases).
2. Create `.obsidian/plugins/omni-office/` inside your vault and place all three files there.
3. Restart Obsidian and enable **Omni Office** under **Settings → Community plugins**.

In **Settings → Omni Office**, each of the six sections has an icon and a short description. The banner follows the Obsidian theme and works offline.

**Getting started**: Right-click any Office document in the file explorer and choose **Open in Omni Office**. If you prefer Obsidian's built-in PDF viewer, turn off PDF handling under **Settings → Omni Office → File ownership & PDF**.

## FAQ & Known Limits

<details>
<summary><strong>Can I use formulas and styles in CSV and TSV files?</strong></summary>

Yes. While editing, CSV and TSV files support formulas and styling just like Excel spreadsheets (for compatibility, fields starting with `=` in the original file open as plain text).

Because CSV / TSV files only store plain text, saving after adding formulas or styles offers three choices:

- **Save as XLSX**: Creates and opens a new workbook in the same folder with all formulas, styles, and row/column dimensions preserved (auto-numbered if the filename exists), leaving the original file untouched at its last saved state.
- **Keep saving as CSV / TSV**: Writes only values and calculated results to disk; formulas and styles remain editable until you close the tab. Once confirmed, subsequent similar edits save automatically this way.
- **Cancel**: Pauses saving so you can press `Ctrl+S` to choose again later. If you close a tab with unsaved changes, Omni Office attempts to create an XLSX recovery copy in the same folder.

</details>

<details>
<summary><strong>Are my files uploaded? Can I work completely offline?</strong></summary>

All documents are processed locally and never uploaded. Common CJK character maps (CMaps) for PDFs are bundled. For uncommon encodings, Omni Office attempts to download missing maps from `unpkg` by default. To stay completely offline, clear the CMap URL under **File ownership & PDF** or set it to `off`.

</details>

<details>
<summary><strong>What if I also edit the file in Excel or another external app?</strong></summary>

When Omni Office detects an external change, choose **Reload and restore edits**. Independent edits are merged automatically, and if both changed the same cell, you choose which version to keep. If another app has locked the file, close it there and click the retry button in the toolbar.

</details>

<details>
<summary><strong>What are the current editing limits?</strong></summary>

- **Word**: Documents containing column breaks currently open in read-only mode.
- **Excel**: Locked array ranges can be selected and copied, but not edited; renaming sheets is currently unavailable; a small corner marker flags formula results that may come from an outdated Excel cache (select the cell for details).

</details>

## Contributing & License

- Bug reports & feature requests: [Open an Issue](https://github.com/LuneVoilee/obsidian-omni-office/issues)
- Contributions welcome: [Submit a Pull Request](https://github.com/LuneVoilee/obsidian-omni-office/pulls)
- License: [GPL-3.0-only](LICENSE) · [Third-party notices](THIRD_PARTY_NOTICES.md) · [Third-party licenses](THIRD_PARTY_LICENSES.md)