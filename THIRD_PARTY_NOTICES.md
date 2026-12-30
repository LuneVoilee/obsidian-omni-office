# Third-Party Notices — Omni Office

Omni Office as a whole is distributed under the **GNU General Public License,
version 3 only (GPL-3.0-only)** — see the root `LICENSE` file.
This file records the third-party components, their licenses, and the
attributions that must travel with redistributed builds.

## 1. Office Suite (embedded engine — `vendor/office-suite/`)

- **Project:** Office Suite — <https://github.com/VishalRashmika/office-suite>
- **Copyright:** Vishal Rashmika and Office Suite contributors
- **License:** GPL-3.0-or-later (full text in `vendor/office-suite/LICENSE`,
  identical to the root `LICENSE`)
- **Usage:** The single underlying engine of Omni Office. All `.docx`, `.xlsx`,
  `.csv`, `.tsv`, `.pptx` and `.pdf` tab editing and inline `![[...]]` embeds
  are rendered and persisted by this stack. The subtree carries upstream commit
  history. Local adaptations include HyperFormula integration for XLSX,
  CSV source preservation, save conflict recovery, host-injected PDF document options (offline CMap + loading
  task lifecycle), explicit workbook context in the spreadsheet formula engine
  (1904 epoch, whole-column/row references, sparse ranges), patch-in-place
  OOXML saving and read-only guards for structures the editor cannot safely
  round-trip, serialized save queues in every editor view, deep-link handling
  in the PDF/DOCX/PPTX views, listener/leak and cleanup fixes in the DOCX image
  view / table menu / spreadsheet grid / PPTX slideshow and toolbar, PPTX
  hyperlink protocol allow-listing, PPTX selection outline consuming
  `--omni-accent` (with the Obsidian accent as fallback), and host-plugin
  lookup through the `omni-office` id instead of the standalone id. Modified
  source files remain available under `vendor/office-suite/` in this repository.

## 2. Any Viewer (historical attribution — MIT)

Omni Office v0.1.x was a merge of Any Viewer and Office Suite. Starting with
v1.0.0 the Any Viewer runtime, its reader views, its lazy chunks and its
non-Office formats were removed; all Office rendering now comes from the single
Office Suite engine above. The original MIT notice is retained below because
the earlier combined work — and the interaction patterns for read-only inline
embeds introduced in those releases — originate from Any Viewer.

- **Project:** Any Viewer — <https://github.com/tingke/obsidian-any-viewer>
- **Copyright:** Copyright (c) 2026 tingke
- **License:** MIT License

```text
MIT License

Copyright (c) 2026 tingke

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.
```

## 3. PDF.js (`pdfjs-dist` 3.11.174 and embedded CMap tables)

- **Project:** PDF.js — <https://github.com/mozilla/pdf.js>
- **License:** Apache-2.0 (mozilla/pdf.js), with the bundled Adobe CMap
  resources (`cmaps/*.bcmap`, used by the offline CJK CMap tables in
  `src/pdf/cmaps.ts`) under the Adobe CMap Resources license (BSD-3-Clause style).
- **Usage:** Reference/annotation rendering in the PDF editor view and the
  read-only inline PDF embed, plus the embedded `.bcmap` tables that let
  Chinese/Japanese/Korean PDFs render without a network fetch.

## 4. Bundled JavaScript libraries

The production esbuild metafile (`.build-metafile.json`) is the source of truth
for what actually ships inside `main.js`. The generated
[`THIRD_PARTY_LICENSES.md`](./THIRD_PARTY_LICENSES.md) lists every bundled
package below with its version, declared license, upstream source and the
complete license text from its package; that file (plus this notice and
`LICENSE`) is attached to every GitHub Release.

| Package | License |
| --- | --- |
| `@pdf-lib/standard-fonts` | MIT |
| `@pdf-lib/upng` | MIT |
| `hyperformula@3.5.0` | GPL-3.0-only |
| `chevrotain` | Apache-2.0 |
| `regexp-to-ast` | MIT |
| `tiny-emitter` | MIT |
| `jszip` | MIT OR GPL-3.0-or-later |
| `orderedmap` | MIT |
| `pako` | MIT AND Zlib |
| `pdf-lib` | MIT |
| `prosemirror-commands` | MIT |
| `prosemirror-history` | MIT |
| `prosemirror-inputrules` | MIT |
| `prosemirror-keymap` | MIT |
| `prosemirror-model` | MIT |
| `prosemirror-schema-list` | MIT |
| `prosemirror-state` | MIT |
| `prosemirror-transform` | MIT |
| `prosemirror-view` | MIT |
| `rope-sequence` | MIT |
| `tslib` | 0BSD |
| `w3c-keyname` | MIT |

HyperFormula 3.5.0 (copyright HANDSONCODE sp. z o. o.) provides XLSX formula
calculation under the GPLv3 option. Its upstream source is available at
<https://github.com/handsontable/hyperformula>. The compatibility layer in
`src/formula/` is shipped with this project. Office Suite and previously
published source retain their original licenses.

HyperFormula includes bessel.js (Copyright 2013-present SheetJS LLC, Apache-2.0)
for Bessel functions. Its original source notice is in `THIRD_PARTY_LICENSES.md`.

The embedded Adobe CMap `.bcmap` tables in `src/pdf/cmaps.ts` are reproduced
in the same generated file together with the Adobe CMap Resources license, and
the Office Suite engine's GPL-3.0-or-later text is the repository root
`LICENSE` / `vendor/office-suite/LICENSE`.

Build- and test-time only tools (not redistributed in `main.js`):
`playwright-core` (Apache-2.0), `typescript` (Apache-2.0), `esbuild` (MIT), `eslint` and plugins (MIT),
`@xmldom/xmldom` (MIT), `obsidian` typings (MIT), `pdfjs-dist` (Apache-2.0;
used as a reference test fixture only).

## 5. Obsidian API

Omni Office targets the Obsidian plugin API. Obsidian itself is proprietary
software and is **not** included or relicensed by this project; the `obsidian`
npm package is a type declaration dependency only.

## 6. Full source availability

Under GPL version 3, any published
build must be accompanied by the complete corresponding source (this repository,
including the `vendor/office-suite/` subtree) and these notices.
