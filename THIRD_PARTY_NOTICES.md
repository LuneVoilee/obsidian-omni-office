# Third-Party Notices — OmniOffice

OmniOffice as a whole is distributed under the **GNU General Public License,
version 3 or later (GPL-3.0-or-later)** — see the root `LICENSE` file.
This file records the third-party components, their licenses, and the
attributions that must travel with redistributed builds.

## 1. Office Suite (embedded engine — `vendor/office-suite/`)

- **Project:** Office Suite — <https://github.com/VishalRashmika/office-suite>
- **Copyright:** Vishal Rashmika and Office Suite contributors
- **License:** GPL-3.0-or-later (full text in `vendor/office-suite/LICENSE`,
  identical to the root `LICENSE`)
- **Usage:** The single underlying engine of OmniOffice. All `.docx`, `.xlsx`,
  `.csv`, `.tsv`, `.pptx` and `.pdf` tab editing and inline `![[...]]` embeds
  are rendered and persisted by this stack. The subtree carries upstream commit
  history and is kept as close to upstream as possible; the small local
  adaptations are limited to: host-injected PDF document options (offline CMap
  support), explicit workbook context in the spreadsheet formula engine,
  listener/leak fixes in the DOCX image view, spreadsheet grid and PPTX
  slideshow, and host-plugin lookup through the `omni-office` id instead of the
  standalone id. Modified source files remain available under
  `vendor/office-suite/` in this repository.

## 2. Any Viewer (historical attribution — MIT)

OmniOffice v0.1.x was a merge of Any Viewer and Office Suite. Starting with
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

These packages are compiled into `main.js` (the JavaScript bundle written by
the build):

| Package | License | Copyright |
| --- | --- | --- |
| `jszip` | MIT OR GPL-3.0-or-later | Stuart Knightley and contributors |
| `pdf-lib` | MIT | Andrew Dillon and contributors |
| `prosemirror-*` (model, view, state, commands, history, inputrules, keymap, schema-list, tables) | MIT | Marijn Haverbeke and contributors |

Their transitive dependencies included in the bundle keep their respective
MIT / BSD-2-Clause / Apache-2.0 licenses; license texts are available from the
corresponding `node_modules/<package>/LICENSE` files after `npm install` and
from the upstream package repositories.

Build- and test-time only tools (not redistributed in `main.js`):
`typescript` (Apache-2.0), `esbuild` (MIT), `eslint` and plugins (MIT),
`@xmldom/xmldom` (MIT), `obsidian` typings (MIT), `pdfjs-dist` typings.

## 5. Obsidian API

OmniOffice targets the Obsidian plugin API. Obsidian itself is proprietary
software and is **not** included or relicensed by this project; the `obsidian`
npm package is a type declaration dependency only.

## 6. Full source availability

Because OmniOffice and its embedded engine are GPL-3.0-or-later, any published
build must be accompanied by the complete corresponding source (this repository,
including the `vendor/office-suite/` subtree) and these notices.
