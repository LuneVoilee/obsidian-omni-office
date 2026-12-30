import {
  cellKey,
  parseCSV,
  type CellData,
  type SheetData,
  type WorkbookData,
  type MergeRange,
} from "../../../vendor/office-suite/src/domain/spreadsheet";
import { XlsxDocument } from "../../../vendor/office-suite/src/infrastructure/spreadsheet/xlsx-document";
import type { ParsedFragment } from "../fragment";
import type { EmbedRenderContext } from "../types";
import { t } from "../../i18n";
import { openOfficeFile } from "../../core/open";

export interface WindowMergeLayout {
  /** Master cell key ("absRow,absCol") -> span. */
  spans: Map<string, { rowSpan: number; colSpan: number }>;
  /** Covered absolute cell keys that must not render their own <td>. */
  covered: Set<string>;
}

/**
 * Clip merges to the visible window. Merges whose master cell lies outside the
 * window are dropped so no visible cell is hidden without its master.
 */
export function computeWindowMerges(
  merges: MergeRange[] | undefined,
  r0: number,
  c0: number,
  r1: number,
  c1: number,
): WindowMergeLayout {
  const spans = new Map<string, { rowSpan: number; colSpan: number }>();
  const covered = new Set<string>();
  if (!merges || merges.length === 0) return { spans, covered };
  const masters = new Set<string>();
  for (const m of merges) {
    if (m.startRow < r0 || m.startCol < c0) continue;
    if (m.startRow > r1 || m.startCol > c1) continue;
    const endRow = Math.min(r1, Math.max(m.startRow, m.endRow));
    const endCol = Math.min(c1, Math.max(m.startCol, m.endCol));
    const key = `${m.startRow},${m.startCol}`;
    masters.add(key);
    spans.set(key, { rowSpan: endRow - m.startRow + 1, colSpan: endCol - m.startCol + 1 });
  }
  for (const [key, span] of spans) {
    const [masterR, masterC] = key.split(",").map(Number);
    for (let r = masterR; r < masterR + span.rowSpan; r++) {
      for (let c = masterC; c < masterC + span.colSpan; c++) {
        const k = `${r},${c}`;
        if (k !== key && !masters.has(k)) covered.add(k);
      }
    }
  }
  return { spans, covered };
}

export interface SheetWindow {
  r0: number;
  c0: number;
  r1: number;
  c1: number;
  truncated: boolean;
}

/** Compute the visible window for a sheet given the fragment and row/col caps. */
export function computeSheetWindow(
  sheet: Pick<SheetData, "rowCount" | "colCount">,
  fragment: ParsedFragment | undefined,
  maxRows: number,
  maxCols: number,
): SheetWindow {
  let r0 = 0;
  let c0 = 0;
  let r1 = Math.max(0, sheet.rowCount - 1);
  let c1 = Math.max(0, sheet.colCount - 1);

  if (fragment && fragment.type === "sheetRange") {
    const range = fragment.range;
    if (fragment.sheet) {
      // sheet name does not affect the numeric window
    }
    if (fragment.isRowForm) {
      r0 = Math.max(0, range.sr - 1);
      r1 = Math.min(sheet.rowCount - 1, Math.max(r0, range.er - 1));
    } else {
      r0 = Math.max(0, range.sr - 1);
      r1 = Math.min(sheet.rowCount - 1, Math.max(r0, range.er - 1));
      c0 = Math.max(0, range.sc - 1);
      if (range.ec > 0) c1 = Math.min(sheet.colCount - 1, Math.max(c0, range.ec - 1));
    }
  }

  const rowsSpan = r1 - r0 + 1;
  const colsSpan = c1 - c0 + 1;
  let truncated = false;
  if (rowsSpan > maxRows) {
    r1 = r0 + maxRows - 1;
    truncated = true;
  }
  if (colsSpan > maxCols) {
    c1 = c0 + maxCols - 1;
    truncated = true;
  }
  if (r1 > sheet.rowCount - 1 || c1 > sheet.colCount - 1) truncated = true;
  return { r0, c0, r1, c1, truncated };
}

function findSheet(workbook: WorkbookData, name?: string): { sheet: SheetData; index: number } {
  if (name) {
    const needle = name.trim().toLowerCase();
    const index = workbook.sheets.findIndex((s) => s.name.trim().toLowerCase() === needle);
    if (index >= 0) return { sheet: workbook.sheets[index], index };
  }
  const index = Math.min(
    Math.max(0, workbook.activeSheetIndex || 0),
    Math.max(0, workbook.sheets.length - 1),
  );
  return { sheet: workbook.sheets[index], index };
}

function cellText(cell?: CellData): string {
  if (!cell) return "";
  if (cell.formatted !== undefined && cell.formatted !== null && cell.formatted !== "") {
    return String(cell.formatted);
  }
  if (cell.value !== undefined && cell.value !== null && cell.value !== "") {
    return String(cell.value);
  }
  if (cell.formula) return String(cell.formula);
  return "";
}

function styleCell(td: HTMLTableCellElement, cell?: CellData): void {
  const style = cell?.style;
  if (!style) return;
  if (style.bold) td.classList.add("omni-cell-bold");
  if (style.italic) td.classList.add("omni-cell-italic");
  if (style.underline) td.classList.add("omni-cell-underline");
  if (style.strike) td.classList.add("omni-cell-strike");
  if (style.align) td.style.textAlign = style.align;
  if (style.verticalAlign) td.style.verticalAlign = style.verticalAlign;
  if (style.fontSize) td.style.fontSize = `${style.fontSize}pt`;
  if (style.fontFamily) td.style.fontFamily = style.fontFamily;
  if (style.wrap) td.classList.add("omni-cell-wrap");
  if (style.borderTop) td.style.borderTop = style.borderTop;
  if (style.borderBottom) td.style.borderBottom = style.borderBottom;
  if (style.borderLeft) td.style.borderLeft = style.borderLeft;
  if (style.borderRight) td.style.borderRight = style.borderRight;
  if (style.color) {
    td.style.setProperty("--omni-cell-color", style.color);
    td.dataset.hasColor = "1";
  }
  if (style.background) {
    td.style.setProperty("--omni-cell-fill", style.background);
    td.dataset.hasFill = "1";
  }
}

/**
 * Read-only XLSX/CSV/TSV embed renderer. Reuses the same parser and workbook
 * formula evaluator as the editor, but writes plain DOM without any edit
 * handlers, and releases the JSZip / worksheet document references as soon as
 * the Grid data has been extracted.
 */
export async function renderSheetEmbed(ctx: EmbedRenderContext): Promise<void> {
  const ext = (ctx.file.extension ?? "").toLowerCase();
  let workbook: WorkbookData | null = null;
  try {
    if (ext === "csv" || ext === "tsv") {
      const text = await ctx.plugin.app.vault.read(ctx.file);
      if (ctx.isStale()) return;
      workbook = parseCSV(text, ext === "tsv" ? "\t" : undefined);
    } else {
      const bytes = await ctx.plugin.app.vault.readBinary(ctx.file);
      if (ctx.isStale()) return;
      let doc: XlsxDocument | null = await XlsxDocument.load(bytes);
      if (ctx.isStale()) {
        doc = null;
        return;
      }
      workbook = doc.getWorkbookData();
      // Release the zip + original worksheet DOM references; the extracted
      // workbook data has everything the read-only renderer needs.
      doc = null;
    }
  } catch (err) {
    if (!ctx.isStale()) throw err;
    return;
  }
  if (ctx.isStale() || !workbook) return;

  const wb: WorkbookData = workbook;
  ctx.registerDispose(() => {
    // Drop heavy references once the embed is disposed.
    workbook = null;
  });

  let activeIndex = findSheet(wb, fragmentSheetName(ctx.fragment)).index;

  const renderInto = (): void => {
    if (ctx.isStale()) return;
    ctx.stage.replaceChildren();
    const sheet = wb.sheets[activeIndex] ?? wb.sheets[0];
    if (!sheet) {
      ctx.stage.appendChild(createNote(t("embedSheetNoData")));
      return;
    }

    const maxRows = ctx.plugin.settings.embeds.maxRows;
    const maxCols = ctx.plugin.settings.embeds.maxCols;
    const window = computeSheetWindow(sheet, ctx.fragment, maxRows, maxCols);

    // Lightweight sheet switcher for multi-sheet workbooks.
    if (wb.sheets.length > 1) {
      const tabs = document.createElement("div");
      tabs.className = "omni-embed-sheet-tabs";
      wb.sheets.forEach((s, idx) => {
        const btn = document.createElement("button");
        btn.type = "button";
        btn.className = `omni-embed-sheet-tab${idx === activeIndex ? " is-active" : ""}`;
        btn.textContent = s.name;
        btn.addEventListener("click", (ev) => {
          ev.preventDefault();
          ev.stopPropagation();
          activeIndex = idx;
          renderInto();
        });
        tabs.appendChild(btn);
      });
      ctx.stage.appendChild(tabs);
    }

    const scroll = document.createElement("div");
    scroll.className = "omni-sheet-scroll";
    const table = document.createElement("table");
    table.className = "sheet-table omni-table omni-embed-table";

    const rowHeaderWidth = 44;
    let tableWidth = rowHeaderWidth;
    for (let c = window.c0; c <= window.c1; c++) {
      tableWidth += sheet.colWidths[c] || 85;
    }
    table.style.width = `${tableWidth}px`;

    const colgroup = document.createElement("colgroup");
    const cornerCol = document.createElement("col");
    cornerCol.style.width = `${rowHeaderWidth}px`;
    colgroup.appendChild(cornerCol);
    for (let c = window.c0; c <= window.c1; c++) {
      const col = document.createElement("col");
      col.style.width = `${sheet.colWidths[c] || 85}px`;
      colgroup.appendChild(col);
    }
    table.appendChild(colgroup);

    const thead = document.createElement("thead");
    const headRow = document.createElement("tr");
    const corner = document.createElement("th");
    corner.className = "sheet-corner-header";
    headRow.appendChild(corner);
    for (let c = window.c0; c <= window.c1; c++) {
      const th = document.createElement("th");
      th.className = "sheet-col-header";
      th.textContent = columnLetter(c);
      headRow.appendChild(th);
    }
    thead.appendChild(headRow);
    table.appendChild(thead);

    const layout = computeWindowMerges(sheet.merges, window.r0, window.c0, window.r1, window.c1);
    const tbody = document.createElement("tbody");
    for (let r = window.r0; r <= window.r1; r++) {
      const tr = document.createElement("tr");
      const height = sheet.rowHeights[r] || 24;
      tr.style.height = `${height}px`;
      const rowHead = document.createElement("th");
      rowHead.className = "sheet-row-header";
      rowHead.textContent = String(r + 1);
      tr.appendChild(rowHead);

      for (let c = window.c0; c <= window.c1; c++) {
        const key = `${r},${c}`;
        if (layout.covered.has(key)) continue;
        const td = document.createElement("td");
        td.className = "sheet-cell";
        td.dataset.row = String(r);
        td.dataset.col = String(c);
        td.style.width = `${sheet.colWidths[c] || 85}px`;
        const span = layout.spans.get(key);
        if (span) {
          if (span.colSpan > 1) td.colSpan = span.colSpan;
          if (span.rowSpan > 1) td.rowSpan = span.rowSpan;
        }
        const cell = sheet.cells[cellKey(r, c)];
        styleCell(td, cell);
        td.textContent = cellText(cell);
        tr.appendChild(td);
      }
      tbody.appendChild(tr);
    }
    table.appendChild(tbody);
    scroll.appendChild(table);
    ctx.stage.appendChild(scroll);

    if (window.truncated) {
      const note = document.createElement("div");
      note.className = "omni-embed-note";
      const text = document.createElement("span");
      text.textContent = t(
        "embedTruncated",
        window.r1 - window.r0 + 1,
        window.c1 - window.c0 + 1,
        sheet.rowCount,
        sheet.colCount,
      );
      note.appendChild(text);
      const openBtn = document.createElement("button");
      openBtn.type = "button";
      openBtn.className = "omni-embed-note-btn";
      openBtn.textContent = t("embedOpenFullTable");
      openBtn.addEventListener("click", (ev) => {
        ev.preventDefault();
        ev.stopPropagation();
        void openOfficeFile(ctx.plugin, ctx.file, ctx.fragment);
      });
      note.appendChild(openBtn);
      ctx.stage.appendChild(note);
    }
  };

  renderInto();
}

function fragmentSheetName(fragment: ParsedFragment | undefined): string | undefined {
  if (!fragment) return undefined;
  if (fragment.type === "sheet") return fragment.name;
  if (fragment.type === "sheetRange") return fragment.sheet;
  return undefined;
}

function columnLetter(index: number): string {
  let n = index + 1;
  let out = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

function createNote(text: string): HTMLElement {
  const note = document.createElement("div");
  note.className = "omni-embed-note";
  note.textContent = text;
  return note;
}
