import { joinCellBorder } from "../../core/sheet-borders";
import { MarkdownRenderChild, setIcon, type Menu } from "obsidian";
import type { EmbedSettings } from "../../settings";
import { colToLetter } from "../../core/sheet-columns";
import { showAppearanceMenu } from "../../core/appearance";
import { embedDirectory, mountGridChrome, sheetButton, sheetMenu } from "../../core/sheet-ui";
import { iconNameForExt, openFileExternally } from "../../core/util";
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
  empty: boolean;
}

export type SheetWindowSource = Pick<SheetData, "rowCount" | "colCount"> &
  Partial<Pick<SheetData, "cells" | "merges">>;

/**
 * Actual used row/col counts. Editors pad `rowCount`/`colCount` to a minimum
 * (40x26) for editing room; read-only embeds must not show that empty padding,
 * so tighten the bounds to the furthest occupied cell or merge.
 */
export function effectiveSheetSize(sheet: SheetWindowSource): { rows: number; cols: number } {
  let rows = Math.max(0, Math.floor(sheet.rowCount) || 0);
  let cols = Math.max(0, Math.floor(sheet.colCount) || 0);
  if (!sheet.cells && !sheet.merges) return { rows, cols };

  let maxRow = -1;
  let maxCol = -1;
  if (sheet.cells) {
    for (const key of Object.keys(sheet.cells)) {
      const comma = key.indexOf(",");
      if (comma < 0) continue;
      const r = Number(key.slice(0, comma));
      const c = Number(key.slice(comma + 1));
      if (!Number.isFinite(r) || !Number.isFinite(c)) continue;
      if (r > maxRow) maxRow = r;
      if (c > maxCol) maxCol = c;
    }
  }
  for (const m of sheet.merges ?? []) {
    if (m.endRow > maxRow) maxRow = m.endRow;
    if (m.endCol > maxCol) maxCol = m.endCol;
  }
  const usedRows = maxRow >= 0 ? maxRow + 1 : 0;
  const usedCols = maxCol >= 0 ? maxCol + 1 : 0;
  rows = rows > 0 ? Math.min(rows, Math.max(1, usedRows)) : Math.max(1, usedRows);
  cols = cols > 0 ? Math.min(cols, Math.max(1, usedCols)) : Math.max(1, usedCols);
  if (maxRow < 0 && maxCol < 0) {
    // Completely empty sheet: render a single placeholder cell instead of 40x26 empties.
    rows = Math.min(rows, 1);
    cols = Math.min(cols, 1);
  }
  return { rows, cols };
}

/**
 * True when the source carries no occupied cell or merge at all (editor
 * padding alone does not count as data). Sources that only declare
 * rowCount/colCount are treated as dimensions, not as an empty sheet.
 */
export function isEmptySheet(sheet: SheetWindowSource): boolean {
  if (sheet.cells && Object.keys(sheet.cells).length > 0) return false;
  if (sheet.merges && sheet.merges.length > 0) return false;
  if (sheet.cells !== undefined || sheet.merges !== undefined) return true;
  return Math.floor(sheet.rowCount) <= 0 || Math.floor(sheet.colCount) <= 0;
}

/** Compute the visible window for a sheet given the fragment and row/col caps. */
export function computeSheetWindow(
  sheet: SheetWindowSource,
  fragment: ParsedFragment | undefined,
  maxRows: number,
  maxCols: number,
): SheetWindow {
  const size = effectiveSheetSize(sheet);
  const rowCount = size.rows;
  const colCount = size.cols;
  const lastRow = Math.max(0, rowCount - 1);
  const lastCol = Math.max(0, colCount - 1);
  let r0 = 0;
  let c0 = 0;
  let r1 = lastRow;
  let c1 = lastCol;

  if (fragment && fragment.type === "sheetRange") {
    const range = fragment.range;
    // Clamp the requested start too: a fragment like `#A999:A1000` on a short
    // sheet must not produce r0 > r1 (which renders an empty, note-less table).
    if (fragment.isRowForm) {
      r0 = Math.max(0, Math.min(lastRow, range.sr - 1));
      r1 = Math.max(r0, Math.min(lastRow, range.er - 1));
    } else {
      r0 = Math.max(0, Math.min(lastRow, range.sr - 1));
      r1 = Math.max(r0, Math.min(lastRow, range.er - 1));
      c0 = Math.max(0, Math.min(lastCol, range.sc - 1));
      if (range.ec > 0) c1 = Math.max(c0, Math.min(lastCol, range.ec - 1));
    }
  }

  const rowsCap = Math.max(1, Math.floor(maxRows) || 1);
  const colsCap = Math.max(1, Math.floor(maxCols) || 1);
  const rowsSpan = r1 - r0 + 1;
  const colsSpan = c1 - c0 + 1;
  let truncated = false;
  if (rowsSpan > rowsCap) {
    r1 = r0 + rowsCap - 1;
    truncated = true;
  }
  if (colsSpan > colsCap) {
    c1 = c0 + colsCap - 1;
    truncated = true;
  }
  return { r0, c0, r1, c1, truncated, empty: isEmptySheet(sheet) };
}

function findSheet(
  workbook: WorkbookData,
  name?: string,
): { sheet: SheetData; index: number; missing: boolean } {
  const fallbackIndex = Math.min(
    Math.max(0, workbook.activeSheetIndex || 0),
    Math.max(0, workbook.sheets.length - 1),
  );
  if (name) {
    const needle = name.trim().toLowerCase();
    const index = workbook.sheets.findIndex((s) => s.name.trim().toLowerCase() === needle);
    if (index >= 0) return { sheet: workbook.sheets[index], index, missing: false };
    return { sheet: workbook.sheets[fallbackIndex], index: fallbackIndex, missing: true };
  }
  return { sheet: workbook.sheets[fallbackIndex], index: fallbackIndex, missing: false };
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

/** Project the requested range onto populated source coordinates before applying
 * the preview limits. Never iterate the empty rectangle between sparse cells. */
export function previewGrid(
  sheet: Pick<SheetData, "cells" | "merges">,
  fragment: ParsedFragment | undefined,
  maxRows: number,
  maxCols: number,
) {
  const range = fragment?.type === "sheetRange" ? fragment.range : undefined;
  const rowSet = new Set<number>();
  const colSet = new Set<number>();
  for (const key of Object.keys(sheet.cells)) {
    const cell = sheet.cells[key];
    if (!cellText(cell).trim() && !cell?.formula?.trim()) continue;
    const comma = key.indexOf(",");
    const row = Number(key.slice(0, comma));
    const col = Number(key.slice(comma + 1));
    if (range && (row < range.sr - 1 || row >= range.er || col < range.sc - 1 || (range.ec && col >= range.ec))) continue;
    rowSet.add(row);
    colSet.add(col);
  }
  const total = { rows: rowSet.size, cols: colSet.size };
  const bounds = computeSheetWindow({ rowCount: total.rows, colCount: total.cols }, undefined, maxRows, maxCols);
  const rows = [...rowSet].sort((a, b) => a - b).slice(0, bounds.r1 + 1);
  const cols = [...colSet].sort((a, b) => a - b).slice(0, bounds.c1 + 1);

  // HTML spans count visible cells. Keep original coordinates for axes, styles
  // and navigation, and translate only the merges into the compact grid.
  const rowIndex = new Map(rows.map((row, index) => [row, index]));
  const colIndex = new Map(cols.map((col, index) => [col, index]));
  const merges: MergeRange[] = [];
  for (const merge of sheet.merges ?? []) {
    const startRow = rowIndex.get(merge.startRow);
    const startCol = colIndex.get(merge.startCol);
    if (startRow === undefined || startCol === undefined) continue;
    let endRow = startRow;
    let endCol = startCol;
    while (rows[endRow + 1] <= merge.endRow) endRow++;
    while (cols[endCol + 1] <= merge.endCol) endCol++;
    merges.push({ startRow, startCol, endRow, endCol });
  }
  const layout = computeWindowMerges(merges, 0, 0, bounds.r1, bounds.c1);
  return { rows, cols, layout, total, truncated: bounds.truncated };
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
  // Source borders travel as custom properties so table skins can hide them
  // without fighting inline declarations (inline styles beat plain CSS).
  let hasBorder = false;
  const setBorder = (side: string, value: string | undefined): void => {
    if (!value) return;
    td.style.setProperty(`--omni-cell-border-${side}`, value);
    hasBorder = true;
  };
  setBorder("top", style.borderTop);
  setBorder("bottom", style.borderBottom);
  setBorder("left", style.borderLeft);
  setBorder("right", style.borderRight);
  if (hasBorder) td.dataset.hasBorder = "1";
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

  let wb: WorkbookData | null = workbook;
  ctx.registerDispose(() => {
    // Drop heavy references once the embed is disposed.
    wb = null;
  });

  let activeIndex = findSheet(workbook, fragmentSheetName(ctx.fragment)).index;

  let showSource = false;
  const capsule = ctx.root.createDiv({ cls: "omni-sheet-capsule" });
  const stage = ctx.stage;
  const view = { mode: ctx.plugin.settings.embeds.tableFitMode ?? "fit", expanded: false };
  let child: MarkdownRenderChild | undefined;
  ctx.registerDispose(() => {
    child?.unload();
    capsule.remove();
  });

  const renderInto = (): void => {
    if (ctx.isStale()) return;
    const book = wb;
    if (!book) return;
    child?.unload();
    const life = new MarkdownRenderChild(stage);
    child = life;
    life.load();
    life.register(() => {
      for (const button of Array.from(capsule.querySelectorAll("button"))) button.onclick = null;
    });
    stage.replaceChildren();
    capsule.replaceChildren();
    const identity = capsule.createSpan({ cls: "omni-sheet-file" });
    identity.title = ctx.file.path;
    setIcon(identity.createSpan(), iconNameForExt(ctx.file.extension));
    identity.createSpan({ text: ctx.file.name });
    const { axes } = mountGridChrome({ mode: "embed", showAxes: false });
    const sheet = book.sheets[activeIndex] ?? book.sheets[0];
    if (!sheet) {
      ctx.stage.appendChild(createNote(t("embedSheetNoData")));
      return;
    }

    const maxRows = ctx.plugin.settings.embeds.maxRows;
    const maxCols = ctx.plugin.settings.embeds.maxCols;
    // A sheet-scoped range fragment only applies while that sheet is active;
    // switching tabs must not clip the other sheets to the first sheet's range.
    const rangeSheet =
      ctx.fragment && ctx.fragment.type === "sheetRange" ? ctx.fragment.sheet : undefined;
    const fragmentApplies =
      !rangeSheet ||
      rangeSheet.trim().toLowerCase() === sheet.name.trim().toLowerCase();
    const { rows, cols, layout, total, truncated } = previewGrid(
      sheet,
      fragmentApplies ? ctx.fragment : undefined,
      maxRows,
      maxCols,
    );
    const requestedSheet = fragmentSheetName(ctx.fragment);
    const missingSheet =
      !!requestedSheet &&
      !book.sheets.some(
        (s) => s.name.trim().toLowerCase() === requestedSheet.trim().toLowerCase(),
      );

    const target: ParsedFragment = fragmentApplies && ctx.fragment?.type === "sheetRange"
      ? { ...ctx.fragment, sheet: sheet.name }
      : { type: "sheet", name: sheet.name, raw: sheet.name };
    const open = (event?: MouseEvent) => {
      const destination = sheetOpenDestination(event ? "tab" : ctx.plugin.settings.embeds.openMode ?? "tab", event);
      void openOfficeFile(ctx.plugin, ctx.file, target, destination);
    };
    let currentMenu: Menu | undefined;
    const trackMenu = (menu: Menu) => {
      currentMenu = menu;
      ctx.root.classList.add("omni-sheet-menu-open");
      menu.onHide(() => {
        if (menu !== currentMenu) return;
        currentMenu = undefined;
        ctx.root.classList.remove("omni-sheet-menu-open");
      });
    };
    life.register(() => currentMenu?.hide());
    let resize: (() => void) | undefined;
    if (book.sheets.length > 1) {
      embedDirectory(capsule, book.sheets.map(s => s.name), activeIndex, index => {
        activeIndex = index;
        view.expanded = false;
        renderInto();
        stage.scrollTo(0, 0);
      }, trackMenu);
    }
    const openButton = sheetButton(capsule, "file-output", t("embedOpenInTab"), open);
    openButton.classList.add("omni-sheet-open");
    life.registerDomEvent(openButton, "mousedown", event => {
      if (event.button === 1) event.preventDefault();
    });
    life.registerDomEvent(openButton, "auxclick", event => {
      if (event.button !== 1) return;
      event.preventDefault();
      event.stopPropagation();
      open(event);
    });
    sheetButton(capsule, "external-link", t("embedOpenExternally"), () => openFileExternally(ctx.plugin.app, ctx.file));
    if (ctx.editLink) {
      sheetButton(capsule, "lucide-code-2", t("sheetEditBlock"), ctx.editLink).classList.add("omni-sheet-edit");
    }
    sheetButton(capsule, "more-horizontal", t("sheetMore"), event => sheetMenu(event, menu => {
      trackMenu(menu);
      for (const option of ["fit", "original"] as const) {
        menu.addItem(item => item.setTitle(t(option === "fit" ? "tableFit" : "tableOriginal"))
          .setChecked(view.mode === option).onClick(() => { view.mode = option; resize?.(); }));
      }
      menu.addSeparator();
      menu.addItem(item => item.setTitle(t("appearanceMenuButton")).setIcon("palette")
        .onClick(() => showAppearanceMenu({ host: ctx.plugin, surface: "embed", event })));
      menu.addItem(item => item.setTitle(t("sheetHoverBars"))
        .setChecked(ctx.root.classList.contains("omni-sheet-hover-bars"))
        .onClick(() => { ctx.root.classList.toggle("omni-sheet-hover-bars"); }));
      menu.addItem(item => item.setTitle(t("sheetSource")).setChecked(showSource)
        .onClick(() => { showSource = !showSource; renderInto(); }));
    }));
    if (showSource) {
      const source = createNote([ctx.file.path, ctx.fragment?.raw].filter(Boolean).join(" · "));
      source.classList.add("omni-sheet-source");
      stage.appendChild(source);
    }

    if (missingSheet && requestedSheet) {
      ctx.stage.appendChild(createNote(t("embedSheetMissing", requestedSheet, sheet.name)));
    }
    if (!rows.length) {
      ctx.stage.appendChild(createNote(t("embedSheetNoData")));
      return;
    }

    const scroll = stage.createDiv({ cls: "omni-sheet-scaled" });
    const table = scroll.createEl("table", { cls: "sheet-table omni-table omni-embed-table" });

    const rowHeaderWidth = axes ? 44 : 0;
    const widths: Record<number, number> = {};
    let tableWidth = rowHeaderWidth;
    for (const c of cols) {
      const title = cellText(sheet.cells[cellKey(rows[0], c)]);
      const units = Array.from(title.slice(0, 48)).reduce((n, ch) => n + (ch.charCodeAt(0) > 255 ? 2 : 1), 0);
      widths[c] = Math.min(280, Math.max(68, sheet.colWidths[c] || 76, units * 7 + 12));
      tableWidth += widths[c];
    }
    // Sizes travel as custom properties so density/compact CSS can rescale
    // rows and columns without fighting inline layout values.
    ctx.root.style.setProperty("--omni-table-w", `${tableWidth}px`);
    life.register(() => ctx.root.style.removeProperty("--omni-table-w"));

    const colgroup = document.createElement("colgroup");
    if (axes) {
      const cornerCol = document.createElement("col");
      cornerCol.style.setProperty("--omni-col-w", `${rowHeaderWidth}px`);
      colgroup.appendChild(cornerCol);
    }
    for (const c of cols) {
      const col = document.createElement("col");
      col.style.setProperty("--omni-col-w", `${widths[c]}px`);
      colgroup.appendChild(col);
    }
    table.appendChild(colgroup);

    if (axes) {
      const thead = document.createElement("thead");
      const headRow = document.createElement("tr");
      const corner = document.createElement("th");
      corner.className = "sheet-corner-header";
      headRow.appendChild(corner);
      for (const c of cols) {
        const th = document.createElement("th");
        th.className = "sheet-col-header";
        th.textContent = colToLetter(c + 1);
        headRow.appendChild(th);
      }
      thead.appendChild(headRow);
      table.appendChild(thead);
    }
    const tbody = document.createElement("tbody");
    const above: (HTMLTableCellElement | undefined)[] = Array.from(table.tHead?.rows[0]?.cells ?? []).slice(1);
    for (const [ri, r] of rows.entries()) {
      const tr = document.createElement("tr");
      const height = sheet.rowHeights[r] || 24;
      tr.style.setProperty("--omni-row-h", `${height}px`);
      if (axes) {
        const rowHead = document.createElement("th");
        rowHead.className = "sheet-row-header";
        rowHead.textContent = String(r + 1);
        tr.appendChild(rowHead);
      }
      let nextColumn = 0;
      for (const [ci, c] of cols.entries()) {
        const key = cellKey(ri, ci);
        if (layout.covered.has(key)) continue;
        const td = document.createElement("td");
        td.className = "sheet-cell";
        td.dataset.row = String(r);
        td.dataset.col = String(c);
        td.style.setProperty("--omni-col-w", `${widths[c]}px`);
        const span = layout.spans.get(key);
        if (span) {
          if (span.colSpan > 1) td.colSpan = span.colSpan;
          if (span.rowSpan > 1) td.rowSpan = span.rowSpan;
        }
        if (ci + (span?.colSpan ?? 1) === cols.length) td.classList.add("omni-sheet-end");
        if (ri + (span?.rowSpan ?? 1) === rows.length) td.classList.add("omni-sheet-bottom");
        const cell = sheet.cells[cellKey(r, c)];
        styleCell(td, cell);
        // Only join edges with matching spans. A partial edge must not erase
        // a full stroke on an adjacent merged cell.
        if (td.dataset.hasBorder) {
          const left = tr.lastElementChild as HTMLTableCellElement | null;
          if (left?.rowSpan === td.rowSpan && ci === nextColumn) {
            joinCellBorder(td, left, "left");
          }
          if (above[ci]?.colSpan === td.colSpan) joinCellBorder(td, above[ci], "top");
        }
        nextColumn = ci + td.colSpan;
        above[ci] = td;
        if (td.colSpan > 1) above.fill(undefined, ci + 1, ci + td.colSpan);
        td.textContent = cellText(cell);
        td.title = td.textContent;
        tr.appendChild(td);
      }
      tbody.appendChild(tr);
    }
    table.appendChild(tbody);
    bindTableGestures(life, table, open);
    if (truncated) {
      const note = stage.createDiv({ cls: "omni-embed-note" });
      const text = note.createSpan();
      text.textContent = t(
        "embedTruncated",
        rows.length,
        cols.length,
        total.rows,
        total.cols,
      );
    }
    resize = bindSheetLayout(ctx, life, scroll, table, rows.length, view);
  };

  renderInto();
}

function fragmentSheetName(fragment: ParsedFragment | undefined): string | undefined {
  if (!fragment) return undefined;
  if (fragment.type === "sheet") return fragment.name;
  if (fragment.type === "sheetRange") return fragment.sheet;
  return undefined;
}

function createNote(text: string): HTMLElement {
  const note = document.createElement("div");
  note.className = "omni-embed-note";
  note.textContent = text;
  return note;
}

export function sheetOpenDestination(mode: EmbedSettings["openMode"], event?: MouseEvent): EmbedSettings["openMode"] {
  if (event?.button === 1) return "tab";
  if (!event?.ctrlKey && !event?.metaKey) return mode;
  return event.altKey || mode !== "current" ? "split" : "tab";
}

function bindTableGestures(life: MarkdownRenderChild, table: HTMLTableElement, open: () => void): void {
  let start: { x: number; y: number } | undefined;
  let dragged = false;
  life.registerDomEvent(table, "mousedown", event => {
    if (event.button !== 0) return;
    // The second press selects a word natively. Check for an existing selection
    // before that happens, so a normal double-click still opens the sheet.
    if (event.detail === 1) dragged = false;
    const selection = table.ownerDocument.getSelection();
    if (event.detail === 2 && selection && !selection.isCollapsed && selection.containsNode(table, true)) dragged = true;
    start = { x: event.clientX, y: event.clientY };
  });
  life.registerDomEvent(table, "mousemove", event => {
    if (start && (event.buttons & 1) && Math.hypot(event.clientX - start.x, event.clientY - start.y) > 4) dragged = true;
  });
  life.registerDomEvent(table, "dblclick", event => {
    const target = event.target as HTMLElement;
    if (event.button !== 0 || dragged || !target.closest("tbody td") || target.closest("button, a, input")) return;
    event.stopPropagation();
    open();
  });
}

function bindSheetLayout(
  ctx: EmbedRenderContext,
  life: MarkdownRenderChild,
  scroll: HTMLElement,
  table: HTMLTableElement,
  rows: number,
  view: { mode: EmbedSettings["tableFitMode"]; expanded: boolean },
): () => void {
  const { stage } = ctx;
  const toggle = ctx.root.createEl("button", { cls: "omni-sheet-fold", type: "button" });
  toggle.hidden = true;
  const arrow = toggle.createSpan();
  setIcon(arrow, "chevron-down");
  const label = toggle.createSpan();
  toggle.createSpan({ cls: "omni-sheet-count", text: t("sheetRowCount", rows) });
  life.register(() => {
    toggle.remove();
    ctx.root.classList.remove("omni-more-rows");
  });
  const fixed = Boolean(ctx.root.style.height || ctx.root.style.maxHeight);
  ctx.root.classList.toggle("omni-sheet-fixed", fixed);
  const limit = ctx.plugin.settings.embeds.embedMaxHeight || 420;
  const updateLayout = () => {
    const available = stage.clientWidth;
    const width = table.offsetWidth;
    if (!available || !width) return;
    const scale = view.mode === "fit" ? Math.max(0.7, Math.min(1, available / width)) : 1;
    const height = Math.ceil(table.offsetHeight * scale);
    // Avoid an extra pixel when dividing and multiplying back to the viewport width.
    const layoutWidth = scale === available / width ? available : Math.ceil(width * scale);
    const wide = layoutWidth > available;
    table.style.transform = `scale(${scale})`;
    scroll.style.width = `${layoutWidth}px`;
    scroll.style.height = `${height}px`;
    stage.classList.toggle("omni-sheet-wide", wide);
    stage.style.overflowX = wide ? "auto" : "hidden";
    const foldable = !fixed && height > limit;
    const folded = foldable && !view.expanded;
    ctx.root.classList.toggle("omni-more-rows", folded);
    stage.style.maxHeight = folded ? `${limit}px` : "inherit";
    toggle.hidden = !foldable;
    if (foldable) {
      toggle.setAttribute("aria-expanded", String(view.expanded));
      label.textContent = view.expanded ? t("sheetCollapse") : t("sheetExpand");
    }
  };
  life.registerDomEvent(toggle, "click", event => {
    event.preventDefault();
    event.stopPropagation();
    view.expanded = !view.expanded;
    updateLayout();
    if (!view.expanded) ctx.root.scrollIntoView({ block: "nearest" });
  });
  const win = stage.ownerDocument.defaultView;
  let frame = 0;
  const resize = () => {
    if (!win || frame) return;
    frame = win.requestAnimationFrame(() => {
      frame = 0;
      if (!ctx.isStale()) updateLayout();
    });
  };
  const observer = new ResizeObserver(resize);
  observer.observe(stage);
  observer.observe(table);
  life.register(() => {
    observer.disconnect();
    if (frame) win?.cancelAnimationFrame(frame);
  });
  updateLayout();
  return resize;
}
