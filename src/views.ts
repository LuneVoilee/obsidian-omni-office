import { mountDocumentEditor } from "./core/document-editor";
import { DEFAULT_SETTINGS } from "./settings";
import { bindSheetMenu } from "./core/sheet-context-menu";
import { DataTools } from "./core/sheet-data-ui";
import { sortedCells, type Area, type Level } from "./core/sheet-data";
import { Notice } from "obsidian";
import { getCurrentLanguage } from "./i18n";
import type { BeautyAction } from "./core/sheet-beauty";
import { borderChanges, borderRange, type BorderChoice } from "./core/sheet-borders";
import { SelectionGrid } from "./core/sheet-selection";
import { bindSheetKeys } from "./core/sheet-keys";
import { SheetToolbar, SheetTabs } from "./core/sheet-editor";
import { mountGridChrome } from "./core/sheet-ui";
import type { TFile, WorkspaceLeaf } from "obsidian";
import { DocxView, VIEW_TYPE_DOCX } from "../vendor/office-suite/src/presentation/docx/docx-view";
import { VIEW_TYPE_SHEET } from "../vendor/office-suite/src/presentation/spreadsheet/spreadsheet-view";
import { PptxView, VIEW_TYPE_PPTX } from "../vendor/office-suite/src/presentation/pptx/pptx-view";
import { PdfView, VIEW_TYPE_PDF } from "../vendor/office-suite/src/presentation/pdf/pdf-view";
import { ReloadableSpreadsheetView } from "./core/sheet-reload";
import type OmniOfficePlugin from "./main";

export type EditorKind = "docx" | "sheet" | "pptx" | "pdf";

/** Shared host hooks implemented by every wrapped editor view. */
export interface HostedEditorView {
  contentEl: HTMLElement;
  applyHostAppearance(): void;
}

/**
 * Host wrappers add appearance controls, paper preferences and spreadsheet
 * conflict resolution without modifying the Office Suite engine.
 */
export class OmniDocxView extends DocxView implements HostedEditorView {
  private disposeEditor?: () => void;

  async onClose(): Promise<void> {
    this.disposeEditor?.();
    this.disposeEditor = undefined;
    await super.onClose();
  }

  private readonly host: OmniOfficePlugin;
  private ready = false;

  constructor(leaf: WorkspaceLeaf, host: OmniOfficePlugin) {
    super(leaf);
    this.host = host;
    this.paperTheme = host.settings.appearance.defaultPaper === "dark" ? "dark" : "light";
  }

  async onLoadFile(file: TFile): Promise<void> {
    this.disposeEditor?.();
    this.disposeEditor = undefined;
    await super.onLoadFile(file);
    this.ready = true;
    this.host.decorateEditorView(this, "docx");
    this.disposeEditor = mountDocumentEditor(this.contentEl, "docx", this.host, this.editorView);
  }

  async onUnloadFile(file: TFile): Promise<void> {
    this.disposeEditor?.();
    this.disposeEditor = undefined;
    this.ready = false;
    await super.onUnloadFile(file);
  }

  setPaperTheme(theme: "light" | "dark"): void {
    super.setPaperTheme(theme);
    if (this.ready) this.host.onViewPaperToggle(this, theme);
  }

  applyHostAppearance(): void {
    const paper = this.host.settings.appearance.defaultPaper;
    super.setPaperTheme(paper === "dark" ? "dark" : "light");
    this.host.decorateEditorView(this, "docx");
  }
}

export class OmniSpreadsheetView extends ReloadableSpreadsheetView implements HostedEditorView {
  private readonly selection = new SelectionGrid();
  private readonly data: DataTools;
  private readonly controls: SheetToolbar;
  private readonly sheetTabs: SheetTabs;

  constructor(leaf: WorkspaceLeaf, private readonly host: OmniOfficePlugin) {
    super(leaf);
    this["grid"] = this.selection;
    this.selection.refreshFilter = () => this["renderGrid"]();
    const data = this.data = new DataTools(this.app, this.selection, () => this.currentSheet, () => {
      this["renderGrid"]();
      this["gridContainerEl"]?.focus({ preventScroll: true });
    }, (area, levels, header) => this.sortRows(area, levels, header));
    bindSheetKeys(this.contentEl, this.selection, this, () => this.currentSheet, () => host.settings.sheetKeys, step => {
      const book = this.workbook;
      if (!book) return;
      for (let i = (book.activeSheetIndex ?? 0) + step; book.sheets[i]; i += step) {
        const doc = this.xlsxDoc;
        if (doc && "visible" in doc && typeof doc.visible === "function" && !doc.visible(book.sheets[i].id)) continue;
        this.onSelectSheet(i);
        break;
      }
    }, () => { if (!this.readOnly) data.toggleFilter(); });
    // Use the engine's existing delegates, including on conflict recovery rebuilds.
    this.controls = new SheetToolbar(this.contentEl, host, choice => this.applyBorder(choice), data);
    this.selection.onFormat = format => this.controls.updateFormat?.(format);
    this.sheetTabs = new SheetTabs(this.app, this.selection.zoom);
    mountGridChrome({ mode: "editor", install: () => {
      this["toolbar"] = this.controls;
      this["tabs"] = this.sheetTabs;
    } });
    this.registerEvent(this.app.workspace.on("css-change", () => {
      if (this.workbook && host.settings.appearance.sheetFollowTheme) this.applyHostAppearance();
    }));
  }

  async onLoadFile(file: TFile): Promise<void> {
    await super.onLoadFile(file);
    if (this.workbook) this.onSheetRestored();
  }

  override canEdit(row = this.selection.activeCell.row, col = this.selection.activeCell.col, r2 = row, c2 = col) {
    const hidden = this.selection.hiddenRows;
    if (hidden?.size) {
      for (let r = Math.min(row,r2); r <= Math.max(row,r2); r++) if (hidden.has(r)) {
        new Notice(getCurrentLanguage() === "zh" ? "选区包含筛选隐藏的行，请先清除筛选。" : "Clear the filter before editing hidden rows.");
        return false;
      }
    }
    return super.canEdit(row,col,r2,c2);
  }

  override onCopy() {
    const hidden = this.selection.hiddenRows;
    if (!hidden?.size) return super.onCopy();
    const { startRow, endRow, startCol, endCol } = this.selection.selectionRange;
    if (this["tooLarge"](startRow,endRow,startCol,endCol)) return;
    const rows: string[] = [];
    for (let r = Math.min(startRow,endRow); r <= Math.max(startRow,endRow); r++) {
      if (hidden.has(r)) continue;
      const values: string[] = [];
      for (let c = Math.min(startCol,endCol); c <= Math.max(startCol,endCol); c++) {
        const cell = this.currentSheet.cells[`${r},${c}`];
        values.push(cell?.formula ?? String(cell?.value ?? ""));
      }
      rows.push(values.join("\t"));
    }
    void navigator.clipboard.writeText(rows.join("\n"));
  }

  override onClear() {
    const hidden = this.selection.hiddenRows;
    if (!hidden?.size) return super.onClear();
    if (!this.workbook) return;
    const { startRow, endRow, startCol, endCol } = this.selection.selectionRange;
    if (!super.canEdit(startRow,startCol,endRow,endCol)) return;
    const cells = this.currentSheet.cells;
    const keys = Object.keys(cells).filter(key => {
      const [r,c] = key.split(",").map(Number);
      return !hidden.has(r) && r >= Math.min(startRow,endRow) && r <= Math.max(startRow,endRow)
        && c >= Math.min(startCol,endCol) && c <= Math.max(startCol,endCol);
    });
    if (!keys.length) return;
    this["history"].capture(this.workbook,"cells",keys);
    for (const key of keys) delete cells[key];
    this["changed"](keys);
    this["renderGrid"]();
    this["scheduleSave"]();
  }

  private sortRows(area: Area, levels: Level[], header: boolean) {
    if (this.readOnly || !this.workbook) return false;
    const sheet = this.currentSheet;
    const { top, bottom, left, right } = area;
    const first = top + Number(header);
    if (this["tooLarge"](first,bottom,left,right) || !super.canEdit(first,left,bottom,right)) return false;
    if (sheet.merges?.some(m => m.startRow <= bottom && m.endRow >= first && m.startCol <= right && m.endCol >= left)) {
      new Notice(getCurrentLanguage() === "zh" ? "请先取消排序区域内的合并单元格。" : "Unmerge the cells in the sort range first.");
      return false;
    }
    const changes = sortedCells(sheet,area,levels,header);
    if (!changes.size) {
      const zh = getCurrentLanguage() === "zh";
      new Notice(first >= bottom ? (zh ? "可排序的数据不足两行，请检查标题和选区。" : "Check the header and range. Fewer than two data rows.")
        : (zh ? "数据已符合所选顺序，相同值保留原顺序。" : "Already in order. Equal values keep their positions."));
      return true;
    }
    const keys = [...changes.keys()];
    this["history"].capture(this.workbook, "cells", keys);
    for (const [key, cell] of changes) {
      if (cell) sheet.cells[key] = cell;
      else delete sheet.cells[key];
    }
    this["changed"](keys);
    this["scheduleSave"]();
    return true;
  }

  onBeautify(action: BeautyAction) {
    if (!this.workbook || this.readOnly || !this["gridContainerEl"]) return;
    const sheet = this.currentSheet, selection = this.selection.selectionRange;
    const single = selection.startRow === selection.endRow && selection.startCol === selection.endCol;
    const range = borderRange(sheet, selection, single ? "table" : "all") ?? borderRange(sheet, selection, "all");
    if (!range) return;
    const { top, bottom, left, right } = range;
    if (this["tooLarge"](top, bottom, left, right) || !this.canEdit(top, left, bottom, right)) return;
    const history = this["history"];
    if (typeof action === "function") {
      const keys: string[] = [];
      for (let r = top; r <= bottom; r++) for (let c = left; c <= right; c++) keys.push(`${r},${c}`);
      history.capture(this.workbook, "cells", keys);
      const anchors = new Map(sheet.merges?.map(m => [`${m.startRow},${m.startCol}`, m]));
      for (let r = top; r <= bottom; r++) for (let c = left; c <= right; c++) {
        const key = `${r},${c}`, merge = anchors.get(key);
        const cell = sheet.cells[key] ??= {};
        cell.style = { ...cell.style, ...action(r - top, c - left, (merge?.endRow ?? r) === bottom, (merge?.endCol ?? c) === right) };
      }
    } else {
      const fit = Math.floor((this["gridContainerEl"].clientWidth - this.selection.rowHeaderWidth - 3) / (right - left + 1));
      const [width, height] = { compact: [76, 21], medium: [104, 27], loose: [144, 36], fit: [Math.max(30, fit), 0] }[action];
      if (height) history.capture(this.workbook);
      else history.capture(this.workbook, "colWidths", Array.from({ length: right - left + 1 }, (_, i) => String(left + i)));
      for (let c = left; c <= right; c++) sheet.colWidths[c] = width;
      if (height) for (let r = top; r <= bottom; r++) sheet.rowHeights[r] = height;
    }
    this["renderGrid"]();
    this["scheduleSave"]();
  }

  private applyBorder(choice: BorderChoice) {
    if (!this.workbook || this.readOnly) return;
    const sheet = this.currentSheet;
    const range = borderRange(sheet, this.selection.selectionRange, choice);
    if (!range) return;
    const { top, bottom, left, right } = range;
    if (this["tooLarge"](top, bottom, left, right) || !this.canEdit(top, left, bottom, right)) return;
    const changes = borderChanges(sheet, range, choice);
    if (!changes.size) return;
    if (sheet.arrays?.length) {
      for (const key of changes.keys()) {
        const [r, c] = key.split(",").map(Number);
        if ((r < top || r > bottom || c < left || c > right) && !this.canEdit(r, c)) return;
      }
    }
    this["history"].capture(this.workbook, "cells", [...changes.keys()]);
    for (const [key, cell] of changes) sheet.cells[key] = cell;
    this["renderGrid"]();
    this["scheduleSave"]();
  }

  private disposeControls() {
    this.controls.dispose();
    this.sheetTabs.dispose();
  }

  async onUnloadFile(file: TFile): Promise<void> {
    try { await super.onUnloadFile(file); } finally { this.disposeControls(); }
  }

  async onClose(): Promise<void> {
    try { await super.onClose(); } finally { this.disposeControls(); }
  }

  protected override onSheetRestored(): void {
    this.applyHostAppearance();
    const grid = this["gridContainerEl"];
    if (grid) this.selection.bindHeaders(grid, () => this.currentSheet, this);
    if (grid && !this.readOnly) bindSheetMenu(grid, this.app, this.selection, this, this.data);
  }

  applyHostAppearance(): void {
    const { sheetFollowTheme, defaultPaper, rowHeaderWidth = DEFAULT_SETTINGS.appearance.rowHeaderWidth,
      columnHeaderHeight = DEFAULT_SETTINGS.appearance.columnHeaderHeight } = this.host.settings.appearance;
    this.selection.rowHeaderWidth = rowHeaderWidth;
    this.selection.columnHeaderHeight = columnHeaderHeight;
    this.contentEl.setCssProps({
      "--omni-row-header-width": `${rowHeaderWidth}px`,
      "--omni-column-header-height": `${columnHeaderHeight}px`,
    });
    const dark = this.contentEl.ownerDocument.body.classList.contains("theme-dark");
    const paper = sheetFollowTheme ? (dark ? "dark" : "light") : defaultPaper;
    super.setTheme(paper === "dark" ? "dark" : "light");
    this.host.decorateEditorView(this, "sheet");
    this.contentEl.dataset.omniPaper = paper;
    this.contentEl.dataset.omniFollow = sheetFollowTheme ? "on" : "off";
  }
}

export class OmniPptxView extends PptxView implements HostedEditorView {
  private disposeEditor?: () => void;

  async onClose(): Promise<void> {
    this.disposeEditor?.();
    this.disposeEditor = undefined;
    await super.onClose();
  }

  private readonly host: OmniOfficePlugin;

  constructor(leaf: WorkspaceLeaf, host: OmniOfficePlugin) {
    super(leaf, host.officeHost);
    this.host = host;
  }

  async onOpen(): Promise<void> {
    await super.onOpen();
    this.host.decorateEditorView(this, "pptx");
    this.disposeEditor = mountDocumentEditor(this.contentEl, "pptx", this.host);
  }

  async onLoadFile(file: TFile): Promise<void> {
    await super.onLoadFile(file);
    this.host.decorateEditorView(this, "pptx");
  }

  applyHostAppearance(): void {
    this.host.decorateEditorView(this, "pptx");
  }
}

export class OmniPdfView extends PdfView implements HostedEditorView {
  private disposeEditor?: () => void;

  async onClose(): Promise<void> {
    this.disposeEditor?.();
    this.disposeEditor = undefined;
    await super.onClose();
  }

  private readonly host: OmniOfficePlugin;

  constructor(leaf: WorkspaceLeaf, host: OmniOfficePlugin) {
    super(leaf, host.officeHost);
    this.host = host;
  }

  async onLoadFile(file: TFile): Promise<void> {
    this.disposeEditor?.();
    this.disposeEditor = undefined;
    await super.onLoadFile(file);
    this.syncPaperToReaderTheme();
    this.host.decorateEditorView(this, "pdf");
    this.disposeEditor = mountDocumentEditor(this.contentEl, "pdf", this.host);
  }

  applyHostAppearance(): void {
    this.syncPaperToReaderTheme();
    this.host.decorateEditorView(this, "pdf");
  }

  async onUnloadFile(file: TFile): Promise<void> {
    this.disposeEditor?.();
    this.disposeEditor = undefined;
    await super.onUnloadFile(file);
  }

  /** Mirror the host paper preference onto the PDF reader theme state. */
  private syncPaperToReaderTheme(): void {
    const paper = this.host.settings.appearance.defaultPaper;
    const select = this.contentEl.querySelector<HTMLSelectElement>(".pdf-toolbar-theme-select");
    if (select) select.value = paper;
    if (this.readerTheme !== paper || !this.contentEl.classList.contains(`pdf-theme-${paper}`)) {
      this.onThemeChanged(paper);
    }
  }
}

export { VIEW_TYPE_DOCX, VIEW_TYPE_SHEET, VIEW_TYPE_PPTX, VIEW_TYPE_PDF };
