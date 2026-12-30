import { saveFailure } from "../../../../../src/core/save-failure";
import { restructure, type Shift } from "../../../../../src/formula/structure";
import { FormulaTools, Feedback, confirmDelete, incomplete } from "../../../../../src/formula/editor";
import { locked } from "../../../../../src/formula/ooxml";
import { t } from "../../../../../src/i18n";
import { coordToA1 } from "../../domain/spreadsheet/models/coordinates";
import { FileSession } from "../common/file-session";
import { FileView, TFile, WorkspaceLeaf, Notice } from "obsidian";
import {
  WorkbookData,
  SheetData,
  CellCoord,
  CellRange,
  CellStyle,
  cellEditText,
  cellKey,
  formatCellValue,
  evaluateSheetFormulas,
  parseCSV,
  defaultCsvService,
  parseNumericCell,
  serializeCSV,
  insertCsvRow,
  deleteCsvRow,
  insertCsvColumn,
  deleteCsvColumn,
} from "../../domain/spreadsheet";
import { XlsxDocument } from "../../infrastructure/spreadsheet/xlsx-document";
import { SpreadsheetHistory } from "./spreadsheet-history";
import { FormulaBar, FormulaBarDelegate } from "./formula-bar";
import { SpreadsheetTabs, SpreadsheetTabsDelegate } from "./spreadsheet-tabs";
import { SpreadsheetGrid, SpreadsheetGridDelegate } from "./spreadsheet-grid";
import { SpreadsheetToolbar, SpreadsheetToolbarDelegate } from "./spreadsheet-toolbar";
import type { ViewFragment } from "../view-fragment";

export const VIEW_TYPE_SHEET = "spreadsheet-editor-view";

/**
 * Apply user input to a cell without losing identifier text or numeric
 * precision: only numbers that survive an IEEE-754 round-trip become numeric.
 */
function applyEditedValue(sheet: SheetData, key: string, rawValue: string, csv: boolean): void {
  if (!sheet.cells[key]) sheet.cells[key] = {};
  const cell = sheet.cells[key];
  delete cell.excelCache;
  delete cell.error; delete cell.cached; delete cell.shared;
  cell.raw = undefined;
  cell.rawSource = undefined;
  const text = cell.style?.numberFormat === "@" || cell.style?.numberFormat === "text";
  if (text || rawValue.startsWith("'")) {
    cell.formula = undefined;
    cell.value = cell.formatted = rawValue.startsWith("'") ? rawValue.slice(1) : rawValue;
    if (csv) cell.raw = cell.value;
  } else if (!csv && /^(true|false)$/i.test(rawValue)) {
    cell.formula = undefined;
    cell.value = rawValue.toUpperCase() === "TRUE";
    cell.formatted = formatCellValue(cell.value);
  } else if (rawValue.startsWith("=")) {
    cell.formula = rawValue;
    cell.value = undefined;
    cell.formatted = undefined;
  } else {
    cell.formula = undefined;
    const num = parseNumericCell(rawValue);
    cell.value = num !== null ? num : rawValue;
    cell.formatted = num !== null && cell.style?.numberFormat ? formatCellValue(num, cell.style.numberFormat) : rawValue;
    // Keep the exact user input for CSV/TSV round-trips (e.g. "1.50", "00123").
    if (csv) cell.raw = rawValue;
  }
}

export class SpreadsheetView
  extends FileView
  implements FormulaBarDelegate, SpreadsheetTabsDelegate, SpreadsheetGridDelegate, SpreadsheetToolbarDelegate
{
  allowNoFile = false;
  workbook: WorkbookData | null = null;
  xlsxDoc: XlsxDocument | null = null;
  isCsv = false;
  dirty = false;
  readOnly = false;
  paperTheme: "light" | "dark" = "light";

  private history = new SpreadsheetHistory();
  private toolbar = new SpreadsheetToolbar();
  private tools?:FormulaTools;
  private feedback=new Feedback();
  private formulaBar = new FormulaBar();
  private grid = new SpreadsheetGrid();
  private tabs = new SpreadsheetTabs();

  private toolbarEl: HTMLElement | null = null;
  private formulaBarEl: HTMLElement | null = null;
  private gridContainerEl: HTMLElement | null = null;
  private bottomTabBarEl: HTMLElement | null = null;
  private saveTimer: number | null = null;
  private pendingFragment: ViewFragment | null = null;
  private readonly session = new FileSession();
  private saveChain: Promise<void> = Promise.resolve();
  private editRevision = 0;
  private disposed = false;

  constructor(leaf: WorkspaceLeaf) {
    super(leaf);
  }

  getViewType(): string {
    return VIEW_TYPE_SHEET;
  }

  getIcon(): string {
    return "table";
  }

  getDisplayText(): string {
    return this.file?.basename ?? "Spreadsheet";
  }

  canAcceptExtension(extension: string): boolean {
    return extension === "xlsx" || extension === "csv" || extension === "tsv";
  }

  async onLoadFile(file: TFile): Promise<void> {
    const token = this.session.invalidate();
    if (this.workbook) await this.cleanupSession(true);
    if (!this.session.current(token)) return;
    this.contentEl.empty();
    this.contentEl.addClass("docx-editor-root", "sheet-editor-root");

    const status = this.contentEl.createDiv({ cls: "docx-editor-status", text: "Loading spreadsheet..." });

    // Recompute read-only state from the newly loaded file; it must never
    // inherit the previous file's restricted status.
    this.readOnly = false;
    this.workbook = null;
    this.xlsxDoc = null;
    this.isCsv = file.extension === "csv" || file.extension === "tsv";

    try {
      if (this.isCsv) {
        const text = await this.app.vault.read(file);
        if (!this.session.current(token)) return;
        this.session.opened(file, text);
        this.workbook = parseCSV(text, file.extension === "tsv" ? "\t" : undefined);
      } else {
        const bytes = await this.app.vault.readBinary(file);
        const doc = await XlsxDocument.load(bytes,true);
        if (!this.session.current(token)) {doc.destroy();return;}
        this.xlsxDoc = doc;
        this.session.opened(file, bytes);
        this.workbook = this.xlsxDoc.getWorkbookData();
        const reasons = this.xlsxDoc.getReadOnlyReasons();
        if (reasons.length > 0) {
          this.readOnly = true;
          new Notice(t("hfReadOnly",file.name,reasons[0]));
        }
      }
    } catch (err) {
      status.setText(`Could not open this spreadsheet: ${(err as Error).message}`);
      console.error(err);
      return;
    }

    this.dirty = false;
    this.editRevision = 0;
    this.disposed = false;
    this.grid.readOnly = this.readOnly;
    status.remove();
    try { this.buildUI(); }
    catch(error){this.releaseSession();throw error;}
    this.setTheme(this.paperTheme);
    window.addEventListener("blur", this.onWindowBlur);

    if (this.pendingFragment) {
      const pending = this.pendingFragment;
      this.pendingFragment = null;
      this.applyFragment(pending);
    }
  }

  /** Obsidian hands wikilink subpaths (including eState subpaths) to the view here. */
  setEphemeralState(state: { subpath?: string; [key: string]: unknown } | null | undefined): void {
    const subpath = typeof state?.subpath === "string" ? state.subpath : "";
    if (!subpath) return;
    this.handleSubpath(subpath);
  }

  private handleSubpath(subpath: string): void {
    let decoded = subpath;
    try {
      decoded = decodeURIComponent(subpath);
    } catch {
      /* keep raw */
    }
    const raw = decoded.replace(/^#+/, "").trim();
    if (!raw) return;
    const bang = raw.lastIndexOf("!");
    let sheet: string | undefined;
    let ref = raw;
    if (bang > 0) {
      sheet = raw.slice(0, bang).trim();
      ref = raw.slice(bang + 1).trim();
    }
    const sheetByName =
      !sheet &&
      !!this.workbook &&
      this.workbook.sheets.some((s) => s.name.trim().toLowerCase() === raw.toLowerCase());
    if (sheetByName) {
      this.applyFragment({ type: "sheet", name: raw });
      return;
    }
    // Excel columns are at most three letters (XFD), so names such as
    // "Sheet2" are not mistaken for cell addresses.
    const cellRange = /^([A-Za-z]{1,3})(\d+)(?::([A-Za-z]{1,3})(\d+))?$/.exec(ref);
    if (cellRange) {
      const sc = this.columnIndex(cellRange[1]);
      const sr = parseInt(cellRange[2], 10);
      const ec = cellRange[3] ? this.columnIndex(cellRange[3]) : sc;
      const er = cellRange[4] ? parseInt(cellRange[4], 10) : sr;
      if (sc >= 1 && sc <= 16384 && sr >= 1 && ec >= 1 && ec <= 16384 && er >= 1) {
        this.applyFragment({
          type: "sheetRange",
          sheet,
          range: { sc, sr, ec, er },
          isRowForm: false,
        });
        return;
      }
    }
    const rowRange = /^(\d+)(?::(\d+))?$/.exec(ref);
    if (rowRange) {
      const sr = parseInt(rowRange[1], 10);
      const er = rowRange[2] ? parseInt(rowRange[2], 10) : sr;
      if (sr >= 1 && er >= 1) {
        this.applyFragment({
          type: "sheetRange",
          sheet,
          range: { sc: 1, sr, ec: 0, er },
          isRowForm: true,
        });
        return;
      }
    }
    this.applyFragment({ type: "sheet", name: raw });
  }

  private columnIndex(letters: string): number {
    let n = 0;
    for (const ch of letters.toUpperCase()) {
      n = n * 26 + (ch.charCodeAt(0) - 64);
    }
    return n;
  }

  /** Jump to a sheet / cell range requested by an embed deep link. */
  applyFragment(fragment: ViewFragment): void {
    if (!this.workbook) {
      this.pendingFragment = fragment;
      return;
    }
    const findSheetIndex = (name: string): number => {
      const needle = name.trim().toLowerCase();
      return this.workbook!.sheets.findIndex((s) => s.name.trim().toLowerCase() === needle);
    };
    if (fragment.type === "sheet") {
      const idx = findSheetIndex(fragment.name);
      if (idx >= 0) this.onSelectSheet(idx);
      return;
    }
    if (fragment.type === "sheetRange") {
      if (fragment.sheet) {
        const idx = findSheetIndex(fragment.sheet);
        if (idx >= 0 && idx !== (this.workbook.activeSheetIndex || 0)) this.onSelectSheet(idx);
      }
      const sheet = this.currentSheet;
      const maxRow = Math.max(0, sheet.rowCount - 1);
      const maxCol = Math.max(0, sheet.colCount - 1);
      const r0 = Math.max(0, Math.min(maxRow, fragment.range.sr - 1));
      const c0 = Math.max(0, Math.min(maxCol, fragment.range.sc - 1));
      const r1 = Math.max(r0, Math.min(maxRow, fragment.range.er - 1));
      const c1 = Math.max(c0, Math.min(maxCol, (fragment.range.ec > 0 ? fragment.range.ec : sheet.colCount) - 1));
      this.grid.selectionRange = { startRow: r0, startCol: c0, endRow: r1, endCol: c1 };
      this.grid.selectCell(r0, c0, sheet, true);
      this.grid.selectionRange = { startRow: r0, startCol: c0, endRow: r1, endCol: c1 };
      this.grid.updateSelectionHighlights();
      this.updateFormulaBar();
      const td = this.gridContainerEl?.querySelector(
        `td[data-row="${r0}"][data-col="${c0}"]`
      ) as HTMLElement | null;
      td?.scrollIntoView({ block: "center", inline: "center" });
    }
  }

  private onWindowBlur = () => {
    if (this.dirty) void this.saveNow();
  };

  async onUnloadFile(file: TFile): Promise<void> {
    this.session.invalidate();
    await this.cleanupSession(true);
  }

  async onClose(): Promise<void> {
    this.session.invalidate();
    await this.cleanupSession(true);
  }

  private async cleanupSession(flush: boolean): Promise<void> {
    this.onFormulaBlur();
    this.grid.commitEdit();
    if (this.saveTimer) window.clearTimeout(this.saveTimer);
    this.saveTimer = null;
    await this.session.close(this.app.vault, this.file, () => flush && this.dirty,
      () => this.editRevision, () => this.saveNow(), () => this.releaseSession());
  }

  private releaseSession(): void {
    if (this.saveTimer) window.clearTimeout(this.saveTimer);
    this.saveTimer = null;
    window.removeEventListener("blur", this.onWindowBlur);
    this.disposed = true;
    this.grid.destroy();
    this.history.clear();
    this.tools?.destroy(); this.tools=undefined;
    this.xlsxDoc?.destroy();
    this.workbook = null;
    this.xlsxDoc = null;
    this.dirty = false;
  }

  get currentSheet(): SheetData {
    if (!this.workbook || !this.workbook.sheets.length) {
      return {
        id: "sheet1",
        name: "Sheet1",
        cells: {},
        rowCount: 40,
        colCount: 26,
        colWidths: {},
        rowHeights: {},
      };
    }
    return this.workbook.sheets[this.workbook.activeSheetIndex || 0] || this.workbook.sheets[0];
  }

  private buildUI(): void {
    this.contentEl.empty();

    // 1. Toolbar
    this.toolbarEl = this.contentEl.createDiv({ cls: "docx-editor-toolbar sheet-toolbar" });
    this.toolbar.build(this.toolbarEl, this);

    // 2. Formula Bar (fx)
    this.formulaBarEl = this.contentEl.createDiv({ cls: "sheet-formula-bar" });
    this.formulaBar.build(this.formulaBarEl, this);
    this.feedback=new Feedback();
    if(!this.isCsv && this.workbook && this.contentEl.querySelector(".sheet-formula-input"))this.tools=new FormulaTools(this.contentEl,{
      book:this.workbook,active:()=>this.grid.activeCell,canWrite:()=>this.tools?.editing||this.canEdit(),
      select:(index,cell)=>{if(!this.workbook)return;this.workbook.activeSheetIndex=index;this.renderGrid();this.renderTabs();this.onAddressEnter(cell);},
      cancel:()=>{this.formulaDraft=undefined;},commit:()=>this.onFormulaBlur(),
      change:value=>this.onFormulaInput(value),invalid:()=>this.invalid(),valid:value=>this.valid(value)
    });

    // 3. Grid View Area
    this.gridContainerEl = this.contentEl.createDiv({ cls: "sheet-grid-container" });
    this.renderGrid();

    // 4. Bottom Tab Bar
    this.bottomTabBarEl = this.contentEl.createDiv({ cls: "sheet-tab-bar" });
    this.renderTabs();
  }

  private renderGrid(): void {
    if (!this.gridContainerEl) return;
    this.grid.readOnly = this.readOnly;
    this.grid.render(this.gridContainerEl, this.currentSheet, this, this.workbook ?? undefined);
    this.updateFormulaBar();
  }

  private renderTabs(): void {
    if (!this.bottomTabBarEl || !this.workbook) return;
    this.tabs.render(this.bottomTabBarEl, this.workbook, this, { allowAddSheet: !this.isCsv });
  }

  private updateFormulaBar(): void {
    const cell = this.currentSheet.cells[cellKey(this.grid.activeCell.row, this.grid.activeCell.col)];
    if(this.tools?.editing)return;
    this.formulaBar.update(this.grid.activeCell, cell);
    this.tools?.update(!!cell?.cached);
  }

  // --- FORMULA BAR DELEGATE ---

  onAddressEnter(coord: CellCoord): void {
    this.grid.selectCell(coord.row, coord.col, this.currentSheet);
    this.updateFormulaBar();
  }

  private formulaDraft?: { row: number; col: number; value: string };

  private writable():boolean {
    return !this.readOnly||this.feedback.warn(t('hfReadOnly',this.currentSheet.name,this.xlsxDoc?.getReadOnlyReasons()[0]??''));
  }
  canEdit(row=this.grid.activeCell.row,col=this.grid.activeCell.col,r2=row,c2=col):boolean {
    if(!this.writable())return false;
    const area=locked(this.currentSheet,row,col,r2,c2);
    return !area||this.feedback.warn(t('hfLocked',`${this.currentSheet.name}!${area}`));
  }
  valid(text:string):boolean {
    if(this.isCsv||!text.startsWith('='))return true;
    return !incomplete(text)&&(this.xlsxDoc?.formulas?.valid(text)??true);
  }
  invalid():false {
    const a=this.formulaDraft??this.grid.activeCell;
    return this.feedback.warn(t('hfInvalid',coordToA1(a.row,a.col)));
  }
  startFormula(text:string):boolean {
    if(!this.tools)return false;
    this.tools.insert(text);return true;
  }
  onFormulaInput(value: string): void {
    if(!this.formulaDraft&&!this.canEdit()){this.updateFormulaBar();return;}
    this.tools?.begin();
    this.formulaDraft = { ...(this.formulaDraft??this.grid.activeCell), value };
  }

  onFormulaBlur(): void {
    const draft = this.formulaDraft;
    this.formulaDraft = undefined;
    this.tools?.finish();
    if (draft) this.onCellEditFinished(draft.row, draft.col, draft.value);
  }

  onFormulaEnter(): void {
    if(this.formulaDraft&&!this.valid(this.formulaDraft.value)){this.invalid();return;}
    this.onFormulaBlur();
    this.grid.selectCell(this.grid.activeCell.row + 1, this.grid.activeCell.col, this.currentSheet);
    this.updateFormulaBar();
    this.gridContainerEl?.focus();
  }

  // --- SPREADSHEET TABS DELEGATE ---

  onSelectSheet(index: number): void {
    if (!this.workbook) return;
    if (this.isCsv && index !== 0) {this.feedback.warn(t("hfCsv",this.currentSheet.name));return;}
    if(!this.tools?.picking)this.onFormulaBlur();
    this.workbook.activeSheetIndex = index;
    this.renderGrid();
    this.renderTabs();
  }

  onRenameSheet(): void {
    if(this.writable())this.feedback.warn(t("hfRename",this.currentSheet.name));
  }

  onAddSheet(): void {
    if (!this.writable()) return;
    if (this.isCsv) {
      this.feedback.warn(t("hfCsv",this.currentSheet.name));
      return;
    }
    if (!this.workbook) return;
    this.onFormulaBlur();
    let newIdx = this.workbook.sheets.length + 1;
    const names = new Set(this.workbook.sheets.map(s => s.name.toLowerCase()));
    while (names.has(`sheet${newIdx}`)) newIdx++;
    this.history.capture(this.workbook);
    this.workbook.sheets.push({
      id: `sheet_${Date.now()}`,
      name: `Sheet${newIdx}`,
      cells: {},
      rowCount: 40,
      colCount: 26,
      colWidths: {},
      rowHeights: {},
    });
    this.workbook.activeSheetIndex = this.workbook.sheets.length - 1;
    this.xlsxDoc?.formulas?.addSheet(this.currentSheet);
    this.renderGrid();
    this.renderTabs();
    this.scheduleSave();
  }

  // --- SPREADSHEET GRID DELEGATE ---

  onSelectionChange(activeCoord: CellCoord, range: CellRange): void {
    this.updateFormulaBar();
  }

  onCellEditFinished(row: number, col: number, rawValue: string): void {
    if (!this.canEdit(row,col)) return;
    const sheet = this.currentSheet;
    const key = cellKey(row, col);
    if (rawValue === cellEditText(sheet.cells[key])) return;
    if (this.workbook) this.history.capture(this.workbook, "cells", [key]);
    applyEditedValue(sheet, key, rawValue, this.isCsv);

    this.refreshValues([key]);
    this.scheduleSave();
  }

  onColumnResized(colIdx: number, newWidth: number): void {
    if (!this.writable() || !this.workbook) return;
    this.history.capture(this.workbook, "colWidths", [String(colIdx)]);
    this.currentSheet.colWidths[colIdx] = newWidth;
    this.renderGrid();
    this.scheduleSave();
  }

  onRowResized(rowIdx: number, newHeight: number): void {
    if (!this.writable() || !this.workbook) return;
    this.history.capture(this.workbook, "rowHeights", [String(rowIdx)]);
    this.currentSheet.rowHeights[rowIdx] = newHeight;
    this.renderGrid();
    this.scheduleSave();
  }

  // --- ACTIONS & TOOLBAR DELEGATE ---

  private refreshValues(keys:string[]):void {
    const dirty=this.xlsxDoc?.formulas?.sync(this.currentSheet,keys);
    if(!dirty){this.changed(keys);this.renderGrid();return;}
    this.grid.refreshValues(this.currentSheet,dirty);
    this.updateFormulaBar();
  }
  private changed(keys?:string[]):void {
    if(this.isCsv){evaluateSheetFormulas(this.currentSheet,this.workbook??undefined);return;}
    if(keys)this.xlsxDoc?.formulas?.sync(this.currentSheet,keys);
    else this.xlsxDoc?.formulas?.rebuild();
  }
  onUndo(): void {
    if (!this.writable()) return;
    if (!this.workbook) return;
    if (this.history.undo(this.workbook)) {
      this.changed(this.history.restored);
      this.renderGrid();
      this.renderTabs();
      this.scheduleSave();
    }
  }

  onRedo(): void {
    if (!this.writable()) return;
    if (!this.workbook) return;
    if (this.history.redo(this.workbook)) {
      this.changed(this.history.restored);
      this.renderGrid();
      this.renderTabs();
      this.scheduleSave();
    }
  }

  onApplyFormat(format: string): void {
    this.onApplyStyle({ numberFormat: format });
  }

  onAdjustDecimals(delta: number): void {
    if (!delta) return;
    this.editStyles((style, value) => {
      const format = style.numberFormat ?? "number";
      if (format === "date" || format === "text") return style;
      const base = format.endsWith("%") || format === "percent" ? "percent"
        : format.startsWith("$") || format === "currency" ? "currency" : "number";
      const places = format.includes("0") ? (format.match(/\.(0+)/)?.[1].length ?? 0)
        : base !== "number" ? 2 : (String(value).split(".")[1]?.length ?? 0);
      const count = Math.max(0, Math.min(15, places + delta));
      const digits = count ? "." + "0".repeat(count) : "";
      return { ...style, numberFormat: (base === "currency" ? "$" : "") + "0" + digits + (base === "percent" ? "%" : "") };
    });
  }

  onApplyStyle(style: Partial<CellStyle>): void {
    this.editStyles(current => ({ ...current, ...style }));
  }

  private editStyles(change: (style: CellStyle, value: unknown) => CellStyle): void {
    if (!this.writable() || !this.workbook) return;
    const { startRow, endRow, startCol, endCol } = this.grid.selectionRange;
    if (!this.canEdit(startRow,startCol,endRow,endCol)||this.tooLarge(startRow, endRow, startCol, endCol)) return;
    const keys: string[] = [];
    for (let r = Math.min(startRow, endRow); r <= Math.max(startRow, endRow); r++) {
      for (let c = Math.min(startCol, endCol); c <= Math.max(startCol, endCol); c++) keys.push(cellKey(r, c));
    }
    this.history.capture(this.workbook, "cells", keys);
    const sheet = this.currentSheet;
    for (const key of keys) {
      const cell = sheet.cells[key] ??= {};
      cell.style = change(cell.style ?? {}, cell.value);
      if (typeof cell.value === "number") cell.formatted = formatCellValue(cell.value, cell.style.numberFormat);
    }
    this.renderGrid();
    this.scheduleSave();
  }

  private tooLarge(r0: number, r1: number, c0: number, c1: number): boolean {
    if ((Math.abs(r1 - r0) + 1) * (Math.abs(c1 - c0) + 1) <= 250000) return false;
    this.feedback.warn(t("hfLimit"));
    return true;
  }

  onToggleStyle(prop: keyof CellStyle): void {
    const sheet = this.currentSheet;
    const key = cellKey(this.grid.activeCell.row, this.grid.activeCell.col);
    const curVal = sheet.cells[key]?.style?.[prop];
    this.onApplyStyle({ [prop]: !curVal });
  }

  onToggleBorders(): void {
    const sheet = this.currentSheet;
    const key = cellKey(this.grid.activeCell.row, this.grid.activeCell.col);
    const hasBorder = sheet.cells[key]?.style?.borderBottom;
    const borderStyle = hasBorder ? undefined : "1px solid #1a1a1a";
    this.onApplyStyle({
      borderTop: borderStyle,
      borderBottom: borderStyle,
      borderLeft: borderStyle,
      borderRight: borderStyle,
    });
  }

  onClear(): void {
    if (!this.writable()) return;
    const sheet = this.currentSheet;
    const minR = Math.min(this.grid.selectionRange.startRow, this.grid.selectionRange.endRow);
    const maxR = Math.max(this.grid.selectionRange.startRow, this.grid.selectionRange.endRow);
    const minC = Math.min(this.grid.selectionRange.startCol, this.grid.selectionRange.endCol);
    const maxC = Math.max(this.grid.selectionRange.startCol, this.grid.selectionRange.endCol);

    if(!this.canEdit(minR,minC,maxR,maxC))return;
    const keys = Object.keys(sheet.cells).filter(key => {
      const [r, c] = key.split(",").map(Number);
      return r >= minR && r <= maxR && c >= minC && c <= maxC;
    });
    if (!keys.length || !this.workbook) return;
    this.history.capture(this.workbook, "cells", keys);
    for (const key of keys) delete sheet.cells[key];
    this.changed(keys);
    this.renderGrid();
    this.scheduleSave();
  }

  onCopy(): void {
    const sheet = this.currentSheet;
    const minR = Math.min(this.grid.selectionRange.startRow, this.grid.selectionRange.endRow);
    const maxR = Math.max(this.grid.selectionRange.startRow, this.grid.selectionRange.endRow);
    const minC = Math.min(this.grid.selectionRange.startCol, this.grid.selectionRange.endCol);
    const maxC = Math.max(this.grid.selectionRange.startCol, this.grid.selectionRange.endCol);

    if (this.tooLarge(minR, maxR, minC, maxC)) return;
    const rows: string[] = [];
    for (let r = minR; r <= maxR; r++) {
      const rowVals: string[] = [];
      for (let c = minC; c <= maxC; c++) {
        const cell = sheet.cells[cellKey(r, c)];
        rowVals.push(
          cell?.formula || (cell?.value !== undefined && cell?.value !== null ? String(cell.value) : "")
        );
      }
      rows.push(rowVals.join("\t"));
    }

    void navigator.clipboard.writeText(rows.join("\n"));
  }

  async onPaste(): Promise<void> {
    this.onFormulaBlur();
    if (!this.writable()) return;
    try {
      const sheet = this.currentSheet;
      const startR = this.grid.activeCell.row;
      const startC = this.grid.activeCell.col;
      const text = await navigator.clipboard.readText();
      if (!text || this.disposed || this.readOnly || this.currentSheet !== sheet) return;
      // Remove one record terminator. Any remaining final blank row is explicit.
      const lines = defaultCsvService.parseRows(text.replace(/\r?\n$/, ""), "\t", true)
        .map(row => row.fields.map(field => field.decoded));

      if (!this.workbook) return;
      if (lines.reduce((n, line) => n + line.length, 0) > 250000) {
        this.feedback.warn(t("hfLimit"));
        return;
      }
      if(lines.some((line,r)=>!this.canEdit(startR+r,startC,startR+r,startC+line.length-1)))return;
      const keys = lines.flatMap((line, r) => line.map((_, c) => cellKey(startR + r, startC + c)));
      this.history.capture(this.workbook, "cells", keys);
      for (let r = 0; r < lines.length; r++) {
        for (let c = 0; c < lines[r].length; c++) {
          const val = lines[r][c];
          const targetR = startR + r;
          const targetC = startC + c;
          const key = cellKey(targetR, targetC);
          applyEditedValue(sheet, key, val, this.isCsv);
        }
      }

      this.refreshValues(keys);
      this.scheduleSave();
    } catch (err) {
      this.feedback.warn(t("hfClipboard"));
    }
  }

  private shift(axis:Shift['axis'],delta:1|-1,index=this.workbook?.activeSheetIndex??0):void {
    const book=this.workbook;if(!book||!this.xlsxDoc||!this.writable())return;
    this.onFormulaBlur();
    const sheet=book.sheets[index];
    const op:Shift={axis,delta,id:sheet.id,at:axis==='sheet'?index:this.grid.activeCell[axis]+(delta===1?1:0)};
    if(axis==='sheet'&&!book.sheets.some(s=>s!==sheet&&this.xlsxDoc!.visible(s.id))){this.feedback.warn(t('hfLast',sheet.name));return;}
    const reason=this.xlsxDoc.checkShift(op);
    if(reason){this.feedback.warn(reason);return;}
    this.history.capture(book);
    restructure(book,op);
    if(!this.xlsxDoc.visible(this.currentSheet.id))book.activeSheetIndex=book.sheets.findIndex(s=>this.xlsxDoc!.visible(s.id));
    this.xlsxDoc.formulas?.shift(op,index);this.renderGrid();this.renderTabs();this.scheduleSave();
  }
  onDeleteSheet(index:number):void {
    const book=this.workbook,sheet=book?.sheets[index];if(!book||!sheet||!this.writable())return;
    if(this.isCsv||!book.sheets.some(s=>s!==sheet&&this.xlsxDoc?.visible(s.id))){this.feedback.warn(t('hfLast',sheet.name));return;}
    confirmDelete(this.app,sheet.name,()=>{if(this.workbook===book&&book.sheets[index]===sheet)this.shift('sheet',-1,index);});
  }

  onInsertRow(): void {
    if (!this.writable() || !this.workbook) return;
    if (this.isCsv) {
      const targetR = this.grid.activeCell.row + 1;
      this.history.capture(this.workbook);
      insertCsvRow(this.workbook, targetR);
      this.renderGrid();
      this.scheduleSave();
      return;
    }
    this.shift('row',1);
  }

  onInsertColumn(): void {
    if (!this.writable() || !this.workbook) return;
    if (this.isCsv) {
      const targetC = this.grid.activeCell.col + 1;
      this.history.capture(this.workbook);
      insertCsvColumn(this.workbook, targetC);
      this.renderGrid();
      this.scheduleSave();
      return;
    }
    this.shift('col',1);
  }

  onDeleteRow(): void {
    if (!this.writable() || !this.workbook) return;
    if (this.isCsv) {
      const targetR = this.grid.activeCell.row;
      this.history.capture(this.workbook);
      deleteCsvRow(this.workbook, targetR);
      this.renderGrid();
      this.scheduleSave();
      return;
    }
    this.shift('row',-1);
  }

  onDeleteColumn(): void {
    if (!this.writable() || !this.workbook) return;
    if (this.isCsv) {
      const targetC = this.grid.activeCell.col;
      this.history.capture(this.workbook);
      deleteCsvColumn(this.workbook, targetC);
      this.renderGrid();
      this.scheduleSave();
      return;
    }
    this.shift('col',-1);
  }

  onInsertFunction(fn: string): void {
    if (!this.writable()) return;
    if(!this.canEdit())return;
    const formula = `=${fn}()`;
    if(this.tools){this.tools.insert(formula,formula.length-1);return;}
    this.formulaBar.setFormulaValue(formula);
    this.onFormulaInput(formula);
    this.formulaBar.focusFormulaInput();
  }

  setTheme(theme: "light" | "dark"): void {
    this.paperTheme = theme;
    if (theme === "light") {
      this.contentEl.removeClass("sheet-theme-dark");
      this.contentEl.addClass("sheet-theme-light");
      this.toolbar.lightThemeBtn?.addClass("is-active");
      this.toolbar.darkThemeBtn?.removeClass("is-active");
    } else {
      this.contentEl.removeClass("sheet-theme-light");
      this.contentEl.addClass("sheet-theme-dark");
      this.toolbar.darkThemeBtn?.addClass("is-active");
      this.toolbar.lightThemeBtn?.removeClass("is-active");
    }
  }

  // --- PERSISTENCE ---

  private scheduleSave(): void {
    if (this.readOnly || this.disposed) return;
    this.editRevision++;
    this.dirty = true;
    this.toolbar.updateSaveStatus(this.dirty);
    if (this.saveTimer) window.clearTimeout(this.saveTimer);
    this.saveTimer = window.setTimeout(() => {
      this.saveTimer = null;
      void this.saveNow();
    }, 600);
  }

  /**
   * Serialize saves per document: each request waits for the previous write.
   * The target file and edit revision are captured when the write starts, and
   * `dirty` is only cleared once the bytes hit disk — a failed write (or an
   * edit made while writing) keeps the document dirty for the next attempt.
   */
  private saveNow(): Promise<void> {
    const run = this.saveChain.then(() => this.performSave());
    this.saveChain = run.catch(() => undefined);
    return run;
  }

  private async performSave(): Promise<void> {
    if (this.readOnly || this.disposed) return;
    if (!this.dirty || !this.workbook) return;
    const file = this.session.file ?? this.file;
    if (!file) return;
    const workbook = this.workbook;
    const revision = this.editRevision;
    let preparing = true;
    this.toolbar.updateSaveStatus(true);
    try {
      if (this.isCsv) {
        if (workbook.sheets.length !== 1) {
          throw Object.assign(new Error(
            `Cannot save CSV/TSV: expected exactly 1 sheet but found ${workbook.sheets.length}.`
          ), { code: "CSV_SHEETS" });
        }
        const delimiter = workbook.csvDelimiter ?? (file.extension === "tsv" ? "\t" : ",");
        const csvText = serializeCSV(workbook, delimiter);
        preparing = false;
        await this.session.write(this.app.vault, file, csvText, revision);
      } else {
        if (!this.xlsxDoc) this.xlsxDoc = XlsxDocument.createEmpty();
        const bytes = await this.xlsxDoc.save(workbook);
        preparing = false;
        await this.session.write(this.app.vault, file, bytes, revision);
        this.xlsxDoc.commitSave();
      }
      if (revision === this.editRevision) {
        this.dirty = false;
      } else if (!this.disposed) {
        this.scheduleSave();
      }
      this.toolbar.updateSaveStatus(this.dirty);
    } catch (err) {
      console.error("Failed to save spreadsheet:", err);
      const message = t("saveFailed", file.name, saveFailure(err, preparing));
      this.feedback.warn(message);
      this.toolbar.showSaveFailure(message, () => {
        if (this.workbook === workbook && !this.disposed) void this.requestSave();
      });
    }
  }

  async requestSave(): Promise<void> {
    this.onFormulaBlur();
    if (this.saveTimer) {
      window.clearTimeout(this.saveTimer);
      this.saveTimer = null;
    }
    await this.saveNow();
    await this.saveChain;
  }
}
