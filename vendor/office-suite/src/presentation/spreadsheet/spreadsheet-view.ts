import { FileView, TFile, WorkspaceLeaf, Notice } from "obsidian";
import {
  WorkbookData,
  SheetData,
  CellCoord,
  CellRange,
  CellStyle,
  CellData,
  cellKey,
  evaluateSheetFormulas,
  parseCSV,
  parseNumericCell,
  serializeCSV,
} from "../../domain/spreadsheet";
import { XlsxDocument } from "../../infrastructure/spreadsheet/xlsx-document";
import { SpreadsheetHistory } from "./spreadsheet-history";
import { FormulaBar, FormulaBarDelegate } from "./formula-bar";
import { SpreadsheetTabs, SpreadsheetTabsDelegate } from "./spreadsheet-tabs";
import { SpreadsheetGrid, SpreadsheetGridDelegate } from "./spreadsheet-grid";
import { SpreadsheetToolbar, SpreadsheetToolbarDelegate } from "./spreadsheet-toolbar";
import { TextPromptModal } from "../common/text-prompt-modal";
import type { ViewFragment } from "../view-fragment";

export const VIEW_TYPE_SHEET = "spreadsheet-editor-view";

/**
 * Apply user input to a cell without losing identifier text or numeric
 * precision: only numbers that survive an IEEE-754 round-trip become numeric.
 */
function applyEditedValue(sheet: SheetData, key: string, rawValue: string): void {
  if (!sheet.cells[key]) sheet.cells[key] = {};
  const cell = sheet.cells[key];
  cell.raw = undefined;
  cell.rawSource = undefined;
  if (rawValue.startsWith("=")) {
    cell.formula = rawValue;
    cell.value = undefined;
    cell.formatted = undefined;
  } else {
    cell.formula = undefined;
    const num = parseNumericCell(rawValue);
    cell.value = num !== null ? num : rawValue;
    cell.formatted = rawValue;
    // Keep the exact user input for CSV/TSV round-trips (e.g. "1.50", "00123").
    cell.raw = rawValue;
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
  private formulaBar = new FormulaBar();
  private grid = new SpreadsheetGrid();
  private tabs = new SpreadsheetTabs();

  private toolbarEl: HTMLElement | null = null;
  private formulaBarEl: HTMLElement | null = null;
  private gridContainerEl: HTMLElement | null = null;
  private bottomTabBarEl: HTMLElement | null = null;
  private saveTimer: number | null = null;
  private pendingFragment: ViewFragment | null = null;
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
        this.workbook = parseCSV(text, file.extension === "tsv" ? "\t" : undefined);
      } else {
        const bytes = await this.app.vault.readBinary(file);
        this.xlsxDoc = await XlsxDocument.load(bytes);
        this.workbook = this.xlsxDoc.getWorkbookData();
        const reasons = this.xlsxDoc.getReadOnlyReasons();
        if (reasons.length > 0) {
          this.readOnly = true;
          new Notice(
            `${file.name} opened read-only: ${reasons[0]}. Saving would lose data this editor cannot represent.`
          );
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
    this.buildUI();
    this.setTheme(this.paperTheme);
    window.addEventListener("blur", this.onWindowBlur);
    this.history.push(this.workbook);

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
    window.removeEventListener("blur", this.onWindowBlur);
    if (this.saveTimer) {
      window.clearTimeout(this.saveTimer);
      this.saveTimer = null;
    }
    if (this.dirty) await this.saveNow();
    await this.saveChain;
    this.disposed = true;
    this.grid.destroy();
    this.history.clear();
    this.workbook = null;
    this.xlsxDoc = null;
  }

  async onClose(): Promise<void> {
    if (this.saveTimer) {
      window.clearTimeout(this.saveTimer);
      this.saveTimer = null;
    }
    window.removeEventListener("blur", this.onWindowBlur);
    if (this.dirty) await this.saveNow();
    await this.saveChain;
    this.disposed = true;
    this.grid.destroy();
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
    this.tabs.render(this.bottomTabBarEl, this.workbook, this);
  }

  private updateFormulaBar(): void {
    const cell = this.currentSheet.cells[cellKey(this.grid.activeCell.row, this.grid.activeCell.col)];
    this.formulaBar.update(this.grid.activeCell, cell);
  }

  // --- FORMULA BAR DELEGATE ---

  onAddressEnter(coord: CellCoord): void {
    this.grid.selectCell(coord.row, coord.col, this.currentSheet);
    this.updateFormulaBar();
  }

  onFormulaInput(val: string): void {
    if (this.readOnly) return;
    const sheet = this.currentSheet;
    const key = cellKey(this.grid.activeCell.row, this.grid.activeCell.col);
    applyEditedValue(sheet, key, val);
    evaluateSheetFormulas(sheet, this.workbook ?? undefined);
    this.grid.updateCellDOM(this.grid.activeCell.row, this.grid.activeCell.col, sheet);
    this.scheduleSave();
  }

  onFormulaEnter(): void {
    this.grid.selectCell(this.grid.activeCell.row + 1, this.grid.activeCell.col, this.currentSheet);
    this.updateFormulaBar();
    this.gridContainerEl?.focus();
  }

  // --- SPREADSHEET TABS DELEGATE ---

  onSelectSheet(index: number): void {
    if (!this.workbook) return;
    this.workbook.activeSheetIndex = index;
    this.renderGrid();
    this.renderTabs();
  }

  onRenameSheet(index: number, currentName: string): void {
    if (this.readOnly) return;
    if (!this.workbook || !this.workbook.sheets[index]) return;
    new TextPromptModal(this.app, "Rename Sheet", currentName, (newName) => {
      if (newName && newName.trim() && this.workbook && this.workbook.sheets[index]) {
        this.workbook.sheets[index].name = newName.trim();
        this.renderTabs();
        this.scheduleSave();
      }
    }).open();
  }

  onAddSheet(): void {
    if (this.readOnly) return;
    if (!this.workbook) return;
    const newIdx = this.workbook.sheets.length + 1;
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
    this.renderGrid();
    this.renderTabs();
    this.history.push(this.workbook);
    this.scheduleSave();
  }

  // --- SPREADSHEET GRID DELEGATE ---

  onSelectionChange(activeCoord: CellCoord, range: CellRange): void {
    this.updateFormulaBar();
  }

  onCellEditFinished(row: number, col: number, rawValue: string): void {
    if (this.readOnly) return;
    const sheet = this.currentSheet;
    const key = cellKey(row, col);
    applyEditedValue(sheet, key, rawValue);

    if (this.workbook) this.history.push(this.workbook);
    evaluateSheetFormulas(sheet, this.workbook ?? undefined);
    this.renderGrid();
    this.scheduleSave();
  }

  onColumnResized(colIdx: number, newWidth: number): void {
    if (this.readOnly) return;
    if (this.workbook) this.history.push(this.workbook);
    this.scheduleSave();
  }

  onRowResized(rowIdx: number, newHeight: number): void {
    if (this.readOnly) return;
    if (this.workbook) this.history.push(this.workbook);
    this.scheduleSave();
  }

  // --- ACTIONS & TOOLBAR DELEGATE ---

  onUndo(): void {
    if (this.readOnly) return;
    if (!this.workbook) return;
    if (this.history.undo(this.workbook)) {
      this.renderGrid();
      this.renderTabs();
      this.scheduleSave();
    }
  }

  onRedo(): void {
    if (this.readOnly) return;
    if (!this.workbook) return;
    if (this.history.redo(this.workbook)) {
      this.renderGrid();
      this.renderTabs();
      this.scheduleSave();
    }
  }

  onApplyFormat(format: string): void {
    this.onApplyStyle({ numberFormat: format });
  }

  onAdjustDecimals(delta: number): void {
    this.renderGrid();
    if (!this.readOnly) this.scheduleSave();
  }

  onApplyStyle(style: Partial<CellStyle>): void {
    if (this.readOnly) return;
    const sheet = this.currentSheet;
    const minR = Math.min(this.grid.selectionRange.startRow, this.grid.selectionRange.endRow);
    const maxR = Math.max(this.grid.selectionRange.startRow, this.grid.selectionRange.endRow);
    const minC = Math.min(this.grid.selectionRange.startCol, this.grid.selectionRange.endCol);
    const maxC = Math.max(this.grid.selectionRange.startCol, this.grid.selectionRange.endCol);

    for (let r = minR; r <= maxR; r++) {
      for (let c = minC; c <= maxC; c++) {
        const key = cellKey(r, c);
        if (!sheet.cells[key]) sheet.cells[key] = {};
        sheet.cells[key].style = { ...sheet.cells[key].style, ...style };
      }
    }

    if (this.workbook) this.history.push(this.workbook);
    this.renderGrid();
    this.scheduleSave();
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
    if (this.readOnly) return;
    const sheet = this.currentSheet;
    const minR = Math.min(this.grid.selectionRange.startRow, this.grid.selectionRange.endRow);
    const maxR = Math.max(this.grid.selectionRange.startRow, this.grid.selectionRange.endRow);
    const minC = Math.min(this.grid.selectionRange.startCol, this.grid.selectionRange.endCol);
    const maxC = Math.max(this.grid.selectionRange.startCol, this.grid.selectionRange.endCol);

    for (let r = minR; r <= maxR; r++) {
      for (let c = minC; c <= maxC; c++) {
        delete sheet.cells[cellKey(r, c)];
      }
    }

    if (this.workbook) this.history.push(this.workbook);
    evaluateSheetFormulas(sheet, this.workbook ?? undefined);
    this.renderGrid();
    this.scheduleSave();
  }

  onCopy(): void {
    const sheet = this.currentSheet;
    const minR = Math.min(this.grid.selectionRange.startRow, this.grid.selectionRange.endRow);
    const maxR = Math.max(this.grid.selectionRange.startRow, this.grid.selectionRange.endRow);
    const minC = Math.min(this.grid.selectionRange.startCol, this.grid.selectionRange.endCol);
    const maxC = Math.max(this.grid.selectionRange.startCol, this.grid.selectionRange.endCol);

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
    if (this.readOnly) return;
    try {
      const text = await navigator.clipboard.readText();
      if (!text) return;

      const lines = text.split(/\r?\n/).map((l) => l.split("\t"));
      const sheet = this.currentSheet;
      const startR = this.grid.activeCell.row;
      const startC = this.grid.activeCell.col;

      for (let r = 0; r < lines.length; r++) {
        for (let c = 0; c < lines[r].length; c++) {
          const val = lines[r][c];
          const targetR = startR + r;
          const targetC = startC + c;
          const key = cellKey(targetR, targetC);
          applyEditedValue(sheet, key, val);
        }
      }

      if (this.workbook) this.history.push(this.workbook);
      evaluateSheetFormulas(sheet, this.workbook ?? undefined);
      this.renderGrid();
      this.scheduleSave();
    } catch (err) {
      console.warn("Clipboard paste error:", err);
    }
  }

  onInsertRow(): void {
    if (this.readOnly) return;
    const sheet = this.currentSheet;
    const targetR = this.grid.activeCell.row + 1;
    const newCells: Record<string, CellData> = {};

    for (const key in sheet.cells) {
      const [r, c] = key.split(",").map((n) => parseInt(n, 10));
      if (r >= targetR) {
        newCells[cellKey(r + 1, c)] = sheet.cells[key];
      } else {
        newCells[key] = sheet.cells[key];
      }
    }

    sheet.cells = newCells;
    sheet.rowCount++;
    if (this.workbook) this.history.push(this.workbook);
    this.renderGrid();
    this.scheduleSave();
  }

  onInsertColumn(): void {
    if (this.readOnly) return;
    const sheet = this.currentSheet;
    const targetC = this.grid.activeCell.col + 1;
    const newCells: Record<string, CellData> = {};

    for (const key in sheet.cells) {
      const [r, c] = key.split(",").map((n) => parseInt(n, 10));
      if (c >= targetC) {
        newCells[cellKey(r, c + 1)] = sheet.cells[key];
      } else {
        newCells[key] = sheet.cells[key];
      }
    }

    sheet.cells = newCells;
    sheet.colCount++;
    if (this.workbook) this.history.push(this.workbook);
    this.renderGrid();
    this.scheduleSave();
  }

  onDeleteRow(): void {
    if (this.readOnly) return;
    const sheet = this.currentSheet;
    const targetR = this.grid.activeCell.row;
    const newCells: Record<string, CellData> = {};

    for (const key in sheet.cells) {
      const [r, c] = key.split(",").map((n) => parseInt(n, 10));
      if (r === targetR) continue;
      if (r > targetR) {
        newCells[cellKey(r - 1, c)] = sheet.cells[key];
      } else {
        newCells[key] = sheet.cells[key];
      }
    }

    sheet.cells = newCells;
    sheet.rowCount = Math.max(10, sheet.rowCount - 1);
    if (this.workbook) this.history.push(this.workbook);
    this.renderGrid();
    this.scheduleSave();
  }

  onDeleteColumn(): void {
    if (this.readOnly) return;
    const sheet = this.currentSheet;
    const targetC = this.grid.activeCell.col;
    const newCells: Record<string, CellData> = {};

    for (const key in sheet.cells) {
      const [r, c] = key.split(",").map((n) => parseInt(n, 10));
      if (c === targetC) continue;
      if (c > targetC) {
        newCells[cellKey(r, c - 1)] = sheet.cells[key];
      } else {
        newCells[key] = sheet.cells[key];
      }
    }

    sheet.cells = newCells;
    sheet.colCount = Math.max(5, sheet.colCount - 1);
    if (this.workbook) this.history.push(this.workbook);
    this.renderGrid();
    this.scheduleSave();
  }

  onInsertFunction(fn: string): void {
    const sheet = this.currentSheet;
    const key = cellKey(this.grid.activeCell.row, this.grid.activeCell.col);
    if (!sheet.cells[key]) sheet.cells[key] = {};
    sheet.cells[key].formula = `=${fn}()`;
    this.updateFormulaBar();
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
    if (!this.dirty || !this.workbook || !this.file) return;
    const file = this.file;
    const workbook = this.workbook;
    const revision = this.editRevision;
    try {
      if (this.isCsv) {
        const delimiter = workbook.csvDelimiter ?? (file.extension === "tsv" ? "\t" : ",");
        const csvText = serializeCSV(workbook, delimiter);
        await this.app.vault.modify(file, csvText);
      } else {
        if (!this.xlsxDoc) this.xlsxDoc = XlsxDocument.createEmpty();
        const bytes = await this.xlsxDoc.save(workbook);
        await this.app.vault.modifyBinary(file, bytes);
      }
      if (revision === this.editRevision) {
        this.dirty = false;
      } else if (!this.disposed) {
        this.scheduleSave();
      }
    } catch (err) {
      console.error("Failed to save spreadsheet:", err);
      new Notice(`Failed to save ${file.name}: ${(err as Error).message}`);
    } finally {
      this.toolbar.updateSaveStatus(this.dirty);
    }
  }

  async requestSave(): Promise<void> {
    if (this.saveTimer) {
      window.clearTimeout(this.saveTimer);
      this.saveTimer = null;
    }
    await this.saveNow();
    await this.saveChain;
  }
}
