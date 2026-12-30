import { Modal, Notice, type TFile, type WorkspaceLeaf } from "obsidian";
import { SpreadsheetView } from "../../vendor/office-suite/src/presentation/spreadsheet/spreadsheet-view";
import {
  deleteCsvColumn, deleteCsvRow, insertCsvColumn, insertCsvRow, type WorkbookData,
} from "../../vendor/office-suite/src/domain/spreadsheet";
import { FormulaSession } from "../formula/adapter";
import { FormulaTools, incomplete } from "../formula/editor";
import { moveFormulas, moveSizes, obstruction, type Shift } from "../formula/structure";
import { t } from "../i18n";
import { saveFailure } from "./save-failure";
import { FORMULAS, createExcelCopy, textLoss, textSnapshot } from "./sheet-text-storage";

/** Add text-format behavior at the engine's shared edit and serialized save boundaries. */
export class CsvSpreadsheetView extends SpreadsheetView {
  protected leaving = false;
  private calculation?: FormulaSession;
  private lossDialog?: Modal;
  private accepted = 0;
  private deferred = false;
  private exporting = false;

  constructor(leaf: WorkspaceLeaf) {
    super(leaf);
    // These hooks also cover paste, clear, undo/redo, blur and close-time flush.
    // Passing csvSource as the optional fourth argument would run the legacy
    // evaluator again on every repaint, overwriting HyperFormula results.
    const render = this["renderGrid"].bind(this);
    this["renderGrid"] = () => {
      const container = this["gridContainerEl"];
      if (!this.isCsv || !container) return render();
      const grid = this["grid"];
      grid.readOnly = this.readOnly;
      grid.render(container, this.currentSheet, this);
      this["updateFormulaBar"]();
    };
    const refresh = this["refreshValues"].bind(this);
    this["refreshValues"] = keys => {
      if (!this.calculation) return refresh(keys);
      const changes = this.calculation.sync(this.currentSheet, keys);
      this["grid"].refreshValues(this.currentSheet, changes);
      this["updateFormulaBar"]();
    };
    const changed = this["changed"].bind(this);
    this["changed"] = keys => {
      if (!this.calculation) return changed(keys);
      if (keys) this.calculation.sync(this.currentSheet, keys);
      else this.calculation.rebuild();
    };
    const performSave = this["performSave"].bind(this);
    this["performSave"] = async () => {
      const file = this["session"].file, book = this.workbook;
      if (!this.isCsv || !file || !book || book.sheets.length !== 1 || !this.dirty || this.readOnly) return performSave();
      const loss = textLoss(book.sheets[0]);
      if (this.deferred || (loss & ~this.accepted)) {
        if (this.leaving) await this.exportCopy(file, book, true);
        else if (this.deferred) this.showPaused(book);
        else if (!this.lossDialog) this.chooseFormat(file, book, loss);
        return;
      }
      if (!loss) return performSave();
      const revision = this["editRevision"];
      try {
        const data = textSnapshot(book);
        await this["session"].write(this.app.vault, file, data, revision);
        if (revision === this["editRevision"]) this.dirty = false;
        this["toolbar"].updateSaveStatus(this.dirty);
      } catch (error) {
        this.reportFailure(file, book, error);
      }
    };
    const release = this["releaseSession"].bind(this);
    this["releaseSession"] = () => {
      this.calculation?.destroy();
      this.calculation = undefined;
      this.accepted = 0;
      this.deferred = false;
      release();
    };
  }

  protected prepareToLeave() {
    this.leaving = true;
    this.lossDialog?.close();
  }

  protected bindTextSheet() {
    this.leaving = false;
    this.calculation?.destroy();
    this.calculation = undefined;
    const book = this.workbook;
    if (!this.isCsv || !book) return;
    this.calculation = new FormulaSession(book);
    if (textLoss(book.sheets[0]) & FORMULAS) {
      this.calculation.rebuild();
      this["renderGrid"]();
    }
    if (!this.contentEl.querySelector(".sheet-formula-input")) return;
    this["tools"] = new FormulaTools(this.contentEl, {
      book, active: () => this["grid"].activeCell,
      canWrite: () => this["tools"]?.editing || this.canEdit(),
      select: (_, point) => this.onAddressEnter(point),
      cancel: () => { this["formulaDraft"] = undefined; },
      commit: () => this.onFormulaBlur(), change: value => this.onFormulaInput(value),
      invalid: () => this.invalid(), valid: value => this.valid(value),
    });
  }

  override valid(value: string) {
    if (!this.calculation) return super.valid(value);
    return !value.startsWith("=") || (!incomplete(value) && this.calculation.valid(value));
  }

  private moveText(axis: "row" | "col", delta: 1 | -1) {
    const book = this.workbook;
    if (!book || !this.canEdit()) return;
    this.onFormulaBlur();
    const sheet = this.currentSheet;
    const at = this["grid"].activeCell[axis] + (delta === 1 ? 1 : 0);
    const op: Shift = { axis, delta, at, id: sheet.id };
    const reason = obstruction(book, op, [], []);
    if (reason) { this["feedback"].warn(reason); return; }
    this["history"].capture(book);
    const move = axis === "row" ? (delta === 1 ? insertCsvRow : deleteCsvRow)
      : (delta === 1 ? insertCsvColumn : deleteCsvColumn);
    move(book, at);
    moveSizes(sheet, op);
    moveFormulas(book, sheet, op);
    this.calculation?.rebuild();
    this["renderGrid"]();
    this["scheduleSave"]();
  }

  override onInsertRow() { if (this.isCsv) this.moveText("row", 1); else super.onInsertRow(); }
  override onDeleteRow() { if (this.isCsv) this.moveText("row", -1); else super.onDeleteRow(); }
  override onInsertColumn() { if (this.isCsv) this.moveText("col", 1); else super.onInsertColumn(); }
  override onDeleteColumn() { if (this.isCsv) this.moveText("col", -1); else super.onDeleteColumn(); }

  override async requestSave() {
    this.deferred = false;
    await super.requestSave();
  }

  private chooseFormat(file: TFile, book: WorkbookData, loss: number) {
    const modal = this.lossDialog = new Modal(this.app);
    modal.titleEl.setText(t("csvTitle", file.name));
    modal.contentEl.createEl("p", { text: t("csvLoss", file.extension.toUpperCase()) });
    const buttons = modal.contentEl.createDiv({ cls: "modal-button-container" });
    modal.onClose = () => {
      if (this.lossDialog !== modal) return;
      this.lossDialog = undefined;
      this.deferred = true;
      if (!this.leaving) this.showPaused(book);
    };
    buttons.createEl("button", { text: t("hfCancel") }).onclick = () => modal.close();
    buttons.createEl("button", { text: t("csvContinue", file.extension.toUpperCase()) }).onclick = () => {
      if (this.lossDialog !== modal || this.workbook !== book) return;
      modal.close();
      this.accepted |= loss;
      void this.requestSave();
    };
    buttons.createEl("button", { cls: "mod-cta", text: t("csvExcel") }).onclick = () => {
      if (this.lossDialog !== modal || this.workbook !== book) return;
      modal.close();
      void this.saveAsXlsx();
    };
    modal.open();
  }

  private showPaused(book: WorkbookData) {
    this["toolbar"].showSaveFailure(t("csvPaused"), () => {
      if (this.workbook === book && !this.leaving) void this.requestSave();
    });
  }

  private reportFailure(file: TFile, book: WorkbookData, error: unknown, exportFailed = false) {
    const message = t("saveFailed", file.name, saveFailure(error));
    this["feedback"].warn(message);
    this["toolbar"].showSaveFailure(message, () => {
      if (this.workbook !== book || this.leaving) return;
      if (exportFailed) void this.saveAsXlsx();
      else void this.requestSave();
    });
  }

  async saveAsXlsx() {
    const file = this["session"].file, book = this.workbook;
    if (!this.isCsv || !file || !book || book.sheets.length !== 1 || this.leaving || this.exporting) return;
    this["grid"].commitEdit();
    this.onFormulaBlur();
    this.exporting = true;
    const run = this["saveChain"].then(async () => {
      if (this.workbook !== book || this.leaving) return;
      try { return await this.exportCopy(file, book, false); }
      catch (error) { this.reportFailure(file, book, error, true); }
    }).finally(() => { this.exporting = false; });
    this["saveChain"] = run.then(() => undefined);
    const copy = await run;
    // Opening another file unloads this view and waits for the save queue.
    if (copy && !this.leaving && this.workbook === book && !this.dirty) {
      try { await this.leaf.openFile(copy); }
      catch { new Notice(t("csvCreated", copy.path), 0); }
    }
  }

  private async exportCopy(file: TFile, book: WorkbookData, recovery: boolean) {
    const revision = this["editRevision"];
    const copy = await createExcelCopy(this.app.vault, file, book.sheets[0], recovery);
    if (revision !== this["editRevision"] || (!recovery && this["formulaDraft"])) {
      new Notice(t("csvCreated", copy.path), 0);
      return;
    }
    this.dirty = false;
    this["toolbar"].updateSaveStatus(false);
    if (recovery) new Notice(t("saveRecovered", copy.path), 0);
    return copy;
  }
}
