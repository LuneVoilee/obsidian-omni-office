import { Modal, Notice, type TFile } from "obsidian";
import { SpreadsheetView } from "../../vendor/office-suite/src/presentation/spreadsheet/spreadsheet-view";
import { XlsxDocument } from "../../vendor/office-suite/src/infrastructure/spreadsheet/xlsx-document";
import {
  coordToA1, evaluateSheetFormulas, parseCSV, type CellData, type WorkbookData,
} from "../../vendor/office-suite/src/domain/spreadsheet";
import { t } from "../i18n";

// Compare editable content only. Formula results and style indexes belong to the
// source package and may differ even when the user never touched the cell.
function content(cell?: CellData) {
  if (cell?.formula) return ["formula", cell.formula];
  return [cell?.raw ?? cell?.value ?? null, cell?.error ?? false];
}

function layout(book: WorkbookData) {
  return JSON.stringify([book.date1904, book.csvDelimiter, book.csvSource?.length,
    book.sheets.map(s => [s.name, s.merges ?? [], s.arrays ?? []])]);
}

function planRestore(base: WorkbookData, local: WorkbookData, disk: WorkbookData) {
  if (local.shifts?.length || layout(base) !== layout(local) || layout(base) !== layout(disk)) return;
  if (base.csvSource?.some((row, i) => row.fields.length !== local.csvSource?.[i]?.fields.length)) return;
  const conflicts: string[] = [];
  const edits: Array<() => void> = [], disputed: Array<() => void> = [];
  function change(where: string, before: unknown, mine: unknown, theirs: unknown, apply: () => void) {
    const a = JSON.stringify(before), b = JSON.stringify(mine);
    if (a === b) return;
    const c = JSON.stringify(theirs);
    if (b === c) return;
    if (a === c) edits.push(apply);
    else { conflicts.push(where); disputed.push(apply); }
  }
  for (const [i, sheet] of local.sheets.entries()) {
    const old = base.sheets[i], target = disk.sheets[i];
    for (const key of new Set([...Object.keys(old.cells), ...Object.keys(sheet.cells)])) {
      const a = old.cells[key], b = sheet.cells[key], c = target.cells[key];
      const [row, col] = key.split(",").map(Number);
      const label = `${sheet.name}!${coordToA1(row, col)}`;
      change(label, content(a), content(b), content(c), () => {
        const style = target.cells[key]?.style;
        if (!b && !style) delete target.cells[key];
        else target.cells[key] = { ...b, style, rawStyleIndex: c?.rawStyleIndex };
        target.rowCount = Math.max(target.rowCount, row + 1);
        target.colCount = Math.max(target.colCount, col + 1);
      });
      change(label, a?.style, b?.style, c?.style, () => {
        if (target.cells[key] || b?.style) (target.cells[key] ??= {}).style = b?.style;
      });
    }
    for (const field of ["colWidths", "rowHeights"] as const) {
      for (const key of new Set([...Object.keys(old[field]), ...Object.keys(sheet[field])])) {
        const n = Number(key), value = sheet[field][n];
        change(`${sheet.name}!${field}[${n + 1}]`, old[field][n], value, target[field][n], () => {
          if (value === undefined) delete target[field][n];
          else target[field][n] = value;
        });
      }
    }
  }
  return { conflicts, apply(keepLocal: boolean) {
    for (const edit of edits) edit();
    if (keepLocal) for (const edit of disputed) edit();
    return edits.length > 0 || (keepLocal && disputed.length > 0);
  } };
}

// Keep the engine's original session alive until parsing, merging and formula
// evaluation succeed. The engine exposes no public reload-without-flush hook.
export class ReloadableSpreadsheetView extends SpreadsheetView {
  private dialog?: Modal;
  private deferredBaseline?: string | ArrayBuffer;
  private leaving = false;

  protected onSheetRestored(): void { /* Host toolbar decoration hook. */ }

  private dismissConflict() {
    this.leaving = true;
    this.dialog?.close();
  }

  async onUnloadFile(file: TFile) {
    this.dismissConflict();
    await super.onUnloadFile(file);
  }

  async onClose() {
    this.dismissConflict();
    await super.onClose();
  }

  async onLoadFile(file: TFile) {
    this.dismissConflict();
    await super.onLoadFile(file);
    if (this.workbook && this["session"].file === file) this.bindConflict(file);
  }

  async requestSave() {
    this.deferredBaseline = undefined;
    await super.requestSave();
  }

  private bindConflict(file: TFile) {
    this.leaving = false;
    this.deferredBaseline = undefined;
    this["feedback"].onDiskChanged = () => {
      const baseline = this["session"]["baseline"];
      if (this.leaving || this.dialog || this.file !== file || baseline === this.deferredBaseline) return;
      this.deferredBaseline = baseline;
      const modal = this.dialog = new Modal(this.app);
      modal.onClose = () => { if (this.dialog === modal) this.dialog = undefined; };
      modal.titleEl.setText(t("reloadTitle", file.name));
      modal.contentEl.createEl("p", { text: t("reloadInfo") });
      const buttons = modal.contentEl.createDiv({ cls: "modal-button-container" });
      buttons.createEl("button", { text: t("reloadLater") }).onclick = () => modal.close();
      buttons.createEl("button", { text: t("reloadAction"), cls: "mod-cta" }).onclick = () => {
        if (modal !== this.dialog) return;
        modal.contentEl.empty();
        modal.contentEl.createEl("p", { text: t("reloadBusy") });
        this["grid"].commitEdit();
        this.onFormulaBlur();
        this["saveChain"] = this["saveChain"].then(() => this.restore(file, modal)).catch((error: unknown) => {
          if (this.leaving) return;
          if (this.dialog === modal) modal.close();
          new Notice(t("reloadFailed", String(error)));
        });
      };
      modal.open();
    };
  }

  private choose(modal: Modal, places: string[]) {
    return new Promise<boolean | undefined>(resolve => {
      const close = modal.onClose.bind(modal);
      modal.onClose = () => { close(); resolve(undefined); };
      modal.contentEl.empty();
      modal.contentEl.createEl("p", { text: t("reloadOverlap", places.length, places.slice(0, 5).join(", ")) });
      const buttons = modal.contentEl.createDiv({ cls: "modal-button-container" });
      buttons.createEl("button", { text: t("reloadLater") }).onclick = () => modal.close();
      buttons.createEl("button", { text: t("reloadDisk") }).onclick = () => resolve(false);
      buttons.createEl("button", { text: t("reloadLocal"), cls: "mod-cta" }).onclick = () => resolve(true);
    });
  }

  private async restore(file: TFile, modal: Modal) {
    const session = this["session"], original = session["baseline"], local = this.workbook;
    const current = () => this.dialog === modal && this.file === file && local === this.workbook && this.dirty;
    if (!current() || !local || original === undefined) { modal.close(); return; }
    const revision = this["editRevision"];
    const delimiter = file.extension === "tsv" ? "\t" : undefined;
    const data = this.isCsv ? await this.app.vault.read(file) : await this.app.vault.readBinary(file);
    const source = typeof original === "string" ? undefined : await XlsxDocument.load(original, false, true);
    let next: XlsxDocument | undefined;
    try {
      if (!current()) return;
      if (typeof data !== "string") next = await XlsxDocument.load(data, true);
      if (!current()) return;
      const base = typeof original === "string" ? parseCSV(original, delimiter) : source!.getWorkbookData();
      const disk = typeof data === "string" ? parseCSV(data, delimiter) : next!.getWorkbookData();
      const plan = !next?.isReadOnly() && planRestore(base, local, disk);
      if (!plan) { new Notice(t("reloadUnsafe")); return; }
      const mine = plan.conflicts.length ? await this.choose(modal, plan.conflicts) : true;
      if (mine === undefined || !current() || revision !== this["editRevision"]) return;
      disk.activeSheetIndex = local.activeSheetIndex;
      const snapshot = structuredClone(disk);
      const dirty = plan.apply(mine);
      if (dirty) {
        if (next) next.formulas?.rebuild();
        else evaluateSheetFormulas(disk.sheets[0], disk);
      }
      const previous = this.xlsxDoc;
      const grid = this["grid"], active = grid.activeCell, selection = grid.selectionRange;
      const top = this["gridContainerEl"]?.scrollTop ?? 0, left = this["gridContainerEl"]?.scrollLeft ?? 0;
      const render = () => {
        this["tools"]?.destroy();
        grid.destroy();
        grid.activeCell = active;
        grid.selectionRange = selection;
        this["buildUI"]();
        const container = this["gridContainerEl"];
        if (container) { container.scrollTop = top; container.scrollLeft = left; }
        this.bindConflict(file);
        this.onSheetRestored();
      };
      this.xlsxDoc = next ?? null;
      this.workbook = disk;
      try { render(); }
      catch (error) {
        this.workbook = local;
        this.xlsxDoc = previous;
        render();
        throw error;
      }
      next = undefined;
      previous?.destroy();
      session.opened(file, data);
      this.dirty = dirty;
      this["history"].clear();
      if (dirty) this["history"].capture(snapshot);
      if (dirty) this["scheduleSave"]();
      new Notice(t(dirty ? "reloadDone" : "reloadClean", file.name));
    } finally {
      source?.destroy();
      next?.destroy();
      if (this.dialog === modal) modal.close();
    }
  }
}
