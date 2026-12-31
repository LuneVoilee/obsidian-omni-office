import { borderChanges, borderRange, type BorderChoice } from "./core/sheet-borders";
import { SelectionGrid } from "./core/sheet-selection";
import { bindSheetKeys } from "./core/sheet-keys";
import { SheetToolbar, SheetTabs, headerActions } from "./core/sheet-editor";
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
  private readonly host: OmniOfficePlugin;
  private ready = false;

  constructor(leaf: WorkspaceLeaf, host: OmniOfficePlugin) {
    super(leaf);
    this.host = host;
    this.paperTheme = host.settings.appearance.defaultPaper === "dark" ? "dark" : "light";
  }

  async onLoadFile(file: TFile): Promise<void> {
    await super.onLoadFile(file);
    this.ready = true;
    this.host.decorateEditorView(this, "docx");
  }

  async onUnloadFile(file: TFile): Promise<void> {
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
  private readonly controls: SheetToolbar;
  private readonly sheetTabs: SheetTabs;

  constructor(leaf: WorkspaceLeaf, private readonly host: OmniOfficePlugin) {
    super(leaf);
    this["grid"] = this.selection;
    bindSheetKeys(this.contentEl, this.selection, this, () => this.currentSheet, () => host.settings.sheetKeys, step => {
      const book = this.workbook;
      if (!book) return;
      for (let i = (book.activeSheetIndex ?? 0) + step; book.sheets[i]; i += step) {
        const doc = this.xlsxDoc;
        if (doc && "visible" in doc && typeof doc.visible === "function" && !doc.visible(book.sheets[i].id)) continue;
        this.onSelectSheet(i);
        break;
      }
    });
    // Use the engine's existing delegates, including on conflict recovery rebuilds.
    this.controls = new SheetToolbar(this.contentEl, host, choice => this.applyBorder(choice));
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
    if (grid && !this.readOnly) headerActions(grid, this, (axis, index) => {
      this.selection.selectHeader(this.currentSheet, axis, index);
      this.onSelectionChange(this.selection.activeCell, this.selection.selectionRange);
    });
  }

  applyHostAppearance(): void {
    const { sheetFollowTheme, defaultPaper } = this.host.settings.appearance;
    const dark = this.contentEl.ownerDocument.body.classList.contains("theme-dark");
    const paper = sheetFollowTheme ? (dark ? "dark" : "light") : defaultPaper;
    super.setTheme(paper === "dark" ? "dark" : "light");
    this.host.decorateEditorView(this, "sheet");
    this.contentEl.dataset.omniPaper = paper;
    this.contentEl.dataset.omniFollow = sheetFollowTheme ? "on" : "off";
  }
}

export class OmniPptxView extends PptxView implements HostedEditorView {
  private readonly host: OmniOfficePlugin;

  constructor(leaf: WorkspaceLeaf, host: OmniOfficePlugin) {
    super(leaf, host.officeHost);
    this.host = host;
  }

  async onOpen(): Promise<void> {
    await super.onOpen();
    this.host.decorateEditorView(this, "pptx");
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
  private readonly host: OmniOfficePlugin;

  constructor(leaf: WorkspaceLeaf, host: OmniOfficePlugin) {
    super(leaf, host.officeHost);
    this.host = host;
  }

  async onLoadFile(file: TFile): Promise<void> {
    await super.onLoadFile(file);
    this.syncPaperToReaderTheme();
    this.host.decorateEditorView(this, "pdf");
  }

  applyHostAppearance(): void {
    this.syncPaperToReaderTheme();
    this.host.decorateEditorView(this, "pdf");
  }

  /** Mirror the host paper preference onto the PDF reader theme state. */
  private syncPaperToReaderTheme(): void {
    const paper = this.host.settings.appearance.defaultPaper;
    if (this.readerTheme !== paper || !this.contentEl.classList.contains(`pdf-theme-${paper}`)) {
      this.onThemeChanged(paper);
    }
  }
}

export { VIEW_TYPE_DOCX, VIEW_TYPE_SHEET, VIEW_TYPE_PPTX, VIEW_TYPE_PDF };
