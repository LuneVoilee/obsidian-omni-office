import type { TFile, WorkspaceLeaf } from "obsidian";
import { DocxView, VIEW_TYPE_DOCX } from "../vendor/office-suite/src/presentation/docx/docx-view";
import {
  SpreadsheetView,
  VIEW_TYPE_SHEET,
} from "../vendor/office-suite/src/presentation/spreadsheet/spreadsheet-view";
import { PptxView, VIEW_TYPE_PPTX } from "../vendor/office-suite/src/presentation/pptx/pptx-view";
import { PdfView, VIEW_TYPE_PDF } from "../vendor/office-suite/src/presentation/pdf/pdf-view";
import type OmniOfficePlugin from "./main";

export type EditorKind = "docx" | "sheet" | "pptx" | "pdf";

/** Shared host hooks implemented by every wrapped editor view. */
export interface HostedEditorView {
  contentEl: HTMLElement;
  applyHostAppearance(): void;
}

/**
 * Subclasses only add host decoration (appearance attributes + toolbar
 * appearance menu) and paper-toggle persistence on top of the Office Suite
 * views; the engine itself stays untouched.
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

export class OmniSpreadsheetView extends SpreadsheetView implements HostedEditorView {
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
    this.host.decorateEditorView(this, "sheet");
  }

  async onUnloadFile(file: TFile): Promise<void> {
    this.ready = false;
    await super.onUnloadFile(file);
  }

  setTheme(theme: "light" | "dark"): void {
    super.setTheme(theme);
    if (this.ready) this.host.onViewPaperToggle(this, theme);
  }

  applyHostAppearance(): void {
    const paper = this.host.settings.appearance.defaultPaper;
    super.setTheme(paper === "dark" ? "dark" : "light");
    this.host.decorateEditorView(this, "sheet");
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
