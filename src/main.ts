import { Menu, Notice, Plugin, TAbstractFile, TFile, type WorkspaceLeaf } from "obsidian";
import { PptxView } from "../vendor/office-suite/src/presentation/pptx/pptx-view";
import { PdfView } from "../vendor/office-suite/src/presentation/pdf/pdf-view";
import {
  ZOTERO_DEFAULT_PROFILE,
  cloneProfile,
  type PdfColorSchemeProfile,
} from "../vendor/office-suite/src/domain/pdf";
import type { OfficeHost } from "../vendor/office-suite/src/settings/office-settings";
import { normalizeSettings, type OmniOfficeSettings } from "./settings";
import { configureI18n, t } from "./i18n";
import { ExtensionOwnership } from "./core/extensions";
import {
  applyTabAppearance,
  createAppearanceButton,
} from "./core/appearance";
import { OFFICE_EXTENSION_VIEW, VIEW_TYPE_DOCX, VIEW_TYPE_PDF, VIEW_TYPE_PPTX, VIEW_TYPE_SHEET } from "./core/views";
import { openOfficeFile } from "./core/open";
import { buildPdfDocumentOptions } from "./pdf/cmaps";
import { EmbedController } from "./embed/controller";
import { OmniOfficeSettingTab } from "./settings-tab";
import {
  OmniDocxView,
  OmniPdfView,
  OmniPptxView,
  OmniSpreadsheetView,
  type EditorKind,
  type HostedEditorView,
} from "./views";

const TOOLBAR_SELECTORS: Record<EditorKind, string> = {
  docx: ".docx-editor-toolbar",
  sheet: ".sheet-toolbar",
  pptx: ".office-pptx-toolbar-container",
  pdf: ".pdf-editor-toolbar-wrap",
};

export default class OmniOfficePlugin extends Plugin {
  settings: OmniOfficeSettings = normalizeSettings(null);
  officeHost!: OfficeHost;
  embedController!: EmbedController;

  private ownership!: ExtensionOwnership;
  private colorSchemeListeners: Array<() => void> = [];
  private pdfCmapFallbackNotified = false;

  async onload(): Promise<void> {
    this.settings = normalizeSettings(await this.loadData());
    configureI18n(() => this.settings.language);
    this.officeHost = this.createOfficeHost();

    this.registerViews();
    this.registerCommands();
    this.registerFileMenu();

    this.ownership = new ExtensionOwnership(this.app, (message) => new Notice(message));
    this.ownership.sync(this.settings.pdfOwned);

    this.embedController = new EmbedController(this);
    this.embedController.register();

    this.addSettingTab(new OmniOfficeSettingTab(this.app, this));

    this.refreshAppearance();
    this.app.workspace.trigger("parse-style-settings");
  }

  onunload(): void {
    try {
      this.embedController?.dispose();
    } catch (err) {
      console.warn("[OmniOffice] embed controller dispose error:", err);
    }
    try {
      this.ownership?.dispose();
    } catch (err) {
      console.warn("[OmniOffice] extension ownership dispose error:", err);
    }
    void this.saveSettings();
  }

  async saveSettings(): Promise<void> {
    await this.saveData(this.settings);
  }

  // ------------------------------------------------------------------
  // OfficeHost implementation (PDF color schemes + host-injected pdf.js options)
  // ------------------------------------------------------------------

  private createOfficeHost(): OfficeHost {
    return new HostBridge(this);
  }

  onColorSchemeChanged(listener: () => void): () => void {
    this.colorSchemeListeners.push(listener);
    return () => {
      this.colorSchemeListeners = this.colorSchemeListeners.filter((l) => l !== listener);
    };
  }

  notifyColorSchemeChanged(): void {
    for (const listener of this.colorSchemeListeners) {
      try {
        listener();
      } catch (err) {
        console.error("[OmniOffice] color scheme listener error:", err);
      }
    }
  }

  getColorSchemeForFile(filePath: string): PdfColorSchemeProfile {
    const office = this.settings.office;
    if (office.pdfFileSchemes[filePath]) return office.pdfFileSchemes[filePath];
    const defaultProfile =
      office.pdfProfiles.find((p) => p.id === office.pdfDefaultProfileId) ||
      office.pdfProfiles[0] ||
      ZOTERO_DEFAULT_PROFILE;
    return cloneProfile(defaultProfile);
  }

  async setColorSchemeForFile(filePath: string, scheme: PdfColorSchemeProfile): Promise<void> {
    this.settings.office.pdfFileSchemes[filePath] = scheme;
    await this.saveSettings();
    this.notifyColorSchemeChanged();
  }

  onPdfCmapFallback(reason: string): void {
    console.warn("[OmniOffice] PDF CMap fallback:", reason);
    if (this.pdfCmapFallbackNotified) return;
    this.pdfCmapFallbackNotified = true;
    new Notice(t("noticePdfCmapFallback"));
  }

  // ------------------------------------------------------------------
  // Views & appearance
  // ------------------------------------------------------------------

  private registerViews(): void {
    this.registerView(VIEW_TYPE_DOCX, (leaf: WorkspaceLeaf) => new OmniDocxView(leaf, this));
    this.registerView(VIEW_TYPE_SHEET, (leaf: WorkspaceLeaf) => new OmniSpreadsheetView(leaf, this));
    this.registerView(VIEW_TYPE_PPTX, (leaf: WorkspaceLeaf) => new OmniPptxView(leaf, this));
    this.registerView(VIEW_TYPE_PDF, (leaf: WorkspaceLeaf) => new OmniPdfView(leaf, this));
  }

  /** Apply host appearance attrs + attach the appearance menu button to the toolbar. */
  decorateEditorView(view: HostedEditorView, kind: EditorKind): void {
    const el = view.contentEl;
    if (!el) return;
    applyTabAppearance(el, this.settings);
    el.setAttribute("data-omni-editor-kind", kind);
    const toolbar = el.querySelector<HTMLElement>(TOOLBAR_SELECTORS[kind]);
    if (toolbar && !toolbar.querySelector(".omni-appearance-btn")) {
      createAppearanceButton(this, "tab", toolbar);
    }
  }

  /** Persist the toolbar light/dark paper toggle as the default paper preference. */
  onViewPaperToggle(view: HostedEditorView, theme: "light" | "dark"): void {
    void view;
    const next = theme === "dark" ? "dark" : "light";
    if (this.settings.appearance.defaultPaper === next) return;
    this.settings.appearance.defaultPaper = next;
    void this.saveSettings();
    this.refreshAppearance();
  }

  /** Re-apply appearance settings to every open editor and every live embed. */
  refreshAppearance(): void {
    const types = [VIEW_TYPE_DOCX, VIEW_TYPE_SHEET, VIEW_TYPE_PPTX, VIEW_TYPE_PDF];
    for (const type of types) {
      for (const leaf of this.app.workspace.getLeavesOfType(type)) {
        const view = leaf.view as Partial<HostedEditorView>;
        try {
          view.applyHostAppearance?.();
        } catch (err) {
          console.warn("[OmniOffice] applyHostAppearance failed:", err);
        }
      }
    }
    this.embedController?.refreshAppearance();
  }

  /** Called after the settings page changes any value. */
  async applySettingsChanged(changed: { language?: boolean; extensions?: boolean; appearance?: boolean }): Promise<void> {
    if (changed.language) configureI18n(() => this.settings.language);
    if (changed.extensions) this.syncExtensions();
    if (changed.appearance) this.refreshAppearance();
    await this.saveSettings();
  }

  /** Reconcile extension ownership with the current `pdfOwned` preference. */
  syncExtensions(): void {
    const result = this.ownership.sync(this.settings.pdfOwned);
    if (result.claimed.includes("pdf")) new Notice(t("noticePdfOwned"));
  }

  async setPdfOwned(owned: boolean): Promise<void> {
    if (this.settings.pdfOwned === owned) return;
    this.settings.pdfOwned = owned;
    this.syncExtensions();
    if (!owned) new Notice(t("noticePdfRestored"));
    await this.saveSettings();
  }

  async openFile(file: TFile, fragment?: Parameters<typeof openOfficeFile>[2]): Promise<void> {
    await openOfficeFile(this, file, fragment);
  }

  // ------------------------------------------------------------------
  // Commands & menus
  // ------------------------------------------------------------------

  private registerCommands(): void {
    this.addCommand({
      id: "open-current-file",
      name: t("cmdOpenInOmni"),
      checkCallback: (checking: boolean) => {
        const file = this.app.workspace.getActiveFile();
        if (!file || !(file.extension.toLowerCase() in OFFICE_EXTENSION_VIEW)) return false;
        if (!checking) void this.openFile(file);
        return true;
      },
    });

    const pptxCommand = (
      id: string,
      name: string,
      run: (view: PptxView) => void,
    ): void => {
      this.addCommand({
        id,
        name: t(name),
        checkCallback: (checking: boolean) => {
          const view = this.app.workspace.getActiveViewOfType(PptxView);
          if (!view) return false;
          if (!checking) run(view);
          return true;
        },
      });
    };
    pptxCommand("pptx-slideshow", "cmdPptxSlideshow", (v) => v.onStartSlideshow());
    pptxCommand("pptx-next-slide", "cmdPptxNext", (v) => v.onNextSlide());
    pptxCommand("pptx-prev-slide", "cmdPptxPrev", (v) => v.onPrevSlide());
    pptxCommand("pptx-toggle-notes", "cmdPptxToggleNotes", (v) => v.onToggleNotes());
    pptxCommand("pptx-toggle-sidebar", "cmdPptxToggleSidebar", (v) => v.onToggleSidebar());
    pptxCommand("pptx-export-markdown", "cmdPptxExportMd", (v) => void v.onExportMarkdown());
    pptxCommand("pptx-copy-slide-link", "cmdPptxCopyLink", (v) => void v.onCopySlideLink());

    const pdfCommand = (
      id: string,
      name: string,
      run: (view: PdfView) => void,
    ): void => {
      this.addCommand({
        id,
        name: t(name),
        checkCallback: (checking: boolean) => {
          const view = this.app.workspace.getActiveViewOfType(PdfView);
          if (!view) return false;
          if (!checking) run(view);
          return true;
        },
      });
    };
    pdfCommand("pdf-export-annotations", "cmdPdfExport", (v) => void v.onExportMarkdown());
    pdfCommand("pdf-customize-color-scheme", "cmdPdfColorScheme", (v) => v.onOpenColorSchemeModal());
    pdfCommand("pdf-copy-reference-link", "cmdPdfCopyLink", (v) => void v.onCopyReference());
    pdfCommand("pdf-save-document", "cmdPdfSave", (v) => void v.requestSave());
    pdfCommand("pdf-rotate-page", "cmdPdfRotate", (v) => void v.onRotatePage());
  }

  private registerFileMenu(): void {
    this.registerEvent(
      this.app.workspace.on("file-menu", (menu: Menu, file: TAbstractFile) => {
        if (!(file instanceof TFile)) return;
        const ext = file.extension.toLowerCase();
        if (!(ext in OFFICE_EXTENSION_VIEW)) return;
        menu.addItem((item) => {
          item
            .setTitle(t("menuOpenInOmni"))
            .setIcon("file-text")
            .onClick(() => void this.openFile(file));
        });
      }),
    );
  }
}

/** Narrow adapter from the plugin to the Office Suite view contract. */
class HostBridge implements OfficeHost {
  constructor(private readonly plugin: OmniOfficePlugin) {}

  get settings() {
    return this.plugin.settings.office;
  }

  async saveSettings(): Promise<void> {
    await this.plugin.saveSettings();
  }

  onColorSchemeChanged(listener: () => void): () => void {
    return this.plugin.onColorSchemeChanged(listener);
  }

  notifyColorSchemeChanged(): void {
    this.plugin.notifyColorSchemeChanged();
  }

  getColorSchemeForFile(filePath: string): PdfColorSchemeProfile {
    return this.plugin.getColorSchemeForFile(filePath);
  }

  async setColorSchemeForFile(filePath: string, scheme: PdfColorSchemeProfile): Promise<void> {
    await this.plugin.setColorSchemeForFile(filePath, scheme);
  }

  pdfDocumentOptions(): Record<string, unknown> {
    return buildPdfDocumentOptions(this.plugin.settings.pdfCmapUrl);
  }

  notifyPdfCmapFallback(reason: string): void {
    this.plugin.onPdfCmapFallback(reason);
  }
}
