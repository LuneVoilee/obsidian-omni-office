import { Menu, Notice, Plugin, TFile, type PluginManifest, type WorkspaceLeaf } from "obsidian";
import AnyViewerPlugin from "../vendor/any-viewer/src/main";
import OfficeSuitePlugin from "../vendor/office-suite/src/main";
import {
  ANY_VIEW_TYPE,
  computeExtensionPlan,
  defaultRoutingSettings,
  NATIVE_PDF_VIEW_TYPE,
  normalizeRoutingSettings,
  OFFICE_EXTENSIONS,
  officeCanViewExt,
  anyViewerCanViewExt,
  type ExtensionHandler,
  type FormatToggleSettings,
  type RoutingSettings,
} from "./core/routing";
import { NamespacedStore } from "./core/storage";
import { installXlsxNamespaceFix } from "./core/xlsx-namespace";
import { installSpreadsheetGridFix } from "./core/sheet-grid-fix";
import { installFormulaEngineFix } from "./core/formula-engine-fix";
import { getViewRegistryInternal, type ViewRegistryInternal } from "./util/internal-types";
import { OmniOfficeSettingTab } from "./settings-tab";
import { t } from "./i18n";

/**
 * Run a sub-plugin's Component.load() lifecycle and await its async onload()
 * completion deterministically (Component.load() itself returns void).
 */
async function loadSubPlugin(sub: Plugin): Promise<void> {
  const originalOnload = sub.onload.bind(sub);
  let onloadPromise: Promise<void> | undefined;
  sub.onload = () => {
    onloadPromise ??= Promise.resolve(originalOnload());
    return onloadPromise;
  };
  sub.load();
  await (onloadPromise ?? sub.onload());
}

export default class OmniOfficePlugin extends Plugin {
  routing: RoutingSettings = defaultRoutingSettings();

  private store!: NamespacedStore;
  private subAv!: AnyViewerPlugin;
  private subOffice!: OfficeSuitePlugin;
  private vr!: ViewRegistryInternal | null;

  /** Extensions currently claimed by us, tracked per owning sub-plugin. */
  private readonly officeClaims = new Map<string, string>();
  private readonly avClaims = new Set<string>();

  async onload(): Promise<void> {
    installXlsxNamespaceFix();
    installSpreadsheetGridFix();
    installFormulaEngineFix(this.app);
    this.vr = getViewRegistryInternal(this.app);
    this.store = new NamespacedStore(this);
    await this.store.init();
    await this.importLegacyDataIfPresent();
    this.routing = normalizeRoutingSettings(this.store.loadSection("routing"));
    const hasAvData = this.store.hasSection("anyViewer");
    const hasOfficeData = this.store.hasSection("officeSuite");

    // Sub-plugins get distinct manifest ids so their settings-tab ids and
    // command namespaces never collide, while `dir` stays the host plugin dir
    // so Any Viewer's lazy chunk loaders find exceljs.js / pptx.js / docx-md.js.
    const avManifest: PluginManifest = {
      ...this.manifest,
      id: `${this.manifest.id}-any-viewer`,
      name: "Omni Office (Any Viewer)",
      dir: this.manifest.dir,
    };
    const officeManifest: PluginManifest = {
      ...this.manifest,
      id: `${this.manifest.id}-office-suite`,
      name: "Omni Office (Office Suite)",
      dir: this.manifest.dir,
    };

    this.subAv = new AnyViewerPlugin(this.app, avManifest);
    this.subOffice = new OfficeSuitePlugin(this.app, officeManifest);
    this.wireSubPluginPersistence();
    this.blockDirectExtensionClaimsDuringOnload();

    // 1. Office Suite first: registers the 4 editor view types and its commands.
    //    Neutralize its direct `pdf` unregister so host's syncExtensions() owns PDF.
    const vr = this.vr;
    const originalUnregister = vr?.unregisterExtensions;
    if (vr && originalUnregister) {
      vr.unregisterExtensions = (exts: string[]) => {
        if (exts.length === 1 && exts[0] === "pdf") return;
        originalUnregister.call(vr, exts);
      };
    }
    try {
      await loadSubPlugin(this.subOffice);
    } finally {
      if (vr && originalUnregister) vr.unregisterExtensions = originalUnregister;
    }

    // 2. Any Viewer second: registers its reader view, embed pipeline, insert manager.
    await loadSubPlugin(this.subAv);

    // 3. Host-owned extension routing (both sets of view types are registered now).
    this.syncExtensions();

    // Persist initial defaults into each section so data.json is self-describing
    // from the first run (sub-plugins otherwise only save on later edits).
    if (!hasAvData) await this.subAv.saveSettings();
    if (!hasOfficeData) await this.subOffice.saveSettings();

    this.addSettingTab(new OmniOfficeSettingTab(this.app, this));
    this.registerMenusAndCommands();

    this.app.workspace.trigger("parse-style-settings");
  }

  private wireSubPluginPersistence(): void {
    this.subAv.loadData = async () => this.store.loadSection("anyViewer");
    this.subAv.saveData = async (data: unknown) => {
      await this.store.saveValue("anyViewer", data);
    };
    this.subAv.applyFormatToggles = () => {
      this.syncExtensions();
    };

    this.subOffice.loadData = async () => this.store.loadSection("officeSuite");
    this.subOffice.saveData = async (data: unknown) => {
      await this.store.saveValue("officeSuite", data);
    };
  }

  private blockDirectExtensionClaimsDuringOnload(): void {
    // Host's syncExtensions() is the single writer of extension -> view mappings.
    this.subAv.registerExtensions = () => undefined;
    this.subOffice.registerExtensions = () => undefined;
  }

  /** Register an extension via the real Plugin method so cleanup is owned by sub. */
  private claimExtension(sub: Plugin, ext: string, viewType: string): boolean {
    try {
      Plugin.prototype.registerExtensions.call(sub, [ext], viewType);
      return true;
    } catch (err) {
      console.warn(`[Omni Office] Could not claim "${ext}" for ${viewType}:`, err);
      return false;
    }
  }

  /** Reconcile ViewRegistry extension claims with routing + format toggles. */
  syncExtensions(): void {
    if (!this.subAv || !this.subOffice || this.vr === undefined) return;
    const toggles: FormatToggleSettings = this.subAv.settings;
    const plan = computeExtensionPlan(this.routing, toggles);
    const desiredOffice = new Map(plan.office.map((item) => [item.ext, item.viewType]));
    const desiredAv = new Set(plan.anyViewer.map((item) => item.ext));

    const toRemove: string[] = [];
    let releasedPdf = false;
    for (const [ext, viewType] of this.officeClaims) {
      if (desiredOffice.get(ext) !== viewType) {
        this.officeClaims.delete(ext);
        toRemove.push(ext);
        if (ext === "pdf") releasedPdf = true;
      }
    }
    for (const ext of this.avClaims) {
      if (!desiredAv.has(ext)) {
        this.avClaims.delete(ext);
        toRemove.push(ext);
      }
    }
    if (toRemove.length > 0) {
      try {
        this.vr?.unregisterExtensions?.(toRemove);
      } catch (err) {
        console.warn("[Omni Office] unregisterExtensions failed:", err);
      }
    }

    // Restore native PDF only when we previously unregistered it for Office Suite.
    if (releasedPdf) {
      try {
        this.vr?.registerExtensions?.(["pdf"], NATIVE_PDF_VIEW_TYPE);
      } catch (err) {
        console.warn("[Omni Office] failed to restore native pdf view:", err);
      }
    }

    for (const [ext, viewType] of desiredOffice) {
      if (this.officeClaims.has(ext)) continue;
      if (ext === "pdf") {
        // OfficeSuite's own flow unregisters core pdf before claiming it.
        this.vr?.unregisterExtensions?.(["pdf"]);
      }
      if (this.claimExtension(this.subOffice, ext, viewType)) {
        this.officeClaims.set(ext, viewType);
      } else if (ext === "pdf") {
        try {
          this.vr?.registerExtensions?.(["pdf"], NATIVE_PDF_VIEW_TYPE);
        } catch {
          // Best effort fallback.
        }
      }
    }

    for (const ext of desiredAv) {
      if (this.avClaims.has(ext)) continue;
      if (this.claimExtension(this.subAv, ext, ANY_VIEW_TYPE)) {
        this.avClaims.add(ext);
      }
    }
  }

  async setRoutingHandler(ext: string, handler: ExtensionHandler): Promise<void> {
    const next = normalizeRoutingSettings({ handlers: { ...this.routing.handlers, [ext]: handler } });
    this.routing = next;
    await this.store.saveRouting(next);
    this.syncExtensions();
  }

  private async openFileWithTarget(file: TFile, target: "office" | "any-viewer"): Promise<void> {
    const ext = file.extension.toLowerCase();
    const viewType = target === "office" ? OFFICE_EXTENSIONS[ext] : ANY_VIEW_TYPE;
    if (!viewType) {
      new Notice(t("noticeOpenFailed", ext));
      return;
    }
    // Open in a fresh tab so switching viewers never discards an unsaved editor buffer.
    const leaf: WorkspaceLeaf = this.app.workspace.getLeaf("tab");
    await leaf.setViewState({
      type: viewType,
      active: true,
      state: { file: file.path },
    });
  }

  private registerMenusAndCommands(): void {
    this.addCommand({
      id: "open-in-office-suite",
      name: t("cmdOpenInOffice"),
      checkCallback: (checking: boolean) => {
        const file = this.app.workspace.getActiveFile();
        if (!file || !officeCanViewExt(file.extension)) return false;
        if (!checking) void this.openFileWithTarget(file, "office");
        return true;
      },
    });

    this.addCommand({
      id: "open-in-any-viewer",
      name: t("cmdOpenInAnyViewer"),
      checkCallback: (checking: boolean) => {
        const file = this.app.workspace.getActiveFile();
        if (!file || !anyViewerCanViewExt(file.extension)) return false;
        if (!checking) void this.openFileWithTarget(file, "any-viewer");
        return true;
      },
    });

    this.registerEvent(
      this.app.workspace.on("file-menu", (menu: Menu, file) => {
        if (!(file instanceof TFile)) return;
        const ext = file.extension.toLowerCase();
        if (officeCanViewExt(ext)) {
          menu.addItem((item) => {
            item.setTitle(t("menuOpenInOffice"))
              .setIcon("pencil")
              .onClick(() => void this.openFileWithTarget(file, "office"));
          });
        }
        if (anyViewerCanViewExt(ext)) {
          menu.addItem((item) => {
            item.setTitle(t("menuOpenInAnyViewer"))
              .setIcon("book-open")
              .onClick(() => void this.openFileWithTarget(file, "any-viewer"));
          });
        }
      }),
    );
  }

  /** One-time import of data.json from legacy plugin folders (old merged id and upstreams). */
  private async importLegacyDataIfPresent(): Promise<void> {
    const configDir = this.app.vault.configDir;
    const adapter = this.app.vault.adapter;
    const importSection = async (
      legacyId: string,
      key: "anyViewer" | "officeSuite",
    ) => {
      try {
        const path = `${configDir}/plugins/${legacyId}/data.json`;
        if (!(await adapter.exists(path))) return;
        const parsed: unknown = JSON.parse(await adapter.read(path));
        await this.store.seedSectionIfAbsent(key, parsed);
      } catch (err) {
        console.warn(`[Omni Office] Legacy settings import skipped for ${legacyId}:`, err);
      }
    };
    // The plugin was previously published under the id "office-any-viewer";
    // its data.json holds all three namespaced sections.
    try {
      const legacyHostPath = `${configDir}/plugins/office-any-viewer/data.json`;
      if (await adapter.exists(legacyHostPath)) {
        const parsed: unknown = JSON.parse(await adapter.read(legacyHostPath));
        if (parsed && typeof parsed === "object") {
          const rec = parsed as Record<string, unknown>;
          await this.store.seedRoutingIfAbsent(rec.routing);
          await this.store.seedSectionIfAbsent("anyViewer", rec.anyViewer);
          await this.store.seedSectionIfAbsent("officeSuite", rec.officeSuite);
        }
      }
    } catch (err) {
      console.warn("[Omni Office] Legacy settings import skipped for office-any-viewer:", err);
    }
    await importSection("any-viewer", "anyViewer");
    await importSection("office-suite", "officeSuite");
  }

  onunload(): void {
    // Sub-plugin unload runs their onunload hooks (saves, pdf restoration)
    // and disposes every command, view, event, embed processor and setting tab
    // registered on the sub-plugin components.
    try {
      this.subAv?.unload();
    } catch (err) {
      console.warn("[Omni Office] Any Viewer unload error:", err);
    }
    try {
      this.subOffice?.unload();
    } catch (err) {
      console.warn("[Omni Office] Office Suite unload error:", err);
    }
    // Component.unload() runs onunload() BEFORE disposers; a pdf-claim disposer
    // could run after OfficeSuite's onunload restored native pdf. Re-assert
    // native pdf ownership last so nothing after us removes it.
    try {
      this.vr?.unregisterExtensions?.(["pdf"]);
      this.vr?.registerExtensions?.(["pdf"], NATIVE_PDF_VIEW_TYPE);
    } catch (err) {
      console.warn("[Omni Office] failed to restore native pdf on unload:", err);
    }
    void this.store?.flush();
  }
}
