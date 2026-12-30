import { NATIVE_PDF_VIEW_TYPE, OFFICE_EXTENSION_VIEW } from "./views";
import { getViewRegistryInternal, type ViewRegistryInternal } from "../util/internal-types";
import { t } from "../i18n";

export interface ExtensionSyncResult {
  claimed: string[];
  conflicts: string[];
}

/**
 * Single writer for extension -> view ownership.
 *
 * Claims each Office extension individually so one conflict (another plugin
 * already owns `.docx`) never aborts the rest. Conflicts are aggregated into a
 * single actionable notice instead of failing silently or spamming. PDF has a
 * dedicated ownership toggle: off hands `.pdf` back to Obsidian's native view.
 */
export class ExtensionOwnership {
  private readonly claims = new Map<string, string>();
  private readonly registry: ViewRegistryInternal | null;
  private lastConflictKey = "";
  private releasedNativePdf = false;

  constructor(
    app: unknown,
    private readonly notify: (message: string) => void,
  ) {
    this.registry = getViewRegistryInternal(app);
  }

  private extensionMap(): Map<string, string> | null {
    const vr = this.registry as unknown as { extensionMap?: unknown } | null;
    if (vr && vr.extensionMap instanceof Map) {
      return vr.extensionMap as Map<string, string>;
    }
    return null;
  }

  private restoreNativePdf(): void {
    const map = this.extensionMap();
    if (map && map.get("pdf") === NATIVE_PDF_VIEW_TYPE) {
      this.releasedNativePdf = false;
      return;
    }
    try {
      this.registry?.registerExtensions?.(["pdf"], NATIVE_PDF_VIEW_TYPE);
    } catch (err) {
      console.warn("[OmniOffice] failed to restore native pdf view:", err);
    }
    this.releasedNativePdf = false;
  }

  /** Reconcile ownership with the current `pdfOwned` preference. */
  sync(pdfOwned: boolean): ExtensionSyncResult {
    const result: ExtensionSyncResult = { claimed: [], conflicts: [] };
    const desired = new Map<string, string>();
    for (const [ext, viewType] of Object.entries(OFFICE_EXTENSION_VIEW)) {
      if (ext === "pdf" && !pdfOwned) continue;
      desired.set(ext, viewType);
    }

    // Release claims we no longer want (or whose view type changed).
    const stale: string[] = [];
    for (const [ext, viewType] of Array.from(this.claims.entries())) {
      if (desired.get(ext) !== viewType) {
        this.claims.delete(ext);
        stale.push(ext);
      }
    }
    if (stale.length > 0) {
      try {
        this.registry?.unregisterExtensions?.(stale);
      } catch (err) {
        console.warn("[OmniOffice] unregisterExtensions failed:", err);
      }
      if (stale.includes("pdf")) {
        this.restoreNativePdf();
      }
    }

    const map = this.extensionMap();
    for (const [ext, viewType] of desired) {
      if (this.claims.get(ext) === viewType) continue;

      if (ext === "pdf") {
        const current = map?.get("pdf");
        if (current !== undefined && current !== NATIVE_PDF_VIEW_TYPE && current !== viewType) {
          // Another plugin owns .pdf — do not steal it.
          result.conflicts.push(ext);
          continue;
        }
        if (current === NATIVE_PDF_VIEW_TYPE) {
          try {
            this.registry?.unregisterExtensions?.(excludeOtherClaims(["pdf"]));
            this.releasedNativePdf = true;
          } catch (err) {
            console.warn("[OmniOffice] could not release native pdf view:", err);
          }
        }
      } else if (map && map.has(ext)) {
        result.conflicts.push(ext);
        continue;
      }

      let ok = false;
      try {
        this.registry?.registerExtensions?.([ext], viewType);
        ok = true;
      } catch (err) {
        console.warn(`[OmniOffice] could not claim .${ext}:`, err);
      }
      if (ok) {
        this.claims.set(ext, viewType);
        result.claimed.push(ext);
      } else {
        result.conflicts.push(ext);
        if (ext === "pdf") this.restoreNativePdf();
      }
    }

    if (result.conflicts.length > 0) {
      const key = result.conflicts.slice().sort().join(",");
      if (key !== this.lastConflictKey) {
        this.lastConflictKey = key;
        this.notify(t("noticeExtensionConflict", result.conflicts.map((e) => `.${e}`).join(", ")));
      }
    } else {
      this.lastConflictKey = "";
    }
    return result;
  }

  /** Release every claim and hand `.pdf` back to the native reader. */
  dispose(): void {
    const claimed = Array.from(this.claims.keys());
    this.claims.clear();
    if (claimed.length > 0) {
      try {
        this.registry?.unregisterExtensions?.(claimed);
      } catch (err) {
        console.warn("[OmniOffice] failed to release extensions on unload:", err);
      }
    }
    if (claimed.includes("pdf") || this.releasedNativePdf) {
      this.restoreNativePdf();
    }
  }

  get claimedExtensions(): string[] {
    return Array.from(this.claims.keys());
  }
}

function excludeOtherClaims(_exts: string[]): string[] {
  return ["pdf"];
}
