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
 * Matches Obsidian's real ViewRegistry contract: `extensionMap` is a plain
 * object (not a Map) and `getTypeByExtension(ext)` is the authoritative owner
 * query. Every claim is verified through that query, every release checks that
 * the current owner is still Omni Office before unregistering, and a replaced
 * native `.pdf` mapping is only restored when it was actually replaced by us.
 */
export class ExtensionOwnership {
  private readonly claims = new Map<string, string>();
  private readonly registry: ViewRegistryInternal | null;
  private lastConflictKey = "";
  /** Original owner recorded when Omni Office replaces an existing `.pdf` mapping. */
  private replacedOriginal: { ext: string; viewType: string | undefined } | null = null;

  constructor(
    app: unknown,
    private readonly notify: (message: string) => void,
  ) {
    this.registry = getViewRegistryInternal(app);
  }

  /** Authoritative owner query against the live registry. */
  private readOwner(ext: string): string | undefined {
    const vr = this.registry;
    if (!vr) return undefined;
    if (typeof vr.getTypeByExtension === "function") {
      try {
        return vr.getTypeByExtension(ext) || undefined;
      } catch {
        /* fall through to the raw map for older / test registries */
      }
    }
    const raw = (vr as { extensionMap?: unknown }).extensionMap;
    if (raw instanceof Map) return raw.get(ext) as string | undefined;
    if (raw && typeof raw === "object") {
      const value = (raw as Record<string, unknown>)[ext];
      return typeof value === "string" ? value : undefined;
    }
    return undefined;
  }

  private hasClaimApi(): boolean {
    return Boolean(this.registry && typeof this.registry.registerExtensions === "function");
  }

  /** Restore the exact mapping that existed before Omni Office took `.pdf`. */
  private restoreReplacedPdf(onlyIfReleasedByUs: boolean): void {
    const original = this.replacedOriginal;
    if (!original) {
      // Nothing was replaced: ensure native pdf is only re-registered if no
      // owner currently exists (registerExtensions throws on existing ones).
      const current = this.readOwner("pdf");
      if (current === undefined) {
        try {
          this.registry?.registerExtensions?.(["pdf"], NATIVE_PDF_VIEW_TYPE);
        } catch (err) {
          console.warn("[Omni Office] failed to restore native pdf view:", err);
        }
      } else if (current === NATIVE_PDF_VIEW_TYPE) {
        /* already native */
      }
      return;
    }
    if (original.ext !== "pdf") {
      this.replacedOriginal = null;
      return;
    }
    const current = this.readOwner("pdf");
    if (onlyIfReleasedByUs && current !== undefined && current !== NATIVE_PDF_VIEW_TYPE) {
      // Someone else took over after us — never delete or replace their mapping.
      this.replacedOriginal = null;
      return;
    }
    if (original.viewType === undefined) {
      if (current === NATIVE_PDF_VIEW_TYPE) {
        try {
          this.registry?.unregisterExtensions?.(["pdf"]);
        } catch (err) {
          console.warn("[Omni Office] failed to clear temporary pdf mapping:", err);
        }
      }
      this.replacedOriginal = null;
      return;
    }
    if (current === original.viewType) {
      this.replacedOriginal = null;
      return;
    }
    // Only restore when the slot is free; if another owner appeared meanwhile,
    // leave it alone.
    if (current === undefined) {
      try {
        this.registry?.registerExtensions?.(["pdf"], original.viewType);
      } catch (err) {
        console.warn("[Omni Office] failed to restore original pdf view:", err);
      }
    }
    this.replacedOriginal = null;
  }

  /** Reconcile ownership with the current `pdfOwned` preference. */
  sync(pdfOwned: boolean): ExtensionSyncResult {
    const result: ExtensionSyncResult = { claimed: [], conflicts: [] };
    const desired = new Map<string, string>();
    for (const [ext, viewType] of Object.entries(OFFICE_EXTENSION_VIEW)) {
      if (ext === "pdf" && !pdfOwned) continue;
      desired.set(ext, viewType);
    }

    // Release claims we no longer want, but only while we still own them.
    const stale: string[] = [];
    for (const [ext, viewType] of Array.from(this.claims.entries())) {
      if (desired.get(ext) !== viewType) {
        this.claims.delete(ext);
        stale.push(ext);
      }
    }
    if (stale.length > 0) {
      const ownedByUs = stale.filter((ext) => this.readOwner(ext) === OFFICE_EXTENSION_VIEW[ext]);
      if (ownedByUs.length > 0) {
        try {
          this.registry?.unregisterExtensions?.(ownedByUs);
        } catch (err) {
          console.warn("[Omni Office] unregisterExtensions failed:", err);
        }
      }
      if (stale.includes("pdf") && !desired.has("pdf")) {
        this.restoreReplacedPdf(true);
      }
    }

    if (!this.hasClaimApi()) {
      // Without the registration API nothing can be claimed; never report
      // success when the contract is missing.
      for (const ext of desired.keys()) {
        if (this.claims.get(ext) !== desired.get(ext)) result.conflicts.push(ext);
      }
      return result;
    }

    for (const [ext, viewType] of desired) {
      if (this.claims.get(ext) === viewType && this.readOwner(ext) === viewType) continue;
      // If we previously claimed this ext but someone replaced the mapping,
      // forget our claim first.
      if (this.claims.get(ext) === viewType && this.readOwner(ext) !== viewType) {
        this.claims.delete(ext);
      }

      const current = this.readOwner(ext);
      if (current === viewType) {
        // Already pointing at our view (e.g. registered on a previous load).
        this.claims.set(ext, viewType);
        result.claimed.push(ext);
        continue;
      }
      if (current !== undefined) {
        if (ext !== "pdf" || (current !== NATIVE_PDF_VIEW_TYPE && current !== viewType)) {
          // Another plugin (or an unknown owner) owns this extension: do not steal it.
          result.conflicts.push(ext);
          continue;
        }
        // Native pdf: remember exactly what we replace, then free the slot.
        if (!this.replacedOriginal) {
          this.replacedOriginal = { ext, viewType: current };
        }
        try {
          this.registry?.unregisterExtensions?.([ext]);
        } catch (err) {
          console.warn(`[Omni Office] could not release existing .${ext}:`, err);
          result.conflicts.push(ext);
          continue;
        }
      }

      try {
        this.registry?.registerExtensions?.([ext], viewType);
      } catch (err) {
        console.warn(`[Omni Office] could not claim .${ext}:`, err);
      }
      // Verify through the public query rather than trusting the call.
      if (this.readOwner(ext) === viewType) {
        this.claims.set(ext, viewType);
        result.claimed.push(ext);
      } else {
        result.conflicts.push(ext);
        if (ext === "pdf") this.restoreReplacedPdf(true);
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

  /** Release every claim we still hold and restore a replaced `.pdf` mapping. */
  dispose(): void {
    const owned = Array.from(this.claims.entries())
      .filter(([ext, viewType]) => this.readOwner(ext) === viewType)
      .map(([ext]) => ext);
    this.claims.clear();
    if (owned.length > 0) {
      try {
        this.registry?.unregisterExtensions?.(owned);
      } catch (err) {
        console.warn("[Omni Office] failed to release extensions on unload:", err);
      }
    }
    if (this.replacedOriginal) {
      this.restoreReplacedPdf(true);
    } else if (owned.includes("pdf") && this.readOwner("pdf") === undefined) {
      try {
        this.registry?.registerExtensions?.(["pdf"], NATIVE_PDF_VIEW_TYPE);
      } catch (err) {
        console.warn("[Omni Office] failed to restore native pdf view:", err);
      }
    }
  }

  owns(ext: string): boolean {
    const claim = this.claims.get(ext);
    return claim !== undefined && this.readOwner(ext) === claim;
  }

  get claimedExtensions(): string[] {
    return Array.from(this.claims.keys());
  }
}
