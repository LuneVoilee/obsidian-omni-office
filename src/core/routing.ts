/**
 * Extension-to-view routing policy (pure logic — no Obsidian runtime import).
 *
 * View type ids are asserted against upstream constants in tests so an
 * upstream rename shows up immediately after a subtree pull.
 */

export const ANY_VIEW_TYPE = "any-viewer-file";

export const OFFICE_VIEW_TYPE_DOCX = "docx-editor-view";
export const OFFICE_VIEW_TYPE_SHEET = "spreadsheet-editor-view";
export const OFFICE_VIEW_TYPE_PPTX = "pptx-view";
export const OFFICE_VIEW_TYPE_PDF = "pdf-editor-view";

/** Native core PDF view type registered by Obsidian itself. */
export const NATIVE_PDF_VIEW_TYPE = "pdf";

export type ExtensionHandler = "office" | "any-viewer" | "native";

export interface RoutingSettings {
  /** Explicit per-extension handler overrides; missing keys use default. */
  handlers: Record<string, ExtensionHandler>;
}

/** Minimal structural subset of AnyViewerSettings used for routing. */
export interface FormatToggleSettings {
  enableDocx: boolean;
  enableSheet: boolean;
  enablePptx: boolean;
  enableHtml: boolean;
  enableText: boolean;
  enableIwork: boolean;
}

/** Extensions Office Suite can open, mapped to their editor view type. */
export const OFFICE_EXTENSIONS: Readonly<Record<string, string>> = {
  docx: OFFICE_VIEW_TYPE_DOCX,
  xlsx: OFFICE_VIEW_TYPE_SHEET,
  csv: OFFICE_VIEW_TYPE_SHEET,
  tsv: OFFICE_VIEW_TYPE_SHEET,
  pptx: OFFICE_VIEW_TYPE_PPTX,
  pdf: OFFICE_VIEW_TYPE_PDF,
};

/** Extensions the host exposes in routing settings (same order for UI). */
export const ROUTABLE_EXTENSIONS = ["docx", "xlsx", "csv", "tsv", "pptx", "pdf"] as const;

const ANY_VIEWER_GROUP_EXTS: Readonly<Record<keyof FormatToggleSettings, readonly string[]>> = {
  enableDocx: ["docx"],
  enableSheet: ["xlsx", "xls", "csv", "tsv"],
  enablePptx: ["pptx"],
  enableHtml: ["html", "htm", "shtml", "xht", "xhtml"],
  enableText: ["txt"],
  enableIwork: ["pages", "key", "keynote", "numbers"],
};

export function defaultRoutingSettings(): RoutingSettings {
  return { handlers: {} };
}

function isAllowedHandlerForExt(ext: string, value: unknown): value is ExtensionHandler {
  if (value !== "office" && value !== "any-viewer" && value !== "native") return false;
  if (value === "any-viewer" && ext === "pdf") return false; // Any Viewer never claims PDF
  if (value === "native" && ext !== "pdf") return false; // Non-PDF choices are Office vs Any Viewer
  return ext in OFFICE_EXTENSIONS;
}

/** Validate unknown persisted routing data into a clean RoutingSettings. */
export function normalizeRoutingSettings(raw: unknown): RoutingSettings {
  const out = defaultRoutingSettings();
  if (!raw || typeof raw !== "object") return out;
  const handlers = (raw as Record<string, unknown>).handlers;
  if (!handlers || typeof handlers !== "object") return out;
  for (const [ext, value] of Object.entries(handlers as Record<string, unknown>)) {
    const normalizedExt = ext.toLowerCase();
    if (isAllowedHandlerForExt(normalizedExt, value)) {
      out.handlers[normalizedExt] = value;
    }
  }
  return out;
}

/** True when Any Viewer's own format switch allows this extension. */
export function anyViewerFormatEnabled(ext: string, toggles: FormatToggleSettings): boolean {
  const e = ext.toLowerCase();
  for (const key of Object.keys(ANY_VIEWER_GROUP_EXTS) as Array<keyof FormatToggleSettings>) {
    if (ANY_VIEWER_GROUP_EXTS[key].includes(e)) return toggles[key];
  }
  return false;
}

export function anyViewerCanViewExt(ext: string): boolean {
  const e = ext.toLowerCase();
  return Object.values(ANY_VIEWER_GROUP_EXTS).some((list) => list.includes(e));
}

export function officeCanViewExt(ext: string): boolean {
  return ext.toLowerCase() in OFFICE_EXTENSIONS;
}

/**
 * Effective tab-open owner for an extension. Inline `![[...]]` embeds are NOT
 * affected by this — Any Viewer's embed renderer + format toggles own those.
 */
export function effectiveTabHandler(
  ext: string,
  routing: RoutingSettings,
  toggles: FormatToggleSettings,
): ExtensionHandler {
  const e = ext.toLowerCase();
  if (!(e in OFFICE_EXTENSIONS)) {
    return anyViewerFormatEnabled(e, toggles) ? "any-viewer" : "native";
  }
  const configured = routing.handlers[e] ?? "office";
  if (configured === "any-viewer") {
    return anyViewerFormatEnabled(e, toggles) ? "any-viewer" : "native";
  }
  if (configured === "native") return "native";
  return "office";
}

export interface ExtensionPlan {
  /** office viewType -> extension list to claim. */
  office: Array<{ ext: string; viewType: string }>;
  anyViewer: Array<{ ext: string; viewType: string }>;
  /** True when PDF should be left to Obsidian's native "pdf" view. */
  nativePdf: boolean;
}

/**
 * Compute a disjoint assignment of extensions to editor/viewer views.
 * Extensions not listed in either list stay with native or other plugins.
 */
export function computeExtensionPlan(routing: RoutingSettings, toggles: FormatToggleSettings): ExtensionPlan {
  const plan: ExtensionPlan = { office: [], anyViewer: [], nativePdf: false };

  for (const ext of Object.keys(OFFICE_EXTENSIONS)) {
    const handler = effectiveTabHandler(ext, routing, toggles);
    if (handler === "office") {
      plan.office.push({ ext, viewType: OFFICE_EXTENSIONS[ext] });
    } else if (handler === "any-viewer") {
      plan.anyViewer.push({ ext, viewType: ANY_VIEW_TYPE });
    } else if (ext === "pdf") {
      plan.nativePdf = true;
    }
  }

  // Non-Office extensions that Any Viewer owns exclusively (xls, html, txt, iwork).
  for (const list of Object.values(ANY_VIEWER_GROUP_EXTS)) {
    for (const ext of list) {
      if (ext in OFFICE_EXTENSIONS) continue;
      if (anyViewerFormatEnabled(ext, toggles)) {
        plan.anyViewer.push({ ext, viewType: ANY_VIEW_TYPE });
      }
    }
  }

  return plan;
}
