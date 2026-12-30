import { normalizeKeys, type Overrides } from "./core/sheet-keys";
import {
  BUILT_IN_PROFILES,
  ZOTERO_DEFAULT_PROFILE,
  cloneProfile,
  ensureValidProfile,
  type PdfColorSchemeProfile,
} from "../vendor/office-suite/src/domain/pdf";
import {
  DEFAULT_OFFICE_SETTINGS,
  normalizeSettings as normalizeOfficeSettings,
  type OfficeSuiteSettings,
} from "../vendor/office-suite/src/settings/office-settings";

export type LanguagePref = "auto" | "zh" | "en";
export type SkinId = "office-native" | "obsidian-native" | "compact-flat";
export type PaperMode = "light" | "dark" | "sepia";
export type TableGridStyle = "spreadsheet" | "horizontal" | "minimal";
export type TableStripeMode = "on" | "off";
export type TableDensity = "comfortable" | "compact";
export type TableRadius = "default" | "rounded" | "flat" | "square";
export type CellOverrideMode = "preserve" | "theme";

export interface TableStyleSettings {
  style: TableGridStyle;
  stripes: TableStripeMode;
  density: TableDensity;
  radius: TableRadius;
  cellOverride: CellOverrideMode;
}

export interface AppearanceSettings {
  /** Skin preset for tab editors. */
  tabSkin: SkinId;
  /** Skin preset for inline `![[...]]` embeds. */
  embedSkin: SkinId;
  /** Default paper mode shared by editors and embeds (PDF adds sepia). */
  defaultPaper: PaperMode;
  sheetFollowTheme: boolean;
  table: TableStyleSettings;
}

export interface EmbedSettings {
  enableDocx: boolean;
  enableSheet: boolean;
  enablePptx: boolean;
  enablePdf: boolean;
  showHeader: boolean;
  /** Max height (px) of an inline embed before it scrolls internally. */
  embedMaxHeight: number;
  /** Read-only embed grid cap; larger sheets show a hint + open-in-tab button. */
  maxRows: number;
  maxCols: number;
}

export interface OmniOfficeSettings {
  format: 2;
  language: LanguagePref;
  sheetKeys: Overrides;
  appearance: AppearanceSettings;
  embeds: EmbedSettings;
  /** True while Omni Office owns the `.pdf` tab extension (native reader otherwise). */
  pdfOwned: boolean;
  /** Offline-first PDF CMap source, embedded CJK tables are always tried first. */
  pdfCmapUrl: string;
  /** Office Suite PDF + PPTX settings (color scheme profiles, slideshow prefs). */
  office: OfficeSuiteSettings;
  /** Snapshot of the raw pre-migration data (kept so upgrades never lose fields). */
  legacySnapshot?: unknown;
}

export const DEFAULT_SETTINGS: OmniOfficeSettings = {
  format: 2,
  language: "auto",
  sheetKeys: {},
  appearance: {
    tabSkin: "office-native",
    embedSkin: "compact-flat",
    defaultPaper: "light",
    sheetFollowTheme: true,
    table: {
      style: "spreadsheet",
      stripes: "off",
      density: "comfortable",
      radius: "default",
      cellOverride: "preserve",
    },
  },
  embeds: {
    enableDocx: true,
    enableSheet: true,
    enablePptx: true,
    enablePdf: true,
    showHeader: true,
    embedMaxHeight: 420,
    maxRows: 100,
    maxCols: 30,
  },
  pdfOwned: true,
  pdfCmapUrl: "https://unpkg.com/pdfjs-dist@3.11.174/cmaps/",
  office: {
    ...DEFAULT_OFFICE_SETTINGS,
    pdfProfiles: BUILT_IN_PROFILES.map((p) => cloneProfile(p, p.id, p.name)),
    pdfFileSchemes: {},
  },
};

const SKINS: readonly SkinId[] = ["office-native", "obsidian-native", "compact-flat"];
const PAPERS: readonly PaperMode[] = ["light", "dark", "sepia"];
const TABLE_STYLES: readonly TableGridStyle[] = ["spreadsheet", "horizontal", "minimal"];
const STRIPES: readonly TableStripeMode[] = ["on", "off"];
const DENSITIES: readonly TableDensity[] = ["comfortable", "compact"];
const RADII: readonly TableRadius[] = ["default", "rounded", "flat", "square"];
const OVERRIDES: readonly CellOverrideMode[] = ["preserve", "theme"];
const LANGUAGES: readonly LanguagePref[] = ["auto", "zh", "en"];

function pick<T extends string>(value: unknown, allowed: readonly T[], fallback: T): T {
  return typeof value === "string" && (allowed as readonly string[]).includes(value)
    ? (value as T)
    : fallback;
}

function clampInt(value: unknown, min: number, max: number, fallback: number): number {
  // Only finite numbers (or a non-empty numeric string) are accepted. null,
  // "", booleans and arrays previously coerced to 0 and got clamped to the
  // lower bound (10 rows / 5 cols / 100px) — corrupt values now fall back.
  let n: number;
  if (typeof value === "number") {
    n = value;
  } else if (typeof value === "string" && value.trim() !== "") {
    n = Number(value.trim());
  } else {
    return fallback;
  }
  if (!Number.isFinite(n)) return fallback;
  return Math.max(min, Math.min(max, Math.round(n)));
}

function asRecord(value: unknown): Record<string, unknown> {
  return value && typeof value === "object" ? (value as Record<string, unknown>) : {};
}

function normalizeTable(raw: unknown): TableStyleSettings {
  const rec = asRecord(raw);
  return {
    style: pick(rec.style, TABLE_STYLES, DEFAULT_SETTINGS.appearance.table.style),
    stripes: pick(rec.stripes, STRIPES, DEFAULT_SETTINGS.appearance.table.stripes),
    density: pick(rec.density, DENSITIES, DEFAULT_SETTINGS.appearance.table.density),
    radius: pick(rec.radius, RADII, DEFAULT_SETTINGS.appearance.table.radius),
    cellOverride: pick(rec.cellOverride, OVERRIDES, DEFAULT_SETTINGS.appearance.table.cellOverride),
  };
}

function normalizeAppearance(raw: unknown): AppearanceSettings {
  const rec = asRecord(raw);
  return {
    tabSkin: pick(rec.tabSkin, SKINS, DEFAULT_SETTINGS.appearance.tabSkin),
    embedSkin: pick(rec.embedSkin, SKINS, DEFAULT_SETTINGS.appearance.embedSkin),
    defaultPaper: pick(rec.defaultPaper, PAPERS, DEFAULT_SETTINGS.appearance.defaultPaper),
    sheetFollowTheme: typeof rec.sheetFollowTheme === "boolean" ? rec.sheetFollowTheme :
      rec.defaultPaper !== "dark" && rec.defaultPaper !== "sepia",
    table: normalizeTable(rec.table),
  };
}

/** v0.1 stored the Any Viewer section as `{ format, settings: { ... } }`. */
function legacyAnyViewerSettings(legacyAnyViewer: unknown): Record<string, unknown> {
  const section = asRecord(legacyAnyViewer);
  const inner = asRecord(section.settings);
  return Object.keys(inner).length > 0 ? inner : section;
}

function normalizeEmbeds(raw: unknown, legacyAnyViewer: unknown): EmbedSettings {
  const rec = asRecord(raw);
  const legacy = legacyAnyViewerSettings(legacyAnyViewer);
  const bool = (key: keyof EmbedSettings, legacyKey: string, fallback: boolean): boolean => {
    const current = rec[key];
    if (typeof current === "boolean") return current;
    const previous = legacy[legacyKey];
    if (typeof previous === "boolean") return previous;
    return fallback;
  };
  const maxRows = rec.maxRows !== undefined
    ? clampInt(rec.maxRows, 10, 500, DEFAULT_SETTINGS.embeds.maxRows)
    : DEFAULT_SETTINGS.embeds.maxRows;
  const maxCols = rec.maxCols !== undefined
    ? clampInt(rec.maxCols, 5, 100, DEFAULT_SETTINGS.embeds.maxCols)
    : DEFAULT_SETTINGS.embeds.maxCols;
  const legacySection = asRecord(legacyAnyViewer);
  const legacyHeight = legacy.embedMaxHeight !== undefined ? legacy.embedMaxHeight : legacySection.embedMaxHeight;
  const embedMaxHeight = rec.embedMaxHeight !== undefined
    ? clampInt(rec.embedMaxHeight, 100, 2000, DEFAULT_SETTINGS.embeds.embedMaxHeight)
    : legacyHeight !== undefined
      ? clampInt(legacyHeight, 100, 2000, DEFAULT_SETTINGS.embeds.embedMaxHeight)
      : DEFAULT_SETTINGS.embeds.embedMaxHeight;
  return {
    enableDocx: bool("enableDocx", "enableDocx", DEFAULT_SETTINGS.embeds.enableDocx),
    enableSheet: bool("enableSheet", "enableSheet", DEFAULT_SETTINGS.embeds.enableSheet),
    enablePptx: bool("enablePptx", "enablePptx", DEFAULT_SETTINGS.embeds.enablePptx),
    enablePdf: bool("enablePdf", "enablePdf", DEFAULT_SETTINGS.embeds.enablePdf),
    showHeader: bool("showHeader", "showEmbedHeader", DEFAULT_SETTINGS.embeds.showHeader),
    embedMaxHeight,
    maxRows,
    maxCols,
  };
}

/**
 * Validate persisted data. Accepts both the v1.0 envelope (`format: 2`) and the
 * legacy v0.1 merged envelope (`{format: 1, routing, anyViewer, officeSuite}`)
 * plus legacy raw Office Suite settings, so upgrades keep user PDF profiles.
 */
export function normalizeSettings(raw: unknown): OmniOfficeSettings {
  if (!raw || typeof raw !== "object") return cloneDefaults();
  const rec = raw as Record<string, unknown>;

  // Legacy v0.1 envelopes have `format: 1` (or no format).
  const legacyOffice = rec.officeSuite ?? rec.office;
  const legacyAnyViewer = rec.anyViewer;
  const legacyRouting = asRecord(rec.routing);
  const legacyHandlers = asRecord(legacyRouting.handlers);

  const office = normalizeOfficeSettings(legacyOffice ?? raw);
  if (!office.pdfProfiles || office.pdfProfiles.length === 0) {
    office.pdfProfiles = BUILT_IN_PROFILES.map((p) => cloneProfile(p, p.id, p.name));
  }
  if (!office.pdfProfiles.some((p) => p.id === office.pdfDefaultProfileId)) {
    office.pdfDefaultProfileId = ZOTERO_DEFAULT_PROFILE.id;
  }

  const appearance = normalizeAppearance(rec.appearance);
  // Legacy Any Viewer setting: tableStripe toggled zebra rows.
  const legacyAv = legacyAnyViewerSettings(rec.anyViewer);
  if (legacyAnyViewer !== undefined && typeof legacyAv.tableStripe === "boolean") {
    const tableRec = asRecord(asRecord(rec.appearance).table);
    if (tableRec.stripes === undefined) {
      appearance.table.stripes = legacyAv.tableStripe ? "on" : "off";
    }
  }

  let pdfOwned = DEFAULT_SETTINGS.pdfOwned;
  if (typeof rec.pdfOwned === "boolean") {
    pdfOwned = rec.pdfOwned;
  } else if (legacyHandlers.pdf === "native") {
    pdfOwned = false;
  }

  const language = rec.language !== undefined
    ? pick(rec.language, LANGUAGES, DEFAULT_SETTINGS.language)
    : legacyAnyViewer !== undefined
      ? pick(legacyAv.language, LANGUAGES, DEFAULT_SETTINGS.language)
      : DEFAULT_SETTINGS.language;

  // Empty string means "offline only" (embedded tables, no network fallback).
  // Only an absent / non-string value falls back to the default CDN URL.
  let cmapUrl: string;
  if (typeof rec.pdfCmapUrl === "string") {
    const trimmed = rec.pdfCmapUrl.trim();
    cmapUrl = trimmed.toLowerCase() === "off" || trimmed.toLowerCase() === "none" ? "" : trimmed;
  } else {
    cmapUrl = DEFAULT_SETTINGS.pdfCmapUrl;
  }

  const settings: OmniOfficeSettings = {
    format: 2,
    language,
    sheetKeys: normalizeKeys(asRecord(rec.sheetKeys)),
    appearance,
    embeds: normalizeEmbeds(rec.embeds, legacyAnyViewer),
    pdfOwned,
    pdfCmapUrl: cmapUrl,
    office,
  };
  const isLegacyEnvelope =
    rec.format !== 2 ||
    rec.officeSuite !== undefined ||
    rec.anyViewer !== undefined ||
    rec.routing !== undefined;
  if (rec.legacySnapshot !== undefined && rec.legacySnapshot !== null) {
    // Already migrated once: carry the original snapshot verbatim (never nest
    // a snapshot of a snapshot, and never drop it on the next launch).
    settings.legacySnapshot = JSON.parse(JSON.stringify(rec.legacySnapshot));
  } else if (isLegacyEnvelope) {
    settings.legacySnapshot = JSON.parse(JSON.stringify(raw));
  }
  return settings;
}

export function cloneDefaults(): OmniOfficeSettings {
  return JSON.parse(JSON.stringify(DEFAULT_SETTINGS)) as OmniOfficeSettings;
}

/** Deep clone used before persisting snapshots. */
export function cloneSettings(settings: OmniOfficeSettings): OmniOfficeSettings {
  return JSON.parse(JSON.stringify(settings)) as OmniOfficeSettings;
}

/** Legacy PDF profile guard used when seeding imported sections. */
export function normalizeImportedProfiles(raw: unknown): OfficeSuiteSettings | null {
  if (!raw || typeof raw !== "object") return null;
  const rec = raw as Record<string, unknown>;
  if (!Array.isArray(rec.pdfProfiles)) return null;
  const office = normalizeOfficeSettings(raw);
  return office;
}

export { ensureValidProfile, cloneProfile };
export type { PdfColorSchemeProfile };
