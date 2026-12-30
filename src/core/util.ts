import { Notice, Platform, TFile, normalizePath, type App, type Vault } from "obsidian";
import { t } from "../i18n";

/** Extensions rendered by the Omni Office embed layer. */
export const OFFICE_EMBED_EXTENSIONS = ["docx", "xlsx", "csv", "tsv", "pptx", "pdf"] as const;
export type OfficeExtension = (typeof OFFICE_EMBED_EXTENSIONS)[number];

export function isOfficeExtension(ext: string): ext is OfficeExtension {
  return (OFFICE_EMBED_EXTENSIONS as readonly string[]).includes(ext.toLowerCase());
}

/** Extract a lower-cased extension from a link src (path before fragment). */
export function extensionOfSource(src: string): string {
  const clean = src.split("#")[0].split("?")[0];
  const name = clean.split("/").pop() ?? clean;
  const dot = name.lastIndexOf(".");
  return dot > 0 ? name.slice(dot + 1).toLowerCase() : "";
}

export function formatSize(bytes: number): string {
  if (!Number.isFinite(bytes) || bytes < 0) return "";
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  if (bytes < 1024 * 1024 * 1024) return `${(bytes / 1024 / 1024).toFixed(1)} MB`;
  return `${(bytes / 1024 / 1024 / 1024).toFixed(2)} GB`;
}

const EXT_ICONS: Record<string, string> = {
  docx: "file-text",
  xlsx: "file-spreadsheet",
  csv: "file-spreadsheet",
  tsv: "file-spreadsheet",
  pptx: "presentation",
  pdf: "file-text",
  md: "file-text",
};

export function iconNameForExt(ext: string): string {
  return EXT_ICONS[ext.toLowerCase()] ?? "file";
}

/**
 * Negative-result cache for the basename fallback used when Obsidian's
 * metadata cache does not index Office extensions. Cleared on vault changes.
 */
const basenameMissCache = new Set<string>();

export function clearBasenameMissCache(): void {
  basenameMissCache.clear();
}

export function resolveOfficeFile(app: App, linkpath: string, sourcePath: string): TFile | null {
  const direct = app.metadataCache.getFirstLinkpathDest(linkpath, sourcePath);
  if (direct instanceof TFile) return direct;

  const wanted = linkpath.split("/").pop()?.trim().toLowerCase() ?? "";
  if (!wanted) return null;
  const missKey = `${sourcePath}\n${linkpath}`;
  if (basenameMissCache.has(missKey)) return null;
  const lowered = linkpath.toLowerCase();
  const candidates = app.vault
    .getFiles()
    .filter((f) => f.name.toLowerCase() === wanted || f.path.toLowerCase() === lowered);
  if (!candidates.length) {
    basenameMissCache.add(missKey);
    return null;
  }
  const sourceDir = sourcePath.includes("/") ? sourcePath.slice(0, sourcePath.lastIndexOf("/")) : "";
  const dirOf = (p: string) => (p.includes("/") ? p.slice(0, p.lastIndexOf("/")) : "");
  const best = candidates.sort((a, b) => {
    const sameA = dirOf(a.path) === sourceDir ? 0 : 1;
    const sameB = dirOf(b.path) === sourceDir ? 0 : 1;
    return sameA - sameB || a.path.length - b.path.length;
  })[0];
  return best instanceof TFile ? best : null;
}

interface ElectronShellBridge {
  openPath(path: string): Promise<string> | string;
  showItemInFolder(path: string): void;
}

interface ElectronModule {
  shell?: ElectronShellBridge;
  remote?: { shell?: ElectronShellBridge };
}

export function getElectronShell(): ElectronShellBridge | null {
  if (Platform.isMobileApp || Platform.isMobile) return null;
  try {
    const req = (window as unknown as { require?: (module: string) => ElectronModule }).require;
    if (typeof req !== "function") return null;
    const electron = req("electron");
    if (!electron) return null;
    return electron.shell ?? electron.remote?.shell ?? null;
  } catch (err) {
    console.error("[Omni Office] failed to access electron shell", err);
    return null;
  }
}

export function vaultAbsolutePath(app: App, file: TFile): string {
  const adapter = app.vault.adapter as { getFullPath?: (p: string) => string };
  if (typeof adapter.getFullPath === "function") return adapter.getFullPath(file.path);
  return file.path;
}

/** Open a vault file with the operating system's default application. */
export function openFileExternally(app: App, file: TFile): void {
  const shell = getElectronShell();
  const fullPath = vaultAbsolutePath(app, file);
  if (shell && typeof shell.openPath === "function") {
    try {
      const res = shell.openPath(fullPath);
      if (typeof res === "string") {
        if (res) new Notice(t("noticeOpenFailed", res));
        return;
      }
      void res.then((errMsg: string) => {
        if (errMsg) new Notice(t("noticeOpenFailed", errMsg));
      });
      return;
    } catch (err) {
      console.error("[Omni Office] openPath failed", err);
    }
  }
  const withDefault = (app as unknown as { openWithDefaultApp?: (path: string) => void }).openWithDefaultApp;
  if (typeof withDefault === "function") {
    try {
      withDefault.call(app, file.path);
      return;
    } catch (err) {
      console.error("[Omni Office] openWithDefaultApp failed", err);
    }
  }
  new Notice(t("noticeOpenFailed", file.extension));
}

interface VaultWithAttachmentConfig {
  getConfig?(key: string): string;
}

/** Resolve Obsidian's attachment folder config relative to the source note. */
export function resolveAttachmentFolder(app: App, sourcePath: string, noteDir: string): string {
  const vault = app.vault as Vault & Partial<VaultWithAttachmentConfig>;
  const cfg = vault.getConfig?.("attachmentFolderPath") ?? "";
  if (cfg === "./") return noteDir;
  if (cfg.startsWith("./")) return cfg.slice(2) ? `${noteDir ? noteDir + "/" : ""}${cfg.slice(2)}` : noteDir;
  if (!cfg || cfg === "/") return "";
  return cfg;
}

export { normalizePath };
