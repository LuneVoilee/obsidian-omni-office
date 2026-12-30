import { Notice, type App, type TFile, type WorkspaceLeaf } from "obsidian";
import type { ViewFragment } from "../../vendor/office-suite/src/presentation/view-fragment";
import type { ParsedFragment } from "../embed/fragment";
import type { OmniOfficeSettings } from "../settings";
import { t } from "../i18n";
import { NATIVE_PDF_VIEW_TYPE, OFFICE_EXTENSION_VIEW } from "./views";

export interface OpenHost {
  app: App;
  settings: OmniOfficeSettings;
  ownsPdf?(): boolean;
}

/** Identical open requests (double-click fires click+click+dblclick) collapse. */
const OPEN_DEDUP_WINDOW_MS = 600;
let lastOpenRequest: { key: string; at: number } | null = null;

interface FragmentTargetView {
  file?: TFile | null;
  applyFragment?: (fragment: ViewFragment) => void;
  setEphemeralState?: (state: { subpath?: string } | null) => void;
}

export function toViewFragment(fragment: ParsedFragment): ViewFragment {
  switch (fragment.type) {
    case "pages":
      return { type: "pages", start: fragment.start, end: fragment.end };
    case "heading":
      return { type: "heading", text: fragment.text };
    case "sheet":
      return { type: "sheet", name: fragment.name };
    case "sheetRange":
      return {
        type: "sheetRange",
        sheet: fragment.sheet,
        range: fragment.range,
        isRowForm: fragment.isRowForm,
      };
  }
}

/** Subpath string handed to a view's persisted state / ephemeral state. */
export function toSubpath(fragment: ParsedFragment): string {
  switch (fragment.type) {
    case "pages":
      return `page=${fragment.start}`;
    case "heading":
      return fragment.text;
    case "sheet":
      return fragment.name;
    case "sheetRange": {
      const range = fragment.range;
      if (fragment.isRowForm) {
        return fragment.sheet
          ? `${fragment.sheet}!${range.sr}:${range.er}`
          : `${range.sr}:${range.er}`;
      }
      const start = `${columnLetter(range.sc)}${range.sr}`;
      const end = `${columnLetter(range.ec)}${range.er}`;
      return fragment.sheet
        ? `${fragment.sheet}!${start}:${end}`
        : `${start}:${end}`;
    }
  }
}

/** Find an already-open leaf showing exactly this file. */
function findOpenLeaf(app: App, viewType: string, file: TFile): WorkspaceLeaf | null {
  const leaves = app.workspace.getLeavesOfType?.(viewType) ?? [];
  for (const leaf of leaves) {
    const view = leaf.view as unknown as FragmentTargetView | null | undefined;
    if (view?.file?.path === file.path) return leaf;
  }
  return null;
}

async function revealLeaf(app: App, leaf: WorkspaceLeaf): Promise<void> {
  const ws = app.workspace as typeof app.workspace & {
    revealLeaf?: (leaf: WorkspaceLeaf) => Promise<void> | void;
    setActiveLeaf?: (leaf: WorkspaceLeaf, params?: { focus?: boolean }) => void;
  };
  try {
    if (typeof ws.revealLeaf === "function") {
      await ws.revealLeaf(leaf);
    } else if (typeof ws.setActiveLeaf === "function") {
      ws.setActiveLeaf(leaf, { focus: true });
    }
  } catch {
    /* focusing an existing leaf is best-effort */
  }
}

/**
 * Open an Office file in a tab. An existing tab for the same file is reused
 * (and focused) instead of spawning duplicates; the parsed fragment is handed
 * to the view through its persisted state and/or `applyFragment`.
 */
export async function openOfficeFile(
  host: OpenHost,
  file: TFile,
  fragment?: ParsedFragment | null,
): Promise<void> {
  const ext = (file.extension ?? "").toLowerCase();
  const viewType = OFFICE_EXTENSION_VIEW[ext];
  if (!viewType) {
    new Notice(t("noticeOpenFailed", ext));
    return;
  }

  const key = `${file.path}\n${fragment?.raw ?? ""}`;
  const now = Date.now();
  if (lastOpenRequest && lastOpenRequest.key === key && now - lastOpenRequest.at < OPEN_DEDUP_WINDOW_MS) {
    return;
  }
  lastOpenRequest = { key, at: now };

  // Handed-back PDFs live in Obsidian's native `pdf` view, not in our editor
  // view, so an existing tab must be looked up under the native view type.
  const nativePdf = ext === "pdf" && !(host.ownsPdf?.() ?? host.settings.pdfOwned);
  const existing = findOpenLeaf(
    host.app,
    nativePdf ? NATIVE_PDF_VIEW_TYPE : viewType,
    file,
  );
  const leaf = existing ?? host.app.workspace.getLeaf("tab");

  // PDF handed back to Obsidian: let the native reader open it, but still
  // carry a `#page=N` fragment.
  if (nativePdf) {
    const subpath = fragment && fragment.type === "pages" ? `#page=${fragment.start}` : undefined;
    if (existing) {
      await revealLeaf(host.app, leaf);
      if (subpath) {
        const view = leaf.view as unknown as FragmentTargetView;
        if (typeof view.setEphemeralState === "function") {
          view.setEphemeralState({ subpath });
        } else {
          await leaf.openFile(file, { active: true, eState: { subpath } });
        }
      }
      return;
    }
    await leaf.openFile(file, subpath ? { active: true, eState: { subpath } } : { active: true });
    return;
  }

  if (existing) {
    await revealLeaf(host.app, leaf);
    if (!fragment) return;
    const view = leaf.view as unknown as FragmentTargetView;
    if (typeof view.applyFragment === "function") {
      view.applyFragment(toViewFragment(fragment));
    } else if (typeof view.setEphemeralState === "function") {
      view.setEphemeralState({ subpath: toSubpath(fragment) });
    }
    return;
  }

  // FileView.setState only consumes `file` and Obsidian rebuilds view state
  // from getViewState() (which does not persist subpath), so the fragment is
  // handed to the view explicitly after the leaf has been created.
  await leaf.setViewState({
    type: viewType,
    active: true,
    state: { file: file.path },
  });

  if (!fragment) return;
  const view = leaf.view as unknown as FragmentTargetView | undefined;
  if (!view) return;
  if (typeof view.applyFragment === "function") {
    view.applyFragment(toViewFragment(fragment));
  } else if (typeof view.setEphemeralState === "function") {
    view.setEphemeralState({ subpath: toSubpath(fragment) });
  }
}

function columnLetter(index: number): string {
  let n = index;
  let out = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}
