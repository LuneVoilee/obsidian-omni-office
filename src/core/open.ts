import { Notice, type App, type TFile } from "obsidian";
import type { ViewFragment } from "../../vendor/office-suite/src/presentation/view-fragment";
import type { ParsedFragment } from "../embed/fragment";
import type { OmniOfficeSettings } from "../settings";
import { t } from "../i18n";
import { OFFICE_EXTENSION_VIEW } from "./views";

export interface OpenHost {
  app: App;
  settings: OmniOfficeSettings;
}

/** Identical open requests (double-click fires click+click+dblclick) collapse. */
const OPEN_DEDUP_WINDOW_MS = 600;
let lastOpenRequest: { key: string; at: number } | null = null;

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

/**
 * Open an Office file in a fresh tab, optionally handing the parsed fragment
 * to the view so it scrolls/selects the matching page, heading, sheet or range.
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

  const leaf = host.app.workspace.getLeaf("tab");
  // PDF handed back to Obsidian: let the native reader open it.
  if (ext === "pdf" && !host.settings.pdfOwned) {
    await leaf.openFile(file);
    return;
  }

  await leaf.setViewState({
    type: viewType,
    active: true,
    state: { file: file.path },
  });

  const view = leaf.view as { applyFragment?: (f: ViewFragment) => void } | null | undefined;
  if (fragment && view && typeof view.applyFragment === "function") {
    view.applyFragment(toViewFragment(fragment));
  }
}
