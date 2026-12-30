import { setIcon, type TFile } from "obsidian";
import type OmniOfficePlugin from "../../main";
import type { ParsedFragment } from "../fragment";
import { t } from "../../i18n";
import { openOfficeFile } from "../../core/open";
import { formatSize, iconNameForExt, openFileExternally } from "../../core/util";

export interface OfficeCardOptions {
  plugin: OmniOfficePlugin;
  file: TFile;
  fragment?: ParsedFragment;
  /** Explanation shown under the filename (preview off / too large / parse error). */
  message?: string;
}

/**
 * Compact Office file info card used when inline preview is disabled, the file
 * is oversized or parsing failed. Always offers open-in-tab and open-with-OS.
 */
export function buildOfficeCard(opts: OfficeCardOptions): HTMLElement {
  const { plugin, file, fragment, message } = opts;
  const ext = (file.extension ?? "").toLowerCase();
  const card = document.createElement("div");
  card.className = "omni-embed-card";

  const iconWrap = document.createElement("span");
  iconWrap.className = "omni-embed-card-icon";
  setIcon(iconWrap, iconNameForExt(ext));
  card.appendChild(iconWrap);

  const body = document.createElement("div");
  body.className = "omni-embed-card-body";
  card.appendChild(body);

  const title = document.createElement("div");
  title.className = "omni-embed-card-title";
  title.textContent = file.name || t("embedFileCardTitle");
  body.appendChild(title);

  const meta = document.createElement("div");
  meta.className = "omni-embed-card-meta";
  const parts = [`.${ext}`];
  const size = formatSize(file.stat?.size ?? 0);
  if (size) parts.push(size);
  meta.textContent = parts.filter(Boolean).join(" · ");
  body.appendChild(meta);

  if (message) {
    const msg = document.createElement("div");
    msg.className = "omni-embed-card-message";
    msg.textContent = message;
    body.appendChild(msg);
  }

  const actions = document.createElement("div");
  actions.className = "omni-embed-card-actions";
  card.appendChild(actions);

  const openTab = document.createElement("button");
  openTab.type = "button";
  openTab.className = "omni-embed-action-btn mod-cta";
  const tabIcon = document.createElement("span");
  tabIcon.className = "omni-embed-action-icon";
  setIcon(tabIcon, "file-output");
  openTab.appendChild(tabIcon);
  openTab.appendChild(document.createTextNode(t("embedFileCardOpenTab")));
  openTab.addEventListener("click", (ev) => {
    ev.preventDefault();
    ev.stopPropagation();
    void openOfficeFile(plugin, file, fragment);
  });
  actions.appendChild(openTab);

  const openExternal = document.createElement("button");
  openExternal.type = "button";
  openExternal.className = "omni-embed-action-btn";
  const extIcon = document.createElement("span");
  extIcon.className = "omni-embed-action-icon";
  setIcon(extIcon, "external-link");
  openExternal.appendChild(extIcon);
  openExternal.appendChild(document.createTextNode(t("embedFileCardOpenExternal")));
  openExternal.addEventListener("click", (ev) => {
    ev.preventDefault();
    ev.stopPropagation();
    openFileExternally(plugin.app, file);
  });
  actions.appendChild(openExternal);

  return card;
}
