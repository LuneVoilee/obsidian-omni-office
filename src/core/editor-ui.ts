import { getCurrentLanguage, t } from "../i18n";
import { showAppearanceMenu, type AppearanceMenuHost } from "./appearance";
import { sheetButton } from "./sheet-ui";

export function editorStatus(root: HTMLElement, bar: HTMLElement, host: AppearanceMenuHost, sheet = false) {
  const actions = root.parentElement?.querySelector<HTMLElement>(":scope > .view-header .view-actions");
  const status = (actions ?? bar).createDiv({ cls: "omni-sheet-status" });
  actions?.prepend(status);
  const indicator = status.createSpan({ cls: "docx-save-indicator", attr: { "aria-live": "polite" } });
  sheetButton(status, "ellipsis-vertical", t("appearanceMenuButton"), event => {
    showAppearanceMenu({ event, surface: "tab", host, sheet });
  });
  return { actions, status, indicator };
}

export function zoomControls(bar: HTMLElement, step: (delta: number) => void, select?: HTMLSelectElement) {
  const zh = getCurrentLanguage() === "zh";
  const group = bar.createDiv({ cls: "omni-sheet-zoom" });
  const less = sheetButton(group, "minus", zh ? "缩小" : "Zoom out", () => step(-1));
  const reset = select ?? sheetButton(group, "", zh ? "恢复到 100%" : "Reset to 100%", () => step(0));
  if (select) group.append(select);
  const more = sheetButton(group, "plus", zh ? "放大" : "Zoom in", () => step(1));
  return { less, reset, more };
}

/** Move complete groups, keeping the native font and color controls alive. */
export function fitGroups(bar: HTMLElement, groups: HTMLElement[], status: HTMLElement, actions?: HTMLElement | null) {
  const panel = bar.createDiv({ cls: "omni-sheet-overflow" });
  panel.popover = "auto";
  const more = sheetButton(bar, "ellipsis", t("sheetMore"), () => {
    if (panel.matches(":popover-open")) { panel.hidePopover(); return; }
    const rect = more.getBoundingClientRect();
    panel.setCssProps({ "--omni-panel-top": `${rect.bottom + 3}px`, "--omni-panel-right": `${Math.max(4, bar.ownerDocument.documentElement.clientWidth - rect.right)}px` });
    panel.showPopover();
    if (panel.getBoundingClientRect().left < 4) {
      panel.setCssProps({ "--omni-panel-right": `${Math.max(4, bar.ownerDocument.documentElement.clientWidth - panel.offsetWidth - 4)}px` });
    }
  });
  more.classList.add("omni-sheet-more");
  const fit = () => {
    if (!bar.clientWidth) return;
    // Obsidian can hide pane headers. Keep retry and appearance accessible.
    const target = actions?.getClientRects().length ? actions : bar;
    if (status.parentElement !== target) target.appendChild(status);
    if (panel.matches(":popover-open")) panel.hidePopover();
    for (const group of groups) bar.insertBefore(group, panel);
    const widths = groups.map(g => g.getBoundingClientRect().width);
    let width = widths.reduce((n, w) => n + w, 0);
    let count = groups.length;
    const available = bar.clientWidth - 12 - (target === bar ? status.offsetWidth : 0);
    if (width > available) {
      while (count && width + 28 > available) width -= widths[--count];
    }
    for (const group of groups.slice(count)) panel.appendChild(group);
    more.hidden = count === groups.length;
  };
  const observer = new ResizeObserver(fit);
  observer.observe(bar);
  observer.observe(status);
  if (actions?.parentElement) observer.observe(actions.parentElement);
  fit();
  return observer;
}
