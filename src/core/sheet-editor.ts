import type { DataTools } from "./sheet-data-ui";
import { BeautyPanel, type BeautyAction } from "./sheet-beauty";
import { colorButton } from "./sheet-colors";
import { borderChoices, type BorderChoice } from "./sheet-borders";
import type { SheetZoom } from "./sheet-zoom";
import { contextMenu } from "./sheet-context-menu";
import { Modal, type App } from "obsidian";
import { SpreadsheetToolbar, type SpreadsheetToolbarDelegate } from "../../vendor/office-suite/src/presentation/spreadsheet/spreadsheet-toolbar";
import { SpreadsheetTabs, type SpreadsheetTabsDelegate } from "../../vendor/office-suite/src/presentation/spreadsheet/spreadsheet-tabs";
import { FONT_FAMILIES, FONT_SIZES, ToolbarBuilder } from "../../vendor/office-suite/src/presentation/common/toolbar-builder";
import type { WorkbookData } from "../../vendor/office-suite/src/domain/spreadsheet";
import { showFunctionPicker } from "../formula/picker";
import { t } from "../i18n";
import { showAppearanceMenu, type AppearanceMenuHost } from "./appearance";
import { sheetButton, sheetMenu } from "./sheet-ui";

/** Move complete groups, keeping the native font and color controls alive. */
function fitGroups(bar: HTMLElement, groups: HTMLElement[], status: HTMLElement, actions?: HTMLElement | null) {
  const panel = bar.createDiv({ cls: "omni-sheet-overflow" });
  panel.popover = "auto";
  const more = sheetButton(bar, "more-horizontal", t("sheetMore"), () => {
    if (panel.matches(":popover-open")) { panel.hidePopover(); return; }
    const rect = more.getBoundingClientRect();
    panel.setCssProps({ "--omni-panel-top": `${rect.bottom + 3}px`, "--omni-panel-right": `${Math.max(4, bar.ownerDocument.documentElement.clientWidth - rect.right)}px` });
    panel.showPopover();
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

export class SheetToolbar extends SpreadsheetToolbar {
  private observer?: ResizeObserver;
  private status?: HTMLElement;
  private beauty?: BeautyPanel;
  updateFormat?: (format?: string) => void;
  constructor(private readonly root: HTMLElement, private readonly host: AppearanceMenuHost & { app: App },
    private readonly applyBorder: (choice: BorderChoice) => void, private readonly data: DataTools) { super(); }

  dispose() {
    this.observer?.disconnect();
    this.updateFormat = undefined;
    this.beauty?.dispose();
    this.status?.remove();
    this.data.dispose();
  }

  override updateSaveStatus(dirty: boolean) {
    super.updateSaveStatus(dirty);
    this.status?.classList.toggle("is-pending", dirty);
  }

  override build(bar: HTMLElement, d: SpreadsheetToolbarDelegate & { onBeautify(action: BeautyAction): void; isCsv?: boolean; saveAsXlsx?(): Promise<void> }) {
    this.dispose();
    const actions = this.root.parentElement?.querySelector<HTMLElement>(":scope > .view-header .view-actions");
    const status = this.status = (actions ?? bar).createDiv({ cls: "omni-sheet-status" });
    if (actions) actions.prepend(status);
    this.saveIndicatorEl = status.createSpan({ cls: "docx-save-indicator", attr: { "aria-live": "polite" } });
    this.updateSaveStatus(false);
    sheetButton(status, "more-vertical", t("appearanceMenuButton"), event => {
      showAppearanceMenu({ event, surface: "tab", host: this.host, sheet: true });
    });
    const groups: HTMLElement[] = [];
    const group = () => {
      const node = bar.createDiv({ cls: "omni-sheet-group" });
      groups.push(node);
      return node;
    };
    const shortcutButton = (parent: HTMLElement, icon: string, name: string, chord: string, run: () => void) => {
      const button = sheetButton(parent, icon, name, run);
      const refresh = () => {
        const key = this.host.settings.sheetKeys?.[chord] ?? chord;
        button.title = key ? `${name} (${key})` : name;
        button.setAttribute("aria-label", button.title);
      };
      button.onmouseenter = button.onfocus = refresh;
      refresh();
    };
    const history = group();
    shortcutButton(history, "undo-2", t("sheetUndo"), "Ctrl+Z", () => d.onUndo());
    shortcutButton(history, "redo-2", t("sheetRedo"), "Ctrl+Y", () => d.onRedo());
    if (d.isCsv && d.saveAsXlsx) {
      sheetButton(history, "file-spreadsheet", t("csvExcel"), () => { void d.saveAsXlsx?.(); });
    }
    const fonts = group();
    const family = ToolbarBuilder.createSelect(fonts, {
      title: t("sheetFont"), options: FONT_FAMILIES.map(value => ({ label: value, value })),
      onChange: fontFamily => d.onApplyStyle({ fontFamily }),
    });
    const size = ToolbarBuilder.createSelect(fonts, {
      title: t("sheetSize"), options: FONT_SIZES.map(n => ({ label: String(n), value: String(n), selected: n === 10 })),
      onChange: value => d.onApplyStyle({ fontSize: Number(value) }),
    });
    for (const control of [family, size]) control.setAttribute("aria-label", control.title);
    const styles = group();
    for (const [prop, icon, key, shortcut] of [
      ["bold", "bold", "sheetBold", "B"], ["italic", "italic", "sheetItalic", "I"],
      ["underline", "underline", "sheetUnderline", "U"], ["strike", "strikethrough", "sheetStrike", ""],
    ] as const) {
      shortcutButton(styles, icon, t(key), shortcut ? `Ctrl+${shortcut}` : "", () => d.onToggleStyle(prop));
    }
    for (const fill of [false, true]) {
      colorButton(styles, this.host.app, fill, color => d.onApplyStyle(fill ? { background: color } : { color }));
    }
    const layout = group();
    const borders = sheetButton(layout, "", t("sheetBorder"), event => sheetMenu(event, menu => {
      for (const [choice, key, icon] of borderChoices) {
        menu.addItem(item => item.setTitle(t(key)).setIcon(icon).onClick(() => this.applyBorder(choice)));
      }
    }));
    borders.setAttribute("aria-haspopup", "menu");
    const svg = borders.createSvg("svg", { attr: { viewBox: "0 0 20 20", "aria-hidden": "true" } });
    svg.createSvg("path", { attr: {
      d: "M1 3H14V17H1Z M7.5 3V17 M1 10H14 M15.5 9L17.5 11L19.5 9",
      fill: "none", stroke: "currentColor", "stroke-width": "1.5",
    } });
    const alignment = sheetButton(layout, "align-left", t("sheetAlign"), e => sheetMenu(e, menu => {
      for (const [align, key] of [["left", "sheetLeft"], ["center", "sheetCenter"], ["right", "sheetRight"]] as const) {
        menu.addItem(i => i.setIcon(`align-${align}`).setTitle(t(key)).onClick(() => d.onApplyStyle({ align })));
      }
    }));
    alignment.classList.add("omni-alignment");
    alignment.setAttribute("aria-haspopup", "menu");
    const numbers = group();
    const presets = [
      ["", "sheetGeneral", "1234.5"], ["0", "sheetInteger", "1235"], ["0.00", "sheetNumber", "1234.50"],
      ["currency", "sheetCurrency", "$1,234.50"], ["percent", "sheetPercent", "12.50%"], ["@", "sheetPlainText", "00123"],
    ] as const;
    let active = "";
    const picker = sheetButton(numbers, "", t("sheetFormat"), event => sheetMenu(event, menu => {
      for (const [code, key, example] of presets) {
        menu.addItem(item => item.setTitle(`${t(key)}    ${example}`).setChecked(code === active).onClick(() => {
          numbers.closest<HTMLElement>(":popover-open")?.hidePopover();
          d.onApplyStyle({ numberFormat: code || undefined });
        }));
      }
    }));
    picker.classList.add("omni-number-format");
    picker.setAttribute("aria-haspopup", "menu");
    const label = picker.createSpan();
    const currency = sheetButton(numbers, "dollar-sign", t("sheetCurrency"), () => d.onApplyFormat("currency"));
    const percent = sheetButton(numbers, "percent", t("sheetPercent"), () => d.onApplyFormat("percent"));
    const decimals = [1, -1].map(step => {
      const button = sheetButton(numbers, step > 0 ? "arrow-right" : "arrow-left",
        t(step > 0 ? "sheetPlus" : "sheetLess"), () => d.onAdjustDecimals(step));
      button.classList.add("omni-decimals");
      button.createSpan({ text: step > 0 ? ".00" : ".0" });
      return button;
    });
    let previous: string | undefined;
    this.updateFormat = (format = "") => {
      if (format === previous) return;
      previous = format;
      active = format === "text" ? "@" : format === "number" ? "0.00" : format;
      const money = active === "currency" || active.startsWith("$");
      const ratio = active === "percent" || active.endsWith("%");
      const key = money ? "sheetCurrency" : ratio ? "sheetPercent" : active === "date" ? "sheetDate"
        : presets.find(([code]) => code === active)?.[1] ?? "sheetNumber";
      label.setText(t(key));
      picker.setAttribute("aria-label", `${t("sheetFormat")} · ${t(key)}`);
      currency.setAttribute("aria-pressed", String(money));
      percent.setAttribute("aria-pressed", String(ratio));
      for (const button of decimals) button.disabled = active === "@" || active === "date";
    };
    this.updateFormat();
    const tools = group();
    const fx = sheetButton(tools, "", t("sheetFunctions"), () => {
      if (tools.parentElement?.matches(":popover-open")) tools.parentElement.hidePopover();
      showFunctionPicker(this.host.app, name => { if (fx.isConnected) d.onInsertFunction(name); });
    });
    fx.classList.add("omni-quick-functions");
    fx.setAttribute("aria-haspopup", "dialog");
    this.data.build(group());
    this.beauty = new BeautyPanel(this.root, this.host.app, action => d.onBeautify(action));
    this.beauty.build(group(), !!d.isCsv);
    this.observer = fitGroups(bar, groups, status, actions);
  }
}

export class SheetTabs extends SpreadsheetTabs {
  private observer?: ResizeObserver;
  constructor(private readonly app: App, private readonly zoom: SheetZoom) { super(); }
  dispose() { this.observer?.disconnect(); }

  override render(bar: HTMLElement, book: WorkbookData, d: SpreadsheetTabsDelegate & { onDeleteSheet?(index: number): void }, options?: { allowAddSheet?: boolean }) {
    this.dispose();
    bar.empty();
    const multi = options?.allowAddSheet !== false && book.csvSource === undefined;
    sheetButton(bar, "menu", t("sheetDirectory"), () => {
      const modal = new Modal(this.app);
      modal.titleEl.setText(t("sheetDirectory"));
      const input = modal.contentEl.createEl("input", { type: "search", placeholder: t("sheetDirectory") });
      const list = modal.contentEl.createDiv({ cls: "omni-sheet-results" });
      const filter = () => {
        list.empty();
        book.sheets.forEach((sheet, index) => {
          if (!sheet.name.toLowerCase().includes(input.value.toLowerCase())) return;
          const button = list.createEl("button", { text: sheet.name });
          button.classList.toggle("is-active", index === book.activeSheetIndex);
          button.onclick = () => { modal.close(); if (bar.isConnected) d.onSelectSheet(index); };
        });
      };
      input.oninput = filter;
      input.onkeydown = e => { if (e.key === "Enter" && !e.isComposing) list.querySelector("button")?.click(); };
      filter();
      modal.open();
      input.focus();
    });
    const prev = sheetButton(bar, "chevron-left", t("sheetPrev"), () => scroll(-1));
    const list = bar.createDiv({ cls: "sheet-tabs-list" });
    book.sheets.forEach((sheet, index) => {
      const tab = list.createDiv({ cls: "sheet-tab", text: sheet.name });
      tab.classList.toggle("is-active", index === book.activeSheetIndex);
      tab.onclick = () => d.onSelectSheet(index);
      tab.ondblclick = event => { event.stopPropagation(); d.onRenameSheet(index, sheet.name); };
      if (multi) tab.oncontextmenu = event => {
        contextMenu(event, () => tab.isConnected && book.sheets[index] === sheet, add => {
          add(t("sheetAdd"), "plus", () => d.onAddSheet());
          if (d.onDeleteSheet) add(`${t("sheetDelete")} · ${sheet.name}`, "trash-2", () => d.onDeleteSheet?.(index));
        });
      };
    });
    const scroll = (dir: number) => list.scrollBy({ left: dir * Math.max(80, list.clientWidth * .8), behavior: "smooth" });
    const next = sheetButton(bar, "chevron-right", t("sheetNext"), () => scroll(1));
    if (multi) sheetButton(bar, "plus", t("sheetAdd"), () => d.onAddSheet()).classList.add("sheet-add-tab-btn");
    this.zoom.controls(bar);
    const fit = () => {
      prev.hidden = next.hidden = true;
      const overflow = list.scrollWidth > list.clientWidth;
      prev.hidden = next.hidden = !overflow;
      if (overflow) list.querySelector(".is-active")?.scrollIntoView({ block: "nearest", inline: "nearest" });
    };
    this.observer = new ResizeObserver(fit);
    this.observer.observe(bar);
    fit();
  }
}
