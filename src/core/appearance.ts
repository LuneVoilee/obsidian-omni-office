import { Menu, Notice, setIcon } from "obsidian";
import { t } from "../i18n";
import type {
  CellOverrideMode,
  OmniOfficeSettings,
  PaperMode,
  SkinId,
  TableDensity,
  TableGridStyle,
  TableRadius,
  TableStripeMode,
  TableStyleSettings,
} from "../settings";

export interface AppearanceMenuHost {
  settings: OmniOfficeSettings;
  saveSettings(): Promise<void>;
  refreshAppearance(): void;
}

export interface ApplyAppearanceOptions {
  surface: "tab" | "embed";
  skin: SkinId;
  paper: PaperMode;
  table: TableStyleSettings;
}

/** Set the orthogonal `data-omni-*` state attributes consumed by the CSS token layer. */
export function applyAppearance(el: HTMLElement, opts: ApplyAppearanceOptions): void {
  el.setAttribute("data-omni-skin", opts.skin);
  el.setAttribute("data-omni-paper", opts.paper);
  el.setAttribute("data-omni-surface", opts.surface);
  el.setAttribute("data-omni-table-style", opts.table.style);
  el.setAttribute("data-omni-table-stripes", opts.table.stripes);
  el.setAttribute("data-omni-density", opts.table.density);
  el.setAttribute("data-omni-table-radius", opts.table.radius);
  el.setAttribute("data-omni-cell-override", opts.table.cellOverride);
}

export function applyTabAppearance(el: HTMLElement, settings: OmniOfficeSettings): void {
  applyAppearance(el, {
    surface: "tab",
    skin: settings.appearance.tabSkin,
    paper: settings.appearance.defaultPaper,
    table: settings.appearance.table,
  });
}

export function applyEmbedAppearance(el: HTMLElement, settings: OmniOfficeSettings): void {
  applyAppearance(el, {
    surface: "embed",
    skin: settings.appearance.embedSkin,
    paper: settings.appearance.defaultPaper,
    table: settings.appearance.table,
  });
  el.style.setProperty("--omni-embed-max-height", `${settings.embeds.embedMaxHeight}px`);
}

function addChoice<T extends string>(
  menu: Menu,
  current: T | undefined,
  value: T,
  label: string,
  onPick: (value: T) => void,
  icon?: string,
): void {
  menu.addItem((item) => {
    item.setTitle(`${current === value ? "✓ " : "  "}${label}`);
    if (icon) item.setIcon(icon);
    if (typeof item.setChecked === "function") item.setChecked(current === value);
    item.onClick(() => onPick(value));
  });
}

function sectionTitle(menu: Menu, title: string): void {
  menu.addSeparator();
  menu.addItem((item) => {
    item.setTitle(title).setIcon("chevron-down");
    item.setDisabled?.(true);
  });
}

/**
 * Build and show the shared appearance menu (skin / paper / table style) for
 * a toolbar button in either a tab editor or an embed header.
 */
export function showAppearanceMenu(opts: {
  event: MouseEvent | KeyboardEvent;
  host: AppearanceMenuHost;
  surface: "tab" | "embed";
  currentPaper?: PaperMode;
  sheet?: boolean;
}): void {
  const { host, surface } = opts;
  const appearance = host.settings.appearance;
  const currentSkin = surface === "tab" ? appearance.tabSkin : appearance.embedSkin;
  const currentPaper = opts.currentPaper ?? appearance.defaultPaper;
  const table = appearance.table;
  const menu = new Menu();

  const persist = (mutate: () => void): void => {
    mutate();
    host.refreshAppearance();
    void host.saveSettings();
  };

  sectionTitle(menu, t("appearanceSectionSkin"));
  const skins: Array<[SkinId, string]> = [
    ["office-native", t("skinOfficeNative")],
    ["obsidian-native", t("skinObsidianNative")],
    ["compact-flat", t("skinCompactFlat")],
  ];
  for (const [id, label] of skins) {
    addChoice(menu, currentSkin, id, label, (value) => {
      persist(() => {
        if (surface === "tab") host.settings.appearance.tabSkin = value;
        else host.settings.appearance.embedSkin = value;
      });
    });
  }

  sectionTitle(menu, t("appearanceSectionPaper"));
  const follow = opts.sheet && appearance.sheetFollowTheme;
  if (opts.sheet) {
    menu.addItem(item => item.setTitle(t("sheetFollow")).setChecked(!!follow).onClick(() => {
      persist(() => { appearance.sheetFollowTheme = true; });
    }));
  }
  const papers: Array<[PaperMode, string]> = [
    ["light", t("paperLight")],
    ["dark", t("paperDark")],
    ["sepia", t("paperSepia")],
  ];
  for (const [id, label] of papers) {
    addChoice(menu, follow ? undefined : currentPaper, id, label, (value) => {
      persist(() => {
        if (opts.sheet) appearance.sheetFollowTheme = false;
        host.settings.appearance.defaultPaper = value;
      });
    });
  }

  sectionTitle(menu, t("appearanceSectionTable"));
  const styles: Array<[TableGridStyle, string]> = [
    ["spreadsheet", t("tableStyleSpreadsheet")],
    ["horizontal", t("tableStyleHorizontal")],
    ["minimal", t("tableStyleMinimal")],
  ];
  for (const [id, label] of styles) {
    addChoice(menu, table.style, id, label, (value) => {
      persist(() => {
        table.style = value;
      });
    });
  }

  sectionTitle(menu, t("appearanceSectionStripes"));
  const stripes: Array<[TableStripeMode, string]> = [
    ["on", t("stripesOn")],
    ["off", t("stripesOff")],
  ];
  for (const [id, label] of stripes) {
    addChoice(menu, table.stripes, id, label, (value) => {
      persist(() => {
        table.stripes = value;
      });
    });
  }

  sectionTitle(menu, t("appearanceSectionDensity"));
  const densities: Array<[TableDensity, string]> = [
    ["comfortable", t("densityComfortable")],
    ["compact", t("densityCompact")],
  ];
  for (const [id, label] of densities) {
    addChoice(menu, table.density, id, label, (value) => {
      persist(() => {
        table.density = value;
      });
    });
  }

  sectionTitle(menu, t("appearanceSectionRadius"));
  const radii: Array<[TableRadius, string]> = [
    ["default", t("radiusDefault")],
    ["rounded", t("radiusRounded")],
    ["flat", t("radiusFlat")],
    ["square", t("radiusSquare")],
  ];
  for (const [id, label] of radii) {
    addChoice(menu, table.radius, id, label, (value) => {
      persist(() => {
        table.radius = value;
      });
    });
  }

  sectionTitle(menu, t("appearanceSectionOverride"));
  const overrides: Array<[CellOverrideMode, string]> = [
    ["preserve", t("overridePreserve")],
    ["theme", t("overrideTheme")],
  ];
  for (const [id, label] of overrides) {
    addChoice(menu, table.cellOverride, id, label, (value) => {
      persist(() => {
        table.cellOverride = value;
      });
      if (value === "theme" && surface === "tab") {
        new Notice(t("cellOverrideThemeNotice"));
      }
    });
  }

  const event = opts.event;
  if (typeof (menu as { showAtMouseEvent?: unknown }).showAtMouseEvent === "function") {
    (menu as unknown as { showAtMouseEvent: (e: MouseEvent | KeyboardEvent) => void }).showAtMouseEvent(event);
  } else if (typeof (menu as { showAtPosition?: unknown }).showAtPosition === "function") {
    const rect = (event.target as HTMLElement | null)?.getBoundingClientRect?.();
    (menu as unknown as { showAtPosition: (p: { x: number; y: number }) => void }).showAtPosition({
      x: rect?.left ?? 0,
      y: rect?.bottom ?? 0,
    });
  }
}

/** Create the toolbar button that opens the appearance menu. */
export function createAppearanceButton(
  host: AppearanceMenuHost,
  surface: "tab" | "embed",
  container: HTMLElement,
): HTMLButtonElement {
  const btn = container.createEl("button", {
    cls: "omni-appearance-btn",
    attr: {
      type: "button",
      "aria-label": t("appearanceMenuButton"),
      title: t("appearanceMenuButton"),
    },
  });
  const icon = document.createElement("span");
  icon.className = "omni-appearance-btn-icon";
  setIcon(icon, "palette");
  btn.appendChild(icon);
  btn.addEventListener("click", (ev) => {
    ev.preventDefault();
    ev.stopPropagation();
    showAppearanceMenu({ event: ev, host, surface });
  });
  return btn;
}
