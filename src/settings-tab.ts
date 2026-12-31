import { bindings, chordOf, lookup } from "./core/sheet-keys";
import {
  App,
  Notice,
  PluginSettingTab,
  type SettingDefinition,
  type SettingDefinitionPage,
  type SettingDefinitionItem,
} from "obsidian";
import type OmniOfficePlugin from "./main";
import { DEFAULT_SETTINGS } from "./settings";
import { configureI18n, getCurrentLanguage, t } from "./i18n";

function clamp(value: unknown, min: number, max: number, fallback: number): number {
  const n = typeof value === "number" ? value : Number(value);
  if (!Number.isFinite(n)) return fallback;
  return Math.max(min, Math.min(max, Math.round(n)));
}

/** Native subpages keep all controls in one tab and in Obsidian's search index. */
export class OmniOfficeSettingTab extends PluginSettingTab {
  private readonly host: OmniOfficePlugin;

  constructor(app: App, host: OmniOfficePlugin) {
    super(app, host);
    this.host = host;
  }

  override getSettingDefinitions(): SettingDefinitionItem[] {
    return [{
      type: "group",
      items: [
        this.generalPage(),
        this.appearancePage(),
        this.embedsPage(),
        this.formatsPage(),
        this.pptxPage(),
        this.shortcutPage(),
      ],
    }];
  }

  private shortcutPage(): SettingDefinitionPage {
    const localized = (en: string, zh: string) => getCurrentLanguage() === "zh" ? zh : en;
    return {
      type: "page",
      name: localized("Spreadsheet shortcuts", "表格快捷键"),
      items: bindings.map(({ chord, en, zh }) => ({
        name: localized(en, zh),
        desc: localized(`Default ${chord}`, `默认 ${chord}`),
        render: setting => {
          const keys = this.host.settings.sheetKeys;
          const button = setting.controlEl.createEl("button", { type: "button" });
          const refresh = () => { button.textContent = (keys[chord] ?? chord) || localized("Disabled", "已停用"); };
          const save = (value: string) => {
            const conflict = value && lookup(keys, value);
            if (conflict && conflict.chord !== chord) {
              new Notice(localized(`Already assigned to ${conflict.en}`, `该按键已分配给“${conflict.zh}”`));
            } else {
              if (value === chord) delete keys[chord];
              else keys[chord] = value;
              void this.host.saveSettings();
            }
            button.blur();
            refresh();
          };
          refresh();
          button.onclick = () => {
            button.textContent = localized("Press keys…", "请按下快捷键…");
            button.onkeydown = e => {
              e.preventDefault();
              e.stopPropagation();
              const key = chordOf(e);
              if (key) save(key);
            };
          };
          button.onblur = () => { button.onkeydown = null; refresh(); };
          setting.addExtraButton(b => b.setIcon("x").setTooltip(localized("Disable", "停用")).onClick(() => save("")));
          setting.addExtraButton(b => b.setIcon("rotate-ccw").setTooltip(localized("Restore default", "恢复默认")).onClick(() => save(chord)));
        },
      })),
    };
  }

  private generalPage(): SettingDefinitionPage {
    return {
      type: "page",
      name: t("groupGeneral"),
      items: [
        this.dropdown("language", t("langName"), t("langDesc"), {
          auto: t("langAuto"),
          zh: t("langZh"),
          en: t("langEn"),
        }),
      ],
    };
  }

  private appearancePage(): SettingDefinitionPage {
    return {
      type: "page",
      name: t("groupAppearance"),
      items: [
        this.dropdown("appearance.tabSkin", t("tabSkinName"), t("tabSkinDesc"), {
          "office-native": t("skinOfficeNative"),
          "obsidian-native": t("skinObsidianNative"),
          "compact-flat": t("skinCompactFlat"),
        }),
        this.dropdown("appearance.embedSkin", t("embedSkinName"), t("embedSkinDesc"), {
          "office-native": t("skinOfficeNative"),
          "obsidian-native": t("skinObsidianNative"),
          "compact-flat": t("skinCompactFlat"),
        }),
        this.dropdown("appearance.defaultPaper", t("defaultPaperName"), t("defaultPaperDesc"), {
          light: t("paperLight"),
          dark: t("paperDark"),
          sepia: t("paperSepia"),
        }),
        { name: t("sheetHeaders"), desc: "", render: setting => { setting.setHeading(); } },
        this.number("appearance.rowHeaderWidth", t("rowHeaderWidth"), t("rowHeaderWidthDesc"), 24, 96, 1),
        this.number("appearance.columnHeaderHeight", t("columnHeaderHeight"), t("columnHeaderHeightDesc"), 18, 60, 1),
        { name: t("groupTable"), desc: "", render: (setting) => { setting.setHeading(); } },
        this.dropdown("appearance.table.style", t("tableStyleName"), t("tableStyleDesc"), {
          spreadsheet: t("tableStyleSpreadsheet"),
          horizontal: t("tableStyleHorizontal"),
          minimal: t("tableStyleMinimal"),
        }),
        this.dropdown("appearance.table.stripes", t("tableStripesName"), t("tableStripesDesc"), {
          on: t("stripesOn"),
          off: t("stripesOff"),
        }),
        this.dropdown("appearance.table.density", t("densityName"), t("densityDesc"), {
          comfortable: t("densityComfortable"),
          compact: t("densityCompact"),
        }),
        this.dropdown("appearance.table.radius", t("radiusName"), t("radiusDesc"), {
          default: t("radiusDefault"),
          rounded: t("radiusRounded"),
          flat: t("radiusFlat"),
          square: t("radiusSquare"),
        }),
        this.dropdown("appearance.table.cellOverride", t("cellOverrideName"), t("cellOverrideDesc"), {
          preserve: t("overridePreserve"),
          theme: t("overrideTheme"),
        }),
      ],
    };
  }

  private embedsPage(): SettingDefinitionPage {
    return {
      type: "page",
      name: t("groupEmbeds"),
      items: [
        this.toggle("embeds.enableDocx", t("embedDocxName"), t("embedFormatDesc")),
        this.toggle("embeds.enableSheet", t("embedSheetName"), t("embedFormatDesc")),
        this.toggle("embeds.enablePptx", t("embedPptxName"), t("embedFormatDesc")),
        this.toggle("embeds.enablePdf", t("embedPdfName"), t("embedFormatDesc")),
        this.toggle("embeds.showHeader", t("showHeaderName"), t("showHeaderDesc")),
        this.number("embeds.embedMaxHeight", t("embedMaxHeightName"), t("embedMaxHeightDesc"), 100, 2000, 20),
        this.number("embeds.maxRows", t("maxRowsName"), t("maxRowsDesc"), 10, 500, 1),
        this.number("embeds.maxCols", t("maxColsName"), t("maxColsDesc"), 5, 100, 1),
      ],
    };
  }

  private formatsPage(): SettingDefinitionPage {
    const profileOptions: Record<string, string> = {};
    for (const profile of this.host.settings.office.pdfProfiles) {
      profileOptions[profile.id] = profile.name || profile.id;
    }
    return {
      type: "page",
      name: t("groupFormats"),
      items: [
        this.toggle("pdfOwned", t("pdfOwnedName"), t("pdfOwnedDesc")),
        this.toggle("office.pdfAutoSave", t("pdfAutoSaveName"), t("pdfAutoSaveDesc")),
        this.dropdown(
          "office.pdfDefaultProfileId",
          t("pdfDefaultProfileName"),
          t("pdfDefaultProfileDesc"),
          profileOptions,
        ),
        this.text("pdfCmapUrl", t("pdfCmapUrlName"), t("pdfCmapUrlDesc"), DEFAULT_SETTINGS.pdfCmapUrl),
      ],
    };
  }

  private pptxPage(): SettingDefinitionPage {
    return {
      type: "page",
      name: t("groupPptx"),
      items: [
        this.dropdown("office.pptxDefaultViewMode", t("pptxViewModeName"), t("pptxViewModeDesc"), {
          single: t("pptxModeSingle"),
          scroll: t("pptxModeScroll"),
          grid: t("pptxModeGrid"),
        }),
        this.dropdown("office.pptxDefaultTransition", t("pptxTransitionName"), t("pptxTransitionDesc"), {
          auto: t("pptxTransitionAuto"),
          fade: t("pptxTransitionFade"),
          push: t("pptxTransitionPush"),
          wipe: t("pptxTransitionWipe"),
          zoom: t("pptxTransitionZoom"),
          flip: t("pptxTransitionFlip"),
          cut: t("pptxTransitionCut"),
        }),
        this.dropdown("office.pptxTransitionSpeed", t("pptxSpeedName"), t("pptxSpeedDesc"), {
          fast: t("pptxSpeedFast"),
          medium: t("pptxSpeedMedium"),
          slow: t("pptxSpeedSlow"),
        }),
        this.toggle("office.pptxShowSlideNumberBadge", t("pptxBadgeName"), t("pptxBadgeDesc")),
      ],
    };
  }

  private dropdown(
    key: string,
    name: string,
    desc: string,
    options: Record<string, string>,
  ): SettingDefinition {
    return {
      name,
      desc,
      control: { type: "dropdown", key, options, defaultValue: this.getControlValue(key) as string },
    };
  }

  private toggle(key: string, name: string, desc: string): SettingDefinition {
    return {
      name,
      desc,
      control: { type: "toggle", key, defaultValue: Boolean(this.getControlValue(key)) },
    };
  }

  private text(key: string, name: string, desc: string, placeholder: string): SettingDefinition {
    return {
      name,
      desc,
      control: {
        type: "text",
        key,
        placeholder,
        defaultValue: this.stringValue(key),
      },
    };
  }

  private number(
    key: string,
    name: string,
    desc: string,
    min: number,
    max: number,
    step: number,
  ): SettingDefinition {
    return {
      name,
      desc,
      control: {
        type: "number",
        key,
        min,
        max,
        step,
        defaultValue: Number(this.getControlValue(key) ?? min),
      },
    };
  }

  private stringValue(key: string): string {
    const value = this.getControlValue(key);
    return typeof value === "string" ? value : "";
  }

  override getControlValue(key: string): unknown {
    const settings = this.host.settings;
    switch (key) {
      case "language":
        return settings.language;
      case "appearance.tabSkin":
        return settings.appearance.tabSkin;
      case "appearance.embedSkin":
        return settings.appearance.embedSkin;
      case "appearance.defaultPaper":
        return settings.appearance.defaultPaper;
      case "appearance.rowHeaderWidth":
        return settings.appearance.rowHeaderWidth;
      case "appearance.columnHeaderHeight":
        return settings.appearance.columnHeaderHeight;
      case "appearance.table.style":
        return settings.appearance.table.style;
      case "appearance.table.stripes":
        return settings.appearance.table.stripes;
      case "appearance.table.density":
        return settings.appearance.table.density;
      case "appearance.table.radius":
        return settings.appearance.table.radius;
      case "appearance.table.cellOverride":
        return settings.appearance.table.cellOverride;
      case "embeds.enableDocx":
        return settings.embeds.enableDocx;
      case "embeds.enableSheet":
        return settings.embeds.enableSheet;
      case "embeds.enablePptx":
        return settings.embeds.enablePptx;
      case "embeds.enablePdf":
        return settings.embeds.enablePdf;
      case "embeds.showHeader":
        return settings.embeds.showHeader;
      case "embeds.embedMaxHeight":
        return settings.embeds.embedMaxHeight;
      case "embeds.maxRows":
        return settings.embeds.maxRows;
      case "embeds.maxCols":
        return settings.embeds.maxCols;
      case "pdfOwned":
        return settings.pdfOwned;
      case "pdfCmapUrl":
        return settings.pdfCmapUrl;
      case "office.pdfAutoSave":
        return settings.office.pdfAutoSave;
      case "office.pdfDefaultProfileId":
        return settings.office.pdfDefaultProfileId;
      case "office.pptxDefaultViewMode":
        return settings.office.pptxDefaultViewMode;
      case "office.pptxDefaultTransition":
        return settings.office.pptxDefaultTransition;
      case "office.pptxTransitionSpeed":
        return settings.office.pptxTransitionSpeed;
      case "office.pptxShowSlideNumberBadge":
        return settings.office.pptxShowSlideNumberBadge;
      default:
        return undefined;
    }
  }

  override async setControlValue(key: string, value: unknown): Promise<void> {
    const settings = this.host.settings;
    switch (key) {
      case "language": {
        settings.language = value === "zh" || value === "en" ? value : "auto";
        configureI18n(settings.language);
        await this.host.applySettingsChanged({ language: true });
        this.refresh();
        return;
      }
      case "appearance.tabSkin":
      case "appearance.embedSkin":
      case "appearance.defaultPaper": {
        const field = key.slice("appearance.".length) as
          | "tabSkin"
          | "embedSkin"
          | "defaultPaper";
        if (field === "defaultPaper") settings.appearance.sheetFollowTheme = false;
        (settings.appearance as unknown as Record<string, unknown>)[field] = String(value);
        await this.host.applySettingsChanged({ appearance: true });
        return;
      }
      case "appearance.rowHeaderWidth":
        settings.appearance.rowHeaderWidth = clamp(value, 24, 96, DEFAULT_SETTINGS.appearance.rowHeaderWidth);
        await this.host.applySettingsChanged({ appearance: true });
        return;
      case "appearance.columnHeaderHeight":
        settings.appearance.columnHeaderHeight = clamp(value, 18, 60, DEFAULT_SETTINGS.appearance.columnHeaderHeight);
        await this.host.applySettingsChanged({ appearance: true });
        return;
      case "appearance.table.style":
        settings.appearance.table.style = value as typeof settings.appearance.table.style;
        await this.host.applySettingsChanged({ appearance: true });
        return;
      case "appearance.table.stripes":
        settings.appearance.table.stripes = value as typeof settings.appearance.table.stripes;
        await this.host.applySettingsChanged({ appearance: true });
        return;
      case "appearance.table.density":
        settings.appearance.table.density = value as typeof settings.appearance.table.density;
        await this.host.applySettingsChanged({ appearance: true });
        return;
      case "appearance.table.radius":
        settings.appearance.table.radius = value as typeof settings.appearance.table.radius;
        await this.host.applySettingsChanged({ appearance: true });
        return;
      case "appearance.table.cellOverride":
        settings.appearance.table.cellOverride = value as typeof settings.appearance.table.cellOverride;
        await this.host.applySettingsChanged({ appearance: true });
        if (settings.appearance.table.cellOverride === "theme") {
          new Notice(t("cellOverrideThemeNotice"));
        }
        return;
      case "embeds.enableDocx":
      case "embeds.enableSheet":
      case "embeds.enablePptx":
      case "embeds.enablePdf":
      case "embeds.showHeader": {
        const name = key.slice("embeds.".length) as
          | "enableDocx"
          | "enableSheet"
          | "enablePptx"
          | "enablePdf"
          | "showHeader";
        settings.embeds[name] = Boolean(value);
        await this.host.applySettingsChanged({ embeds: true });
        return;
      }
      case "embeds.embedMaxHeight":
        settings.embeds.embedMaxHeight = clamp(value, 100, 2000, DEFAULT_SETTINGS.embeds.embedMaxHeight);
        await this.host.applySettingsChanged({ embeds: true });
        return;
      case "embeds.maxRows":
        settings.embeds.maxRows = clamp(value, 10, 500, DEFAULT_SETTINGS.embeds.maxRows);
        await this.host.applySettingsChanged({ embeds: true });
        return;
      case "embeds.maxCols":
        settings.embeds.maxCols = clamp(value, 5, 100, DEFAULT_SETTINGS.embeds.maxCols);
        await this.host.applySettingsChanged({ embeds: true });
        return;
      case "pdfOwned":
        await this.host.setPdfOwned(Boolean(value));
        return;
      case "pdfCmapUrl": {
        // Empty input is an explicit offline request (embedded tables only).
        settings.pdfCmapUrl = (typeof value === "string" ? value : "").trim();
        await this.host.applySettingsChanged({ cmap: true, embeds: true });
        return;
      }
      case "office.pdfAutoSave":
        settings.office.pdfAutoSave = Boolean(value);
        await this.host.applySettingsChanged({ appearance: true });
        return;
      case "office.pdfDefaultProfileId":
        settings.office.pdfDefaultProfileId = String(value);
        await this.host.applySettingsChanged({ appearance: true });
        this.host.notifyColorSchemeChanged();
        return;
      case "office.pptxDefaultViewMode":
        settings.office.pptxDefaultViewMode = value as typeof settings.office.pptxDefaultViewMode;
        await this.host.applySettingsChanged({ pptx: true });
        return;
      case "office.pptxDefaultTransition":
        settings.office.pptxDefaultTransition = String(value);
        await this.host.applySettingsChanged({ pptx: true });
        return;
      case "office.pptxTransitionSpeed":
        settings.office.pptxTransitionSpeed = value as typeof settings.office.pptxTransitionSpeed;
        await this.host.applySettingsChanged({ pptx: true });
        return;
      case "office.pptxShowSlideNumberBadge":
        settings.office.pptxShowSlideNumberBadge = Boolean(value);
        await this.host.applySettingsChanged({ pptx: true });
        return;
      default:
        await this.host.applySettingsChanged({});
    }
  }

  /** Re-render after a language switch so all labels refresh immediately. */
  private refresh(): void {
    const self = this as unknown as { update?: () => void; display?: () => void };
    if (typeof self.update === "function") self.update();
    else if (typeof self.display === "function") self.display();
  }
}
