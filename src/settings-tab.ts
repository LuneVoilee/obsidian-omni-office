import { App, PluginSettingTab, type SettingDefinition, type SettingDefinitionItem } from "obsidian";
import type OmniOfficePlugin from "./main";
import { ROUTABLE_EXTENSIONS, type ExtensionHandler } from "./core/routing";
import { t } from "./i18n";

export class OmniOfficeSettingTab extends PluginSettingTab {
  private readonly host: OmniOfficePlugin;

  constructor(app: App, host: OmniOfficePlugin) {
    super(app, host);
    this.host = host;
  }

  override getSettingDefinitions(): SettingDefinitionItem[] {
    const items: SettingDefinition[] = ROUTABLE_EXTENSIONS.map((ext) => {
      const options: Record<string, string> = ext === "pdf"
        ? { office: t("handlerOfficePdf"), native: t("handlerNativePdf") }
        : { office: t("handlerOfficeEditor"), "any-viewer": t("handlerAnyViewer") };
      return {
        name: `.${ext}`,
        desc: t("extDesc", ext),
        control: { type: "dropdown" as const, key: ext, defaultValue: "office", options },
      };
    });

    return [
      {
        name: t("settingsRoutingHeading"),
        desc: t("settingsRoutingDesc"),
        render: (setting) => {
          setting.setName(t("settingsRoutingHeading")).setDesc(t("settingsRoutingDesc"));
        },
      },
      ...items,
    ];
  }

  override getControlValue(key: string): unknown {
    return this.host.routing.handlers[key] ?? "office";
  }

  override setControlValue(key: string, value: unknown): Promise<void> {
    return this.host.setRoutingHandler(key, value as ExtensionHandler);
  }
}
