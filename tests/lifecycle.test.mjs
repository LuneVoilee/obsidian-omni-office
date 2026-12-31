import test from "node:test";
import assert from "node:assert/strict";
import { createRequire } from "node:module";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { installBrowserGlobals } from "./setup-globals.cjs";

installBrowserGlobals();

const require = createRequire(import.meta.url);
const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const obsidianStub = require("./obsidian-stub.cjs");
const { makeFakeApp, FakeMenu } = require("./fake-app.cjs");
const { TFile } = obsidianStub;

// Route CJS `require("obsidian")` from the real production main.js to our stub.
const Module = require("node:module");
const origModuleLoad = Module._load;
Module._load = function (request, ...rest) {
  if (request === "obsidian") return obsidianStub;
  if (request === "electron") return { shell: { openPath: async () => "" } };
  return origModuleLoad.call(this, request, ...rest);
};

const hostModule = require(path.join(root, "main.js"));
const HostPlugin = hostModule.default ?? hostModule;

const hostManifest = {
  id: "omni-office",
  name: "Omni Office",
  version: "1.0.0",
  minAppVersion: "1.13.0",
  description: "single-engine office editor",
  author: "tester",
  dir: ".obsidian/plugins/omni-office",
  isDesktopOnly: true,
};

async function boot(opts = {}) {
  const app = makeFakeApp({ rootDir: root });
  app.saveLatencyMs = 1;
  if (opts.seedData) app.dataStore.set("omni-office", structuredClone(opts.seedData));
  if (opts.conflict) {
    app.viewRegistry.views.set("foreign-view", () => ({}));
    app.viewRegistry.extensionMap[opts.conflict] = "foreign-view";
  }
  globalThis.__notices.length = 0;

  const host = new HostPlugin(app, { ...hostManifest });
  let onloadPromise;
  const origOnload = host.onload.bind(host);
  host.onload = () => (onloadPromise ??= Promise.resolve(origOnload()));
  host.load();
  await onloadPromise;
  return { app, host };
}

const OFFICE_VIEWS = ["docx", "xlsx", "csv", "tsv", "pptx", "pdf"];
const VIEW_TYPES = [
  "docx-editor-view",
  "spreadsheet-editor-view",
  "pptx-view",
  "pdf-editor-view",
];

test("onload registers only the 4 Office Suite views, owns office extensions, single settings tab and prefixed commands", async () => {
  const { app, host } = await boot();
  assert.equal(host._loaded, true);

  for (const vt of VIEW_TYPES) {
    assert.equal(app.viewRegistry.views.has(vt), true, `view type ${vt} registered`);
  }
  assert.equal(app.viewRegistry.views.has("any-viewer-file"), false, "Any Viewer view removed");

  const map = app.viewRegistry.extensionMap;
  assert.equal(map.docx, "docx-editor-view");
  assert.equal(map.xlsx, "spreadsheet-editor-view");
  assert.equal(map.csv, "spreadsheet-editor-view");
  assert.equal(map.tsv, "spreadsheet-editor-view");
  assert.equal(map.pptx, "pptx-view");
  assert.equal(map.pdf, "pdf-editor-view");
  assert.equal(map.md, "markdown");
  assert.equal(app.viewRegistry.getTypeByExtension("pdf"), "pdf-editor-view");
  for (const retired of ["html", "txt", "xls", "pages", "key", "numbers"]) {
    assert.equal(retired in map, false, `retired extension .${retired} must not be claimed`);
  }
  assert.deepEqual(globalThis.__notices, [], "no failure notices on a clean load");

  // One menu with six native subpages and no controls on the landing page.
  assert.equal(app.setting.tabs.length, 1);
  const tab = app.setting.tabs[0];
  assert.equal(tab.id, "omni-office");
  const defs = tab.getSettingDefinitions();
  assert.equal(defs.length, 1);
  assert.equal(defs[0].type, "group");
  assert.equal(defs[0].cls, "omni-settings-home");
  const pages = defs[0].items;
  assert.equal(pages.length, 6);
  assert.equal(new Set(pages.map(page => page.name)).size, 6);
  for (const page of pages) {
    assert.equal(page.type, "page");
    assert.ok(page.name);
    assert.ok(page.desc?.trim());
    assert.ok(page.items.length > 0);
  }
  assert.deepEqual(pages.slice(0, 5).map(page => page.items[0].control.key), [
    "language", "appearance.tabSkin", "embeds.enableDocx", "pdfOwned", "office.pptxDefaultViewMode",
  ]);
  assert.ok(pages[5].items.some(item => item.desc.includes("Ctrl+Shift+ArrowDown")));
  assert.equal(tab.getControlValue("language"), "auto");
  assert.ok(pages[1].items.every(item => !item.control?.key.startsWith("appearance.table.")));
  assert.equal(tab.getControlValue("appearance.table.style"), undefined);
  assert.equal(tab.getControlValue("appearance.rowHeaderWidth"), 36);
  assert.equal(tab.getControlValue("appearance.columnHeaderHeight"), 24);
  assert.equal(tab.getControlValue("embeds.maxRows"), 100);

  // Commands: all prefixed with the plugin name, including every PPTX/PDF action.
  const commandIds = [...app.commands.keys()];
  assert.equal(new Set(commandIds).size, commandIds.length);
  for (const cmd of app.commands.values()) {
    assert.ok(cmd.name.startsWith("Omni Office:"), `command "${cmd.name}" uses the Omni Office prefix`);
  }
  assert.ok(app.commands.has("omni-office:open-current-file"));
  for (const legacy of [
    ":open-in-office-suite",
    ":open-in-any-viewer",
    ":insert-file",
    ":search-in-document-view",
  ]) {
    assert.equal(commandIds.some((id) => id.endsWith(legacy)), false, `legacy command ${legacy} removed`);
  }
  assert.equal(commandIds.length, 13);

  // Single file-menu entry for Office files.
  const menu = new FakeMenu();
  app.workspace.trigger("file-menu", menu, new TFile("notes/report.docx"));
  assert.equal(menu.items.length, 1);
  assert.ok(menu.items[0].title.includes("Omni Office"));
  const mdMenu = new FakeMenu();
  app.workspace.trigger("file-menu", mdMenu, new TFile("notes/note.md"));
  assert.equal(mdMenu.items.length, 0);

  // Embed pipeline registered.
  assert.ok(app.postProcessors.length >= 1);

  host.unload();
});

test("language changes preserve the open general page across refreshes", async (t) => {
  const { app, host } = await boot({ seedData: { format: 2, language: "zh" } });
  t.after(() => host.unload());
  const tab = app.setting.tabs[0];
  const pageKey = page => page.id ?? page.name;
  const path = pageKey(tab.getSettingDefinitions()[0].items[0]);
  let active;
  tab.update = () => {
    active = tab.getSettingDefinitions()[0].items.find(page => pageKey(page) === path);
  };
  for (const language of ["en", "zh", "auto", "en"]) {
    active = undefined;
    await tab.setControlValue("language", language);
    assert.ok(active, `open page disappeared after switching to ${language}`);
    const row = active.items.find(item => item.control?.key === "language");
    assert.equal(row.control.type, "dropdown");
    assert.equal(row.control.defaultValue, language);
    assert.equal(app.dataStore.get("omni-office").language, language);
    if (language !== "auto") {
      assert.equal(row.name, language === "zh" ? "界面语言" : "Interface language");
    }
  }
});

test("Obsidian 1.13 can still resolve the general page by name", async (t) => {
  t.mock.method(obsidianStub, "requireApiVersion", () => false);
  const { app, host } = await boot({ seedData: { format: 2, language: "zh" } });
  t.after(() => host.unload());
  const tab = app.setting.tabs[0];
  const general = () => tab.getSettingDefinitions()[0].items[0];
  const before = general();
  await tab.setControlValue("language", "en");
  assert.equal(general().name, before.name);
  assert.notEqual(general().items[0].name, before.items[0].name);
});

test("changing a skin preserves existing table display preferences", async () => {
  const table = { style: "minimal", stripes: "on", density: "compact", radius: "square", cellOverride: "theme" };
  const { app, host } = await boot({ seedData: { format: 2, appearance: { table } } });
  await app.setting.tabs[0].setControlValue("appearance.tabSkin", "obsidian-native");
  const saved = app.dataStore.get("omni-office").appearance;
  assert.equal(saved.tabSkin, "obsidian-native");
  assert.deepEqual(saved.table, table);
  host.unload();
});

test("spreadsheet key capture rejects conflicts and persists disable/reset", async () => {
  const {app, host} = await boot();
  const item = app.setting.tabs[0].getSettingDefinitions()[0].items[5].items.find(i => i.desc.endsWith(" F2"));
  const button = { blur() { this.onblur(); } }, extras = [];
  item.render({controlEl:{createEl:()=>button},addExtraButton(fn){
    fn({setIcon(){return this},setTooltip(){return this},onClick(cb){extras.push(cb)}});
  }});
  const record = key => {
    button.onclick();
    button.onkeydown({key, preventDefault(){}, stopPropagation(){}});
  };
  record("F4");
  assert.equal(button.textContent, "F2");
  record("F8");
  assert.equal(host.settings.sheetKeys.F2, "F8");
  extras[0]();
  await host.saveSettings();
  const saved = app.dataStore.get("omni-office");
  assert.equal(saved.sheetKeys.F2, "");
  extras[1]();
  assert.equal(button.textContent, "F2");
  assert.equal(host.settings.sheetKeys.F2, undefined);
  host.unload();
  const reopened = await boot({seedData:saved});
  assert.equal(reopened.host.settings.sheetKeys.F2, "");
  reopened.host.unload();
});

test("PDF ownership toggle and single extension writer restore native pdf on release", async () => {
  const { app, host } = await boot();
  const map = app.viewRegistry.extensionMap;
  const tab = app.setting.tabs[0];

  await tab.setControlValue("pdfOwned", false);
  assert.equal(host.settings.pdfOwned, false);
  assert.equal(map.pdf, "pdf", "native pdf reader restored");
  assert.equal(map.docx, "docx-editor-view", "other office extensions untouched");
  assert.ok(globalThis.__notices.some((n) => n.message.includes("原生")));

  await tab.setControlValue("pdfOwned", true);
  assert.equal(map.pdf, "pdf-editor-view");

  // Settings changes persist through saveSettings and apply immediately.
  await tab.setControlValue("appearance.embedSkin", "office-native");
  assert.equal(host.settings.appearance.embedSkin, "office-native");
  await tab.setControlValue("appearance.rowHeaderWidth", 30);
  await tab.setControlValue("appearance.columnHeaderHeight", 99);
  assert.equal(app.dataStore.get("omni-office").appearance.rowHeaderWidth, 30);
  assert.equal(app.dataStore.get("omni-office").appearance.columnHeaderHeight, 60);
  await tab.setControlValue("embeds.maxRows", 9999);
  assert.equal(host.settings.embeds.maxRows, 500, "numeric controls are clamped");
  await tab.setControlValue("language", "en");
  assert.equal(host.settings.language, "en");
  assert.equal(app.dataStore.get("omni-office").language, "en");

  host.unload();
});

test("extension conflicts are isolated per extension and reported once", async () => {
  const { app, host } = await boot({ conflict: "docx" });
  const map = app.viewRegistry.extensionMap;
  assert.equal(map.docx, "foreign-view", "conflicting extension is never stolen");
  assert.equal(map.xlsx, "spreadsheet-editor-view");
  assert.equal(map.pptx, "pptx-view");
  assert.ok(globalThis.__notices.length >= 1, "conflict notice shown");
  const conflictNotices = globalThis.__notices.filter((n) => n.message.includes(".docx"));
  assert.equal(conflictNotices.length, 1, "aggregated notice shown once");
  assert.match(conflictNotices[0].message, /Disable the matching formats|关闭对应格式/);
  assert.doesNotMatch(conflictNotices[0].message, /Any Viewer/);
  host.unload();
});

test("PDF settings restore built-ins and a valid default when a profile is missing", async () => {
  const { host } = await boot({ seedData: {
    format: 2, office: { pdfDefaultProfileId: "removed", pdfProfiles: [] },
  } });
  const { pdfProfiles, pdfDefaultProfileId } = host.settings.office;
  assert.equal(pdfDefaultProfileId, "zotero-default");
  assert.ok(pdfProfiles.some(profile => profile.id === pdfDefaultProfileId));
  host.unload();
});

test("legacy v0.1 envelope migrates language, pdf ownership, table stripes and Office Suite PDF settings", async () => {
  const { app, host } = await boot({
    seedData: {
      format: 1,
      routing: { handlers: { pdf: "native", docx: "any-viewer" } },
      anyViewer: {
        format: 2,
        settings: { language: "en", tableStripe: true, enableDocx: true },
        embedMaxHeight: 560,
      },
      officeSuite: {
        pdfAutoSave: false,
        pdfDefaultProfileId: "zotero-default",
        pptxDefaultViewMode: "grid",
      },
    },
  });

  assert.equal(host.settings.format, 2);
  assert.equal(host.settings.language, "en");
  assert.equal(host.settings.pdfOwned, false);
  assert.equal(host.settings.appearance.table.stripes, "on");
  assert.equal(host.settings.embeds.embedMaxHeight, 560);
  assert.equal(host.settings.office.pdfAutoSave, false);
  assert.equal(host.settings.office.pptxDefaultViewMode, "grid");

  // pdf was handed to the native reader; other formats still claimed.
  const map = app.viewRegistry.extensionMap;
  assert.equal(map.pdf, "pdf");
  assert.equal(map.docx, "docx-editor-view");

  // Commands use the persisted language immediately.
  const openCmd = app.commands.get("omni-office:open-current-file");
  assert.ok(openCmd.name.startsWith("Omni Office:"));
  assert.ok(openCmd.name.includes("Open current file"), `english command name, got: ${openCmd.name}`);

  host.unload();
});

test("unload releases every view, command, tab, listener and restores native pdf", async () => {
  const { app, host } = await boot();
  assert.equal(app.setting.tabs.length, 1);
  assert.ok(app.commands.size > 0);

  host.unload();
  await new Promise((r) => setTimeout(r, 20));

  assert.equal(app.setting.tabs.length, 0);
  assert.equal(app.commands.size, 0);
  assert.equal(app.viewRegistry.views.size, 2, "only initial core views remain");
  assert.equal(app.viewRegistry.extensionMap.pdf, "pdf");
  assert.equal(app.viewRegistry.ownerCount(), 2, "only pdf + md mappings remain");
  assert.equal(app.postProcessors.length, 0);
  assert.equal(app.workspace.countListeners("file-menu"), 0);
});

test("PDF ownership follows the live registry even after a foreign takeover", async () => {
  const { app, host } = await boot();
  assert.equal(host.ownsPdf(), true);
  app.viewRegistry.extensionMap.pdf = "foreign-view";
  assert.equal(host.ownsPdf(), false);
  host.unload();
  assert.equal(app.viewRegistry.extensionMap.pdf, "foreign-view");
});
