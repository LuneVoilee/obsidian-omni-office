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
  version: "0.1.0",
  minAppVersion: "1.13.0",
  description: "test",
  author: "tester",
  dir: ".obsidian/plugins/omni-office",
  isDesktopOnly: true,
};

async function boot(opts = {}) {
  const app = makeFakeApp({ rootDir: root, legacyFiles: opts.legacyFiles });
  app.saveLatencyMs = opts.saveLatencyMs ?? 5;
  if (opts.seedData) app.dataStore.set("omni-office", structuredClone(opts.seedData));
  globalThis.__notices.length = 0;

  const host = new HostPlugin(app, { ...hostManifest });
  let onloadPromise;
  const origOnload = host.onload.bind(host);
  host.onload = () => (onloadPromise ??= Promise.resolve(origOnload()));
  host.load();
  await onloadPromise;
  return { app, host };
}

test("default onload registers 5 view types, routes extensions, and avoids conflicts", async () => {
  const { app, host } = await boot();
  assert.equal(host._loaded, true);

  for (const vt of ["any-viewer-file", "docx-editor-view", "spreadsheet-editor-view", "pptx-view", "pdf-editor-view"]) {
    assert.equal(app.viewRegistry.views.has(vt), true, `view type ${vt} should be registered`);
  }

  const map = app.viewRegistry.extensionMap;
  assert.equal(map.get("docx"), "docx-editor-view");
  assert.equal(map.get("xlsx"), "spreadsheet-editor-view");
  assert.equal(map.get("csv"), "spreadsheet-editor-view");
  assert.equal(map.get("tsv"), "spreadsheet-editor-view");
  assert.equal(map.get("pptx"), "pptx-view");
  assert.equal(map.get("pdf"), "pdf-editor-view");
  assert.equal(map.get("html"), "any-viewer-file");
  assert.equal(map.get("txt"), "any-viewer-file");
  assert.equal(map.get("xls"), "any-viewer-file");
  assert.equal(map.get("md"), "markdown"); // native markdown untouched
  assert.equal(map.has("pages"), false); // iwork disabled by default

  // No conflict notices or failure popups during onload.
  assert.deepEqual(globalThis.__notices, []);

  // 3 settings tabs with unique ids; host tab is declarative.
  assert.equal(app.setting.tabs.length, 3);
  const ids = app.setting.tabs.map((t) => t.id);
  assert.equal(new Set(ids).size, 3, `setting tab ids must be unique: ${ids.join(", ")}`);
  const hostTab = app.setting.tabs.find((t) => t.plugin === host);
  assert.ok(hostTab, "host settings tab registered");
  const defs = hostTab.getSettingDefinitions();
  assert.equal(defs.length, 7);
  assert.equal(hostTab.getControlValue("pdf"), "office");

  // Commands: host + both sub-plugin namespaces exist and are unique.
  const commandIds = [...app.commands.keys()];
  assert.ok(app.commands.has("omni-office:open-in-office-suite"));
  assert.ok(app.commands.has("omni-office:open-in-any-viewer"));
  assert.ok(commandIds.some((id) => id.endsWith(":pdf-save-document")));
  assert.ok(commandIds.some((id) => id.endsWith(":search-in-document-view")));
  assert.ok(commandIds.some((id) => id.endsWith(":insert-file")));
  assert.equal(new Set(commandIds).size, commandIds.length);

  // Embed pipeline & ribbon & deep links registered.
  assert.ok(app.postProcessors.length >= 1);
  assert.equal(app.ribbonIcons.length, 1);
  assert.equal(globalThis.__docListeners.get("click")?.size ?? 0, 1);

  host.unload();
});

test("live routing changes, PDF fallback, and Any Viewer format toggles never collide", async () => {
  const { app, host } = await boot();
  // Give Office Suite a non-default setting first to prove AV saves never clobber it.
  const officeTab = app.setting.tabs.find((t) => t.plugin !== host && t.id.endsWith("-office-suite"));
  officeTab.plugin.settings.pdfAutoSave = false;
  await officeTab.plugin.saveSettings();
  const map = app.viewRegistry.extensionMap;

  await host.setRoutingHandler("docx", "any-viewer");
  assert.equal(map.get("docx"), "any-viewer-file");
  await host.setRoutingHandler("docx", "office");
  assert.equal(map.get("docx"), "docx-editor-view");

  await host.setRoutingHandler("pdf", "native");
  assert.equal(map.get("pdf"), "pdf");
  await host.setRoutingHandler("pdf", "office");
  assert.equal(map.get("pdf"), "pdf-editor-view");

  // AnyViewer format toggle OFF -> ON when docx belongs to Any Viewer.
  await host.setRoutingHandler("docx", "any-viewer");
  const avTab = app.setting.tabs.find((t) => t.plugin !== host && t.id.endsWith("-any-viewer"));
  assert.ok(avTab);
  avTab.setControlValue("enableDocx", false);
  assert.equal(map.has("docx"), false, "docx must be released when AV toggle turns off");
  avTab.setControlValue("enableDocx", true);
  assert.equal(map.get("docx"), "any-viewer-file", "docx reclaimed when AV toggle turns back on");

  // Give queued namespace saves time to flush to host data.json.
  await new Promise((r) => setTimeout(r, 100));
  const persisted = app.dataStore.get("omni-office");
  assert.equal(persisted.format, 1);
  assert.equal(persisted.anyViewer.settings.enableDocx, true);
  assert.equal(persisted.routing.handlers.docx, "any-viewer");
  assert.equal(persisted.officeSuite?.pdfAutoSave, false, "officeSuite section never clobbered by AV saves");
  assert.equal(app.dataStore.has("omni-office-any-viewer"), false, "sub-plugin never writes separate data.json");
  assert.equal(app.dataStore.has("omni-office-office-suite"), false);

  // Concurrent settings writes from both sub-plugins do not clobber routing.
  await Promise.all([
    host.setRoutingHandler("xlsx", "any-viewer"),
    (async () => { avTab.plugin.settings.tableStripe = true; await avTab.plugin.saveSettings(); })(),
  ]);
  await new Promise((r) => setTimeout(r, 100));
  const after = app.dataStore.get("omni-office");
  assert.equal(after.routing.handlers.xlsx, "any-viewer");
  assert.equal(after.anyViewer.settings.tableStripe, true);

  host.unload();
});

test("context menu and cross-open commands open a fresh leaf in target view", async () => {
  const { app, host } = await boot();

  const docx = new TFile("notes/report.docx");
  app.workspace.trigger("file-menu", new FakeMenu(), docx); // non-TFile? TFile is instance so ok
  const menu = new FakeMenu();
  app.workspace.trigger("file-menu", menu, docx);
  assert.equal(menu.items.length, 2);
  const avItem = menu.items.find((i) => i.title.includes("Any Viewer"));
  assert.ok(avItem, "menu offers Any Viewer open");
  avItem.click();
  await new Promise((r) => setTimeout(r, 10));
  const leaf = app.leaves.at(-1);
  assert.equal(leaf.currentViewType, "any-viewer-file");
  assert.deepEqual(leaf.stateHistory[0].state, { file: "notes/report.docx" });

  // PDF context menu only offers Office Suite (Any Viewer never claims PDF).
  const pdfMenu = new FakeMenu();
  app.workspace.trigger("file-menu", pdfMenu, new TFile("papers/p.pdf"));
  assert.equal(pdfMenu.items.length, 1);

  // Commands follow active file.
  app.workspace._activeFile = new TFile("notes/report.docx");
  const cmdAv = app.commands.get("omni-office:open-in-any-viewer");
  assert.equal(cmdAv.checkCallback(true), true);
  cmdAv.checkCallback(false);
  await new Promise((r) => setTimeout(r, 10));
  assert.equal(app.leaves.at(-1).currentViewType, "any-viewer-file");

  app.workspace._activeFile = new TFile("papers/p.pdf");
  assert.equal(cmdAv.checkCallback(true), false, "open-in-any-viewer unavailable for pdf");
  const cmdOffice = app.commands.get("omni-office:open-in-office-suite");
  assert.equal(cmdOffice.checkCallback(true), true);
  cmdOffice.checkCallback(false);
  await new Promise((r) => setTimeout(r, 10));
  assert.equal(app.leaves.at(-1).currentViewType, "pdf-editor-view");

  host.unload();
});

test("legacy plugin data.json is imported once into namespaced sections", async () => {
  const legacyFiles = new Map([
    [".obsidian/plugins/any-viewer/data.json", JSON.stringify({ format: 2, settings: { language: "en", enableHtml: false }, readingPositions: {} })],
    [".obsidian/plugins/office-suite/data.json", JSON.stringify({ pdfAutoSave: false, pdfDefaultProfileId: "zotero-default" })],
  ]);
  const { app, host } = await boot({ legacyFiles });
  const persisted = app.dataStore.get("omni-office");
  assert.equal(persisted.anyViewer.settings.enableHtml, false);
  assert.equal(persisted.anyViewer.settings.language, "en");
  assert.equal(persisted.officeSuite.pdfAutoSave, false);
  assert.equal(host.routing.handlers.docx ?? "office", "office");

  const avSub = app.setting.tabs.find((t) => t.id.endsWith("-any-viewer")).plugin;
  assert.equal(avSub.settings.enableHtml, false, "sub-plugin loaded migrated AV settings");
  host.unload();
});

test("data.json from the previous merged plugin id (office-any-viewer) is migrated once", async () => {
  const legacyFiles = new Map([
    [".obsidian/plugins/office-any-viewer/data.json", JSON.stringify({
      format: 1,
      routing: { handlers: { docx: "any-viewer", pdf: "native" } },
      anyViewer: { format: 2, settings: { language: "en", enableHtml: false }, readingPositions: {} },
      officeSuite: { pdfAutoSave: false },
    })],
  ]);
  const { app, host } = await boot({ legacyFiles });
  const persisted = app.dataStore.get("omni-office");
  assert.equal(host.routing.handlers.docx, "any-viewer", "imported routing applied during onload");
  assert.equal(host.routing.handlers.pdf, "native");
  assert.equal(app.viewRegistry.extensionMap.get("docx"), "any-viewer-file");
  assert.equal(app.viewRegistry.extensionMap.get("pdf"), "pdf");
  assert.equal(persisted.anyViewer.settings.enableHtml, false);
  assert.equal(persisted.officeSuite.pdfAutoSave, false);
  assert.equal(app.dataStore.has("office-any-viewer"), false, "old id is never written back");
  host.unload();
});

test("unload removes every view, command, tab, event and restores native PDF", async () => {
  const { app, host } = await boot();
  assert.equal(app.commands.size > 0, true);
  assert.equal(app.setting.tabs.length, 3);

  host.unload();
  // Allow fire-and-forget position persistence to finish.
  await new Promise((r) => setTimeout(r, 60));

  assert.equal(app.setting.tabs.length, 0);
  assert.equal(app.commands.size, 0);
  assert.equal(app.viewRegistry.views.size, 2, "only initial core views remain");
  assert.equal(app.viewRegistry.extensionMap.get("pdf"), "pdf");
  assert.equal(app.viewRegistry.extensionMap.size, 2, "all plugin-claimed extensions released (pdf + md remain)");
  assert.equal(app.postProcessors.length, 0);
  assert.equal(app.ribbonIcons.length, 0);
  assert.equal(app.workspace.countListeners("file-menu"), 0);
  assert.equal(globalThis.__docListeners.get("click")?.size ?? 0, 0);
});
