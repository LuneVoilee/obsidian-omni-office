import test from "node:test";
import assert from "node:assert/strict";
import { createRequire } from "node:module";
import { installBrowserGlobals } from "./setup-globals.cjs";
import { installFakeDom } from "./fake-dom.cjs";

installBrowserGlobals();

const require = createRequire(import.meta.url);
const obsidianStub = require("./obsidian-stub.cjs");
const { TFile } = obsidianStub;
const Module = require("node:module");
const origLoad = Module._load;
Module._load = function (request, ...rest) {
  if (request === "obsidian") return obsidianStub;
  if (request === "electron") return { shell: { openPath: async () => "" } };
  return origLoad.call(this, request, ...rest);
};

const { loadSource } = await import("./bundle.mjs");
const open = await loadSource("src/core/open.ts");
const { parseFragment } = await loadSource("src/embed/fragment.ts");
const { EmbedController } = await loadSource("src/embed/controller.ts");
const { normalizeSettings } = await loadSource("src/settings.ts");

const flush = async (rounds = 4) => {
  for (let i = 0; i < rounds; i++) await new Promise((r) => setTimeout(r, 0));
};

function file(path, text = "") {
  const f = new TFile(path);
  f.stat = { size: text.length || 8 };
  f.text = text;
  return f;
}

// ---------------------------------------------------------------------------
// Deep-link fragment -> subpath / ViewFragment
// ---------------------------------------------------------------------------

test("toSubpath and toViewFragment translate every fragment kind", () => {
  const { toSubpath, toViewFragment } = open;
  assert.equal(toSubpath(parseFragment("Data!aa2:xfd10", "sheet")), "Data!AA2:XFD10");
  assert.equal(toSubpath(parseFragment("Data!8:3", "sheet")), "Data!3:8");
  assert.equal(toSubpath({ type: "pages", start: 3, end: 5, raw: "3~5" }), "page=3");
  assert.equal(toSubpath({ type: "heading", text: "Chapter 1", raw: "Chapter 1" }), "Chapter 1");
  assert.equal(toSubpath({ type: "sheet", name: "汇总", raw: "汇总" }), "汇总");
  assert.equal(
    toSubpath({
      type: "sheetRange",
      sheet: "Data",
      range: { sc: 1, sr: 1, ec: 3, er: 4 },
      isRowForm: false,
      raw: "Data!A1:C4",
    }),
    "Data!A1:C4",
  );
  assert.equal(
    toSubpath({
      type: "sheetRange",
      range: { sc: 1, sr: 3, ec: 0, er: 7 },
      isRowForm: true,
      raw: "3:7",
    }),
    "3:7",
  );
  assert.deepEqual(toViewFragment({ type: "pages", start: 2, end: 2, raw: "2" }), {
    type: "pages",
    start: 2,
    end: 2,
  });
  assert.deepEqual(toViewFragment({ type: "heading", text: "H", raw: "H" }), {
    type: "heading",
    text: "H",
  });
  assert.deepEqual(
    toViewFragment({
      type: "sheetRange",
      sheet: "S",
      range: { sc: 1, sr: 2, ec: 2, er: 3 },
      isRowForm: false,
      raw: "S!A2:B3",
    }),
    {
      type: "sheetRange",
      sheet: "S",
      range: { sc: 1, sr: 2, ec: 2, er: 3 },
      isRowForm: false,
    },
  );
});

// ---------------------------------------------------------------------------
// openOfficeFile: reuse leaves, pass fragments through state and APIs
// ---------------------------------------------------------------------------

function makeOpenHost({ pdfOwned = true } = {}) {
  const settings = normalizeSettings(null);
  settings.pdfOwned = pdfOwned;
  const leavesByType = new Map();
  const createdLeaves = [];
  const revealed = [];
  const triggered = [];
  let getLeafCalls = 0;

  const app = {
    workspace: {
      getLeavesOfType(type) {
        return leavesByType.get(type) ?? [];
      },
      getLeaf(kind) {
        getLeafCalls++;
        const leaf = makeLeaf();
        createdLeaves.push(leaf);
        return leaf;
      },
      async revealLeaf(leaf) {
        revealed.push(leaf);
      },
      trigger(name) {
        triggered.push(name);
      },
    },
  };

  function makeLeaf() {
    const leaf = {
      view: null,
      viewState: null,
      openFileCalls: [],
      async setViewState(state) {
        leaf.viewState = state;
        leaf.view = leaf.makeView?.(state) ?? { file: { path: state.state?.file } };
      },
      async openFile(f, opts) {
        leaf.openFileCalls.push({ file: f, opts });
      },
    };
    return leaf;
  }

  return {
    host: { app, settings },
    leavesByType,
    createdLeaves,
    revealed,
    triggered,
    getLeafCalls: () => getLeafCalls,
  };
}

test("new docx leaf receives fragment via explicit applyFragment handoff (no persisted subpath)", async () => {
  const env = makeOpenHost();
  const doc = file("notes/report.docx");
  const applied = [];
  const originalGetLeaf = env.host.app.workspace.getLeaf;
  env.host.app.workspace.getLeaf = (kind) => {
    const leaf = originalGetLeaf.call(env.host.app.workspace, kind);
    leaf.makeView = () => ({
      file: doc,
      applyFragment: (f) => applied.push(f),
    });
    return leaf;
  };
  await open.openOfficeFile(
    env.host,
    doc,
    parseFragment("page=2~3", "docx"),
  );
  assert.equal(env.createdLeaves.length, 1);
  const leaf = env.createdLeaves[0];
  assert.equal(env.getLeafCalls(), 1);
  assert.deepEqual(leaf.viewState, {
    type: "docx-editor-view",
    active: true,
    state: { file: "notes/report.docx" },
  });
  assert.deepEqual(applied, [{ type: "pages", start: 2, end: 3 }]);
});

test("existing docx leaf is reused and receives applyFragment instead of a duplicate tab", async () => {
  const env = makeOpenHost();
  const doc = file("notes/reused.docx");
  const applied = [];
  const ephemeral = [];
  const leaf = {
    view: {
      file: doc,
      applyFragment: (f) => applied.push(f),
      setEphemeralState: (s) => ephemeral.push(s),
    },
  };
  env.leavesByType.set("docx-editor-view", [leaf]);

  await open.openOfficeFile(env.host, doc, parseFragment("page=4~6", "docx"));
  assert.equal(env.createdLeaves.length, 0, "no second tab opened");
  assert.equal(env.revealed[0], leaf, "existing leaf revealed");
  assert.deepEqual(applied, [{ type: "pages", start: 4, end: 6 }]);
  assert.deepEqual(ephemeral, []);

  // Views without applyFragment fall back to subpath ephemeral state.
  const headingLeaf = {
    view: {
      file: doc,
      setEphemeralState: (s) => ephemeral.push(s),
    },
  };
  env.leavesByType.set("docx-editor-view", [headingLeaf]);
  await open.openOfficeFile(env.host, doc, parseFragment("Summary", "docx"));
  assert.deepEqual(ephemeral, [{ subpath: "Summary" }]);
});

test("new spreadsheet leaf sets subpath state and applies the structured range fragment", async () => {
  const env = makeOpenHost();
  const sheetFile = file("data/budget.xlsx");
  const applied = [];
  const created = [];
  const originalGetLeaf = env.host.app.workspace.getLeaf;
  env.host.app.workspace.getLeaf = (kind) => {
    const leaf = originalGetLeaf.call(env.host.app.workspace, kind);
    leaf.makeView = () => ({
      file: sheetFile,
      applyFragment: (f) => applied.push(f),
    });
    created.push(leaf);
    return leaf;
  };

  await open.openOfficeFile(env.host, sheetFile, parseFragment("S!A1:B2", "sheet"));
  assert.equal(created.length, 1);
  assert.equal(created[0].viewState.type, "spreadsheet-editor-view");
  assert.deepEqual(created[0].viewState.state, { file: "data/budget.xlsx" }, "subpath not persisted in view state");
  assert.deepEqual(applied, [
    {
      type: "sheetRange",
      sheet: "S",
      range: { sc: 1, sr: 1, ec: 2, er: 2 },
      isRowForm: false,
    },
  ]);
});

test("spreadsheet view accepts ordinary wikilink ephemeral subpaths", async () => {
  const { SpreadsheetView } = await loadSource(
    "vendor/office-suite/src/presentation/spreadsheet/spreadsheet-view.ts",
  );
  const view = Object.create(SpreadsheetView.prototype);
  const applied = [];
  view.applyFragment = (fragment) => applied.push(fragment);
  view.setEphemeralState({ subpath: "Data!B2:C3" });
  view.setEphemeralState({ subpath: "#Sheet2" });
  view.setEphemeralState({ subpath: "4:6" });
  assert.deepEqual(applied, [
    {
      type: "sheetRange",
      sheet: "Data",
      range: { sc: 2, sr: 2, ec: 3, er: 3 },
      isRowForm: false,
    },
    { type: "sheet", name: "Sheet2" },
    {
      type: "sheetRange",
      sheet: undefined,
      range: { sc: 1, sr: 4, ec: 0, er: 6 },
      isRowForm: true,
    },
  ]);
});

test("native PDF handoff carries #page=N via eState or ephemeral state", async () => {
  // New leaf when Omni Office does not own PDF.
  {
    const env = makeOpenHost({ pdfOwned: false });
    const pdf = file("paper.pdf");
    await open.openOfficeFile(env.host, pdf, parseFragment("3", "pdf"));
    const leaf = env.createdLeaves[0];
    assert.equal(leaf.viewState, null, "does not use Omni Office view state");
    assert.deepEqual(leaf.openFileCalls, [
      { file: pdf, opts: { active: true, eState: { subpath: "#page=3" } } },
    ]);
  }

  // Existing native leaf gets ephemeral state and is focused.
  {
    const env = makeOpenHost({ pdfOwned: false });
    const pdf = file("paper.pdf");
    const states = [];
    const leaf = { view: { file: pdf, setEphemeralState: (s) => states.push(s) } };
    env.leavesByType.set("pdf", [leaf]);
    await open.openOfficeFile(env.host, pdf, parseFragment("page=7", "pdf"));
    assert.equal(env.createdLeaves.length, 0);
    assert.equal(env.revealed[0], leaf);
    assert.deepEqual(states, [{ subpath: "#page=7" }]);
  }

  // No fragment: plain openFile, no empty eState.
  {
    const env = makeOpenHost({ pdfOwned: false });
    const pdf = file("plain.pdf");
    await open.openOfficeFile(env.host, pdf, null);
    assert.deepEqual(env.createdLeaves[0].openFileCalls, [
      { file: pdf, opts: { active: true } },
    ]);
  }

  // When Omni Office owns PDF, it opens its own view and hands over the page fragment.
  {
    const env = makeOpenHost({ pdfOwned: true });
    const pdf = file("owned.pdf");
    const applied = [];
    const originalGetLeaf = env.host.app.workspace.getLeaf;
    env.host.app.workspace.getLeaf = (kind) => {
      const leaf = originalGetLeaf.call(env.host.app.workspace, kind);
      leaf.makeView = () => ({
        file: pdf,
        applyFragment: (f) => applied.push(f),
      });
      return leaf;
    };
    await open.openOfficeFile(env.host, pdf, parseFragment("5", "pdf"));
    assert.equal(env.createdLeaves[0].viewState.type, "pdf-editor-view");
    assert.deepEqual(env.createdLeaves[0].viewState.state, { file: "owned.pdf" });
    assert.deepEqual(applied, [{ type: "pages", start: 5, end: 5 }]);
  }
});

test("rapid identical open requests collapse into one tab", async () => {
  const env = makeOpenHost();
  const doc = file("notes/dedup.docx");
  const frag = parseFragment("page=1", "docx");
  await open.openOfficeFile(env.host, doc, frag);
  await open.openOfficeFile(env.host, doc, frag);
  assert.equal(env.createdLeaves.length, 1);
  assert.equal(env.getLeafCalls(), 1);
});

// ---------------------------------------------------------------------------
// Embed controller: per-pane source resolution, ancestor removal, PDF release
// ---------------------------------------------------------------------------

function makeEmbedPlugin(files, { settings: patch, workspace } = {}) {
  const settings = normalizeSettings(null);
  if (patch) Object.assign(settings, patch);
  const byPath = new Map(files.map((f) => [f.path, f]));
  const plugin = {
    settings,
    app: {
      metadataCache: {
        getFirstLinkpathDest: (linkpath) => byPath.get(linkpath) ?? null,
      },
      vault: {
        getFiles: () => files,
        read: async (f) => byPath.get(f.path)?.text ?? "",
        readBinary: async () => new Uint8Array(0),
      },
      workspace,
    },
    registerMarkdownPostProcessor: () => {},
    saveSettings: async () => {},
    refreshAppearance: () => {},
  };
  return plugin;
}

function makeSpan(src) {
  const span = document.createElement("span");
  span.className = "internal-embed";
  span.setAttribute("src", src);
  return span;
}

test("live-preview sweep resolves each embed against its own pane's note", async () => {
  const dom = installFakeDom();
  const fileA = file("notes/a/data.tsv", "a\n1\n");
  const fileB = file("notes/b/data.tsv", "b\n2\n");
  const seen = [];
  const plugin = makeEmbedPlugin([fileA, fileB]);
  plugin.app.metadataCache.getFirstLinkpathDest = (linkpath, sourcePath) => {
    seen.push(`${sourcePath}:${linkpath}`);
    return sourcePath === "notes/a.md" ? fileA : fileB;
  };

  const noteA = document.createElement("div");
  const noteB = document.createElement("div");
  const spanA = makeSpan("data.tsv");
  const spanB = makeSpan("data.tsv");
  noteA.appendChild(spanA);
  noteB.appendChild(spanB);
  dom.body.appendChild(noteA);
  dom.body.appendChild(noteB);

  const leafA = { view: { containerEl: noteA, contentEl: noteA, file: { path: "notes/a.md" } } };
  const leafB = { view: { containerEl: noteB, contentEl: noteB, file: { path: "notes/b.md" } } };
  plugin.app.workspace = {
    iterateAllLeaves(cb) {
      cb(leafA);
      cb(leafB);
    },
    getActiveFile: () => ({ path: "notes/a.md" }),
  };

  const controller = new EmbedController(plugin);
  controller.register();
  assert.equal(controller.activeCount, 2);
  assert.deepEqual(seen.sort(), ["notes/a.md:data.tsv", "notes/b.md:data.tsv"]);

  dom.IntersectionObserver.intersectAll();
  await flush();
  assert.equal(spanA.querySelector("td.sheet-cell").textContent, "a");
  assert.equal(spanB.querySelector("td.sheet-cell").textContent, "b");
  controller.dispose();
});

test("removing an ancestor container drains embeds on the next sweep", async () => {
  const dom = installFakeDom();
  const data = file("notes/data.tsv", "a\n1\n");
  const plugin = makeEmbedPlugin([data]);
  const wrapper = document.createElement("div");
  const span = makeSpan("data.tsv");
  wrapper.appendChild(span);
  dom.body.appendChild(wrapper);

  const controller = new EmbedController(plugin);
  controller.sweep(dom.body, "note.md");
  assert.equal(controller.activeCount, 1);
  const root = span.querySelector(".omni-embed");
  assert.ok(root);

  // Closing a tab removes the whole note container; no child mutation fires on
  // the span itself, so the sweep must notice the disconnected record.
  wrapper.remove();
  controller.sweep(dom.body, "note.md");
  assert.equal(controller.activeCount, 0, "disconnected embed record disposed");
  assert.equal(root.parentNode, null, "embed root detached");
  controller.dispose();
});

test("releaseKind('pdf') releases only PDF embeds and asks Markdown views to re-render natively", async () => {
  const dom = installFakeDom();
  const pdf = file("docs/paper.pdf");
  const sheet = file("docs/data.tsv", "a\n1\n");
  const triggered = [];
  const rerenders = [];
  const refreshes = [];
  const plugin = makeEmbedPlugin([pdf, sheet]);
  plugin.app.metadataCache.getFirstLinkpathDest = (linkpath) =>
    linkpath.endsWith(".pdf") ? pdf : sheet;

  const pdfSpan = makeSpan("paper.pdf");
  const sheetSpan = makeSpan("data.tsv");
  const readingHost = document.createElement("div");
  const liveHost = document.createElement("div");
  const livePdfSpan = makeSpan("paper.pdf#page=2");
  readingHost.appendChild(pdfSpan);
  liveHost.appendChild(livePdfSpan);
  dom.body.appendChild(readingHost);
  dom.body.appendChild(liveHost);
  dom.body.appendChild(sheetSpan);

  // Reading view and Live Preview leaves containing the released PDF spans.
  const readingLeaf = {
    view: {
      containerEl: readingHost,
      contentEl: readingHost,
      getMode: () => "preview",
      previewMode: {
        containerEl: readingHost,
        rerender(full) {
          rerenders.push(full);
          // Native renderer rebuilds the embed into a canvas.
          const canvas = document.createElement("canvas");
          canvas.className = "pdf-embed-canvas";
          pdfSpan.appendChild(canvas);
        },
      },
      editor: { refresh() { refreshes.push("unexpected"); } },
    },
  };
  const liveLeaf = {
    view: {
      containerEl: liveHost,
      contentEl: liveHost,
      getMode: () => "source",
      previewMode: { containerEl: liveHost, rerender() { rerenders.push("live-preview"); } },
      editor: {
        refresh() {
          refreshes.push("live");
          const canvas = document.createElement("canvas");
          canvas.className = "pdf-embed-canvas";
          livePdfSpan.appendChild(canvas);
        },
      },
    },
  };
  plugin.app.workspace = {
    trigger(name) {
      triggered.push(name);
    },
    getActiveFile: () => ({ path: "note.md" }),
    iterateAllLeaves(cb) {
      cb(readingLeaf);
      cb(liveLeaf);
    },
  };

  const controller = new EmbedController(plugin);
  controller.sweep(dom.body, "note.md");
  assert.equal(controller.activeCount, 3);
  const pdfRoot = pdfSpan.querySelector(".omni-embed");
  const liveRoot = livePdfSpan.querySelector(".omni-embed");
  const sheetRoot = sheetSpan.querySelector(".omni-embed");
  assert.ok(pdfRoot && liveRoot && sheetRoot);

  // Ownership is handed back to the native reader, so a later sweep must not
  // re-claim the PDF spans.
  plugin.settings.pdfOwned = false;
  controller.releaseKind("pdf");

  assert.equal(controller.activeCount, 1, "only the sheet embed remains");
  assert.equal(pdfRoot.parentNode, null, "PDF embed root removed");
  assert.equal(liveRoot.parentNode, null, "Live Preview PDF embed root removed");
  assert.equal(pdfSpan.classList.contains("omni-embed-done"), false);
  assert.equal(pdfSpan.classList.contains("is-loaded"), false);
  assert.equal(pdfSpan.dataset.omniEmbedState, undefined);
  assert.equal(sheetSpan.classList.contains("omni-embed-done"), true);
  assert.equal(sheetRoot.parentNode, sheetSpan, "non-PDF embed untouched");
  assert.ok(triggered.includes("layout-change"), "workspace told to rebuild native embeds");
  assert.deepEqual(rerenders, [true], "reading view rerendered through previewMode.rerender(true)");
  assert.deepEqual(refreshes, ["live"], "Live Preview refreshed through editor.refresh()");
  assert.ok(pdfSpan.querySelector("canvas.pdf-embed-canvas"), "native reading-view canvas rebuilt");
  assert.ok(livePdfSpan.querySelector("canvas.pdf-embed-canvas"), "native Live Preview canvas rebuilt");

  controller.sweep(dom.body, "note.md");
  assert.equal(controller.activeCount, 1, "released PDF spans stay with native reader");
  controller.dispose();
});
