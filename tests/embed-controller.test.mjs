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
const { EmbedController } = await loadSource("src/embed/controller.ts");
const { normalizeSettings } = await loadSource("src/settings.ts");

const flush = async (rounds = 4) => {
  for (let i = 0; i < rounds; i++) await new Promise((r) => setTimeout(r, 0));
};

function deferred() {
  let resolve;
  let reject;
  const promise = new Promise((res, rej) => {
    resolve = res;
    reject = rej;
  });
  return { promise, resolve, reject };
}

function makePlugin(files, { read, readBinary, settings: patch } = {}) {
  const settings = normalizeSettings(null);
  if (patch) {
    Object.assign(settings.embeds, patch.embeds ?? {});
    if (patch.appearance) Object.assign(settings.appearance, patch.appearance);
  }
  const byPath = new Map(files.map((f) => [f.path, f]));
  const postProcessors = [];
  const plugin = {
    settings,
    app: {
      metadataCache: {
        getFirstLinkpathDest: (linkpath) => byPath.get(linkpath) ?? null,
      },
      vault: {
        getFiles: () => files,
        read: async (file) => {
          if (read) return read(file);
          const entry = byPath.get(file.path);
          return entry?.text ?? "";
        },
        readBinary: async (file) => {
          if (readBinary) return readBinary(file);
          return new Uint8Array(0);
        },
      },
    },
    registerMarkdownPostProcessor: (cb) => {
      postProcessors.push(cb);
    },
    saveSettings: async () => {},
    refreshAppearance: () => {},
  };
  return { plugin, postProcessors };
}

function makeFile(path, text = "a\tb\n1\t2\n", size = 16) {
  const file = new TFile(path);
  file.stat = { size };
  file.text = text;
  return file;
}

function makeSpan(src, alt) {
  const span = document.createElement("span");
  span.className = "internal-embed";
  span.setAttribute("src", src);
  if (alt !== undefined) span.setAttribute("alt", alt);
  return span;
}

test("controller claims an Office embed lazily and renders a read-only tsv table", async () => {
  const dom = installFakeDom();
  const file = makeFile("docs/data.tsv", "Name\tScore\nAda\t99\nLinus\t95\n");
  const { plugin } = makePlugin([file]);
  const span = makeSpan("docs/data.tsv#A1:B2");
  dom.body.appendChild(span);

  const controller = new EmbedController(plugin);
  controller.register();
  assert.equal(controller.activeCount, 1);
  assert.equal(span.classList.contains("omni-embed-done"), true);

  const root = span.querySelector(".omni-embed");
  assert.ok(root, "embed root replaced Obsidian's default embed");
  assert.equal(root.dataset.omniSkin, "compact-flat");
  assert.equal(root.dataset.omniSurface, "embed");
  assert.equal(root.dataset.omniTableStyle, "spreadsheet");
  assert.equal(root.querySelector(".omni-embed-header"), null);
  assert.ok(root.dataset.omniFragment.includes("A1:B2"));
  assert.ok(root.querySelector(".omni-embed-loading"), "shows loading before intersection");
  assert.equal(root.querySelector("table"), null, "no table rendered before intersecting");

  dom.IntersectionObserver.intersectAll();
  await flush();

  assert.equal(root.dataset.omniState, "ready");
  const table = root.querySelector("table");
  assert.ok(table, "table rendered after intersection");
  assert.equal(table.querySelector("th"), null);
  assert.equal(root.querySelector(".omni-embed-sheet-tabs"), null);
  assert.equal(root.querySelector(".omni-sheet-capsule").parentNode, root);
  assert.equal(root.querySelectorAll(".omni-sheet-button").length, 3);
  assert.equal(root.querySelector(".sheet-toolbar"), null);
  assert.equal(root.querySelector(".sheet-formula-bar"), null);
  assert.equal(table.classList.contains("omni-table"), true);
  const cells = root.querySelectorAll("td.sheet-cell");
  assert.equal(cells.length, 4, "A1:B2 window renders 2x2 cells");
  assert.equal(cells[0].textContent, "Name");
  assert.equal(cells[3].textContent, "99");
  assert.equal(root.querySelector(".omni-embed-loading"), null);

  controller.dispose();
});

test("card background and frame clicks stay local until the embed is released", async () => {
  const dom = installFakeDom();
  const { plugin } = makePlugin([makeFile("data.tsv")]);
  const span = makeSpan("data.tsv");
  dom.body.appendChild(span);
  const controller = new EmbedController(plugin);
  controller.register();
  const root = span.querySelector(".omni-embed");
  const stage = root.querySelector(".omni-embed-stage");
  const stopped = [];
  const click = target => ({
    target,
    stopPropagation: () => stopped.push(target),
    stopImmediatePropagation: () => stopped.push(target),
  });
  span.dispatch("click", click(span));
  root.dispatch("click", click(root));
  dom.IntersectionObserver.intersectAll();
  await flush();
  span.dispatch("click", click(root.querySelector("button")));
  root.dispatch("click", click(stage));
  assert.deepEqual(stopped, [span, root, stage]);
  controller.dispose();
  span.dispatch("click", click(span));
  root.dispatch("click", click(root));
  assert.equal(stopped.length, 3);
});

test("degraded embeds render an info card (disabled format / oversized file) without rendering", async () => {
  const dom = installFakeDom();
  const file = makeFile("data.tsv", "a\tb\n", 10);

  // Disabled in settings.
  {
    const { plugin } = makePlugin([file], { settings: { embeds: { enableSheet: false } } });
    const span = makeSpan("data.tsv");
    dom.body.appendChild(span);
    const controller = new EmbedController(plugin);
    controller.sweep(dom.body, "note.md");
    const root = span.querySelector(".omni-embed");
    assert.ok(root);
    assert.equal(root.dataset.omniState, "degraded");
    const card = root.querySelector(".omni-embed-card");
    assert.ok(card, "degraded embed shows the Office card");
    assert.ok(card.querySelector(".omni-embed-card-message").textContent.includes(".tsv"));
    assert.equal(root.querySelector(".omni-embed-stage"), null);
    controller.dispose();
    span.remove();
  }

  // Oversized file.
  {
    const big = makeFile("big.tsv", "a\tb\n", 21 * 1024 * 1024);
    const { plugin } = makePlugin([big]);
    const span = makeSpan("big.tsv");
    dom.body.appendChild(span);
    const controller = new EmbedController(plugin);
    controller.sweep(dom.body, "note.md");
    const card = span.querySelector(".omni-embed-card");
    assert.ok(card);
    assert.ok(card.querySelector(".omni-embed-card-message").textContent.length > 0);
    controller.dispose();
    span.remove();
  }

  // Unknown / non-Office embeds are left alone; unresolved Office links stay
  // claimable (pending) so a later metadata/vault event can retry them.
  {
    const { plugin } = makePlugin([file]);
    const noteSpan = makeSpan("other.md");
    const missing = makeSpan("missing.tsv");
    dom.body.appendChild(noteSpan);
    dom.body.appendChild(missing);
    const controller = new EmbedController(plugin);
    controller.sweep(dom.body, "note.md");
    assert.equal(controller.activeCount, 0);
    assert.equal(noteSpan.classList.contains("omni-embed-done"), false);
    assert.equal(missing.classList.contains("omni-embed-done"), false);
    assert.equal(missing.dataset.omniEmbedPending, "1");
    assert.equal(missing.classList.contains("omni-embed-skip"), false);
    controller.dispose();
  }
});

test("header can be hidden and size aliases are applied to the embed root", async () => {
  installFakeDom();
  const file = makeFile("data.tsv");
  const { plugin } = makePlugin([file], { settings: { embeds: { showHeader: false } } });
  const span = makeSpan("data.tsv", "320x180");
  document.body.appendChild(span);
  const controller = new EmbedController(plugin);
  controller.sweep(document.body, "note.md");
  const root = span.querySelector(".omni-embed");
  assert.equal(root.querySelector(".omni-embed-header"), null);
  assert.equal(root.style.width, "320px");
  assert.equal(root.style.height, "180px");
  controller.dispose();
});

test("render queue respects concurrency limit (2) and is lazy per viewport", async () => {
  const dom = installFakeDom();
  const files = ["a.tsv", "b.tsv", "c.tsv"].map((name) => makeFile(name, "x\ty\n1\t2\n"));
  const pending = new Map();
  const starts = [];
  const { plugin } = makePlugin(files, {
    read: (file) => {
      starts.push(file.path);
      const d = deferred();
      pending.set(file.path, d);
      return d.promise;
    },
  });
  for (const name of ["a.tsv", "b.tsv", "c.tsv"]) {
    dom.body.appendChild(makeSpan(name));
  }

  const controller = new EmbedController(plugin);
  controller.register();
  assert.equal(controller.activeCount, 3);
  assert.deepEqual(starts, [], "nothing starts before intersection");

  dom.IntersectionObserver.intersectAll();
  await flush();
  assert.deepEqual(starts.slice(0, 2).sort(), ["a.tsv", "b.tsv"]);
  assert.equal(starts.length, 2, "only two renders run concurrently");

  pending.get("a.tsv").resolve("x\ty\n1\t2\n");
  await flush();
  assert.equal(starts.length, 3, "queued render starts after a slot frees up");
  assert.ok(starts.includes("c.tsv"));

  pending.get("b.tsv").resolve("x\ty\n1\t2\n");
  pending.get("c.tsv").resolve("x\ty\n1\t2\n");
  await flush();
  for (const span of dom.body.querySelectorAll(".internal-embed")) {
    assert.equal(span.querySelector(".omni-embed").dataset.omniState, "ready");
  }
  controller.dispose();
});

test("dispose invalidates stale renders, runs disposers and cleans the span", async () => {
  const dom = installFakeDom();
  const file = makeFile("data.tsv", "Name\tScore\nAda\t99\n");
  const gate = deferred();
  const { plugin } = makePlugin([file], { read: () => gate.promise });
  const span = makeSpan("data.tsv");
  dom.body.appendChild(span);

  const controller = new EmbedController(plugin);
  controller.register();
  const root = span.querySelector(".omni-embed");
  dom.IntersectionObserver.intersectAll();
  await flush();

  controller.dispose();
  assert.equal(controller.activeCount, 0);
  assert.equal(root.parentNode, null, "embed root removed from span");
  assert.equal(span.classList.contains("omni-embed-done"), false, "span released for reload");

  // Late resolution must not write into the disposed embed (stale token).
  gate.resolve("Name\tScore\nAda\t99\n");
  await flush();
  assert.equal(root.querySelector("table"), null, "stale render never wrote DOM");
  assert.equal(root.dataset.omniState, "loading");
});

test("disconnected nodes are disposed on the next sweep", async () => {
  const dom = installFakeDom();
  const file = makeFile("data.tsv");
  const { plugin } = makePlugin([file]);
  const span = makeSpan("data.tsv");
  dom.body.appendChild(span);
  const controller = new EmbedController(plugin);
  controller.register();
  assert.equal(controller.activeCount, 1);

  span.remove();
  controller.sweep(dom.body, "note.md");
  assert.equal(controller.activeCount, 0);
  controller.dispose();
});

test("per-span guard re-attaches twice then circuit-breaks with a single notice", async () => {
  const dom = installFakeDom();
  const file = makeFile("data.tsv");
  const { plugin } = makePlugin([file]);
  const span = makeSpan("data.tsv");
  dom.body.appendChild(span);
  globalThis.__notices.length = 0;

  const controller = new EmbedController(plugin);
  controller.register();
  const root = span.querySelector(".omni-embed");
  assert.ok(root);

  const rewrite = () => {
    span.replaceChildren(document.createElement("div"));
    dom.MutationObserver.fire(span);
  };

  rewrite();
  assert.equal(root.parentNode, span, "first takeover re-attaches root");
  rewrite();
  assert.equal(root.parentNode, span, "second takeover re-attaches root");
  rewrite();

  assert.equal(root.parentNode, null, "third rewrite trips the circuit breaker");
  assert.equal(span.classList.contains("omni-embed-skip"), true);
  assert.equal(controller.activeCount, 0);
  assert.equal(globalThis.__notices.length, 1, "conflict notice shown exactly once");
  controller.dispose();
});

test("post-processor sweep resolves basename links and sheet fragments; appearance refreshes", async () => {
  const dom = installFakeDom();
  const file = makeFile("notes/sub/budget.tsv", "item\tqty\npen\t3\nbook\t2\n");
  const { plugin, postProcessors } = makePlugin([file]);
  const container = document.createElement("div");
  const span = makeSpan("budget.tsv#A1:B1");
  container.appendChild(span);
  dom.body.appendChild(container);

  const controller = new EmbedController(plugin);
  controller.register();
  assert.equal(postProcessors.length, 1);
  postProcessors[0](container, { sourcePath: "projects/plan.md" });
  assert.equal(controller.activeCount, 1);
  const root = span.querySelector(".omni-embed");
  dom.IntersectionObserver.intersectAll();
  await flush();
  const cells = root.querySelectorAll("td.sheet-cell");
  assert.equal(cells.length, 2, "fragment A1:B1 limits the window to one row");
  assert.equal(cells[0].textContent, "item");
  assert.equal(cells[1].textContent, "qty");

  // Appearance refresh re-applies attributes from the current settings.
  plugin.settings.appearance.embedSkin = "obsidian-native";
  controller.refreshAppearance();
  assert.equal(root.dataset.omniSkin, "obsidian-native");
  controller.dispose();
});

test("sheet window caps huge tables with a truncation note", async () => {
  const dom = installFakeDom();
  const rows = Array.from({ length: 12 }, (_, i) => `${i + 1}\tx`).join("\n");
  const file = makeFile("big.tsv", `h1\th2\n${rows}\n`);
  const { plugin } = makePlugin([file], { settings: { embeds: { maxRows: 4, maxCols: 1 } } });
  const span = makeSpan("big.tsv");
  dom.body.appendChild(span);
  const controller = new EmbedController(plugin);
  controller.register();
  dom.IntersectionObserver.intersectAll();
  await flush();
  const root = span.querySelector(".omni-embed");
  assert.equal(root.querySelectorAll("td.sheet-cell").length, 4);
  const note = root.querySelector(".omni-embed-note");
  assert.ok(note, "truncation note shown");
  assert.equal(note.querySelector("button"), null);
  assert.ok(root.querySelector(".omni-sheet-open"));
  controller.dispose();
});

test("disabled PDF preview leaves Obsidian's native PDF embed untouched", () => {
  const dom = installFakeDom();
  const file = makeFile("doc.pdf");
  const { plugin } = makePlugin([file], { settings: { embeds: { enablePdf: false } } });
  const span = makeSpan("doc.pdf");
  const native = document.createElement("div");
  native.className = "pdf-embed";
  span.appendChild(native);
  dom.body.appendChild(span);

  const controller = new EmbedController(plugin);
  controller.sweep(dom.body, "note.md");
  assert.equal(controller.activeCount, 0);
  assert.equal(span.classList.contains("omni-embed-done"), false);
  assert.equal(span.classList.contains("omni-embed-skip"), false);
  assert.equal(span.firstChild, native, "native PDF embed child is preserved");
  assert.equal(span.querySelector(".omni-embed"), null);
  controller.dispose();
});

test("pathless Live Preview sweep falls back to the active file for link resolution", () => {
  const dom = installFakeDom();
  const file = makeFile("notes/pic-data.tsv", "a\tb\n1\t2\n");
  const { plugin } = makePlugin([file]);
  let seenSource = null;
  plugin.app.metadataCache.getFirstLinkpathDest = (_linkpath, sourcePath) => {
    seenSource = sourcePath;
    return file;
  };
  plugin.app.workspace = { getActiveFile: () => ({ path: "notes/current.md" }) };
  const span = makeSpan("pic-data.tsv");
  dom.body.appendChild(span);

  const controller = new EmbedController(plugin);
  controller.register();
  assert.equal(seenSource, "notes/current.md");
  assert.equal(controller.activeCount, 1);
  controller.dispose();
});

test("CMap factory normalizes base URLs and reports lazy fetch failures", async () => {
  const { buildPdfDocumentOptions, OmniCMapReaderFactory } = await loadSource("src/pdf/cmaps.ts");
  const urls = [];
  const prevFetch = globalThis.fetch;
  try {
    globalThis.fetch = async (url) => {
      urls.push(url);
      return { ok: true, status: 200, arrayBuffer: async () => new Uint8Array([1, 2, 3]).buffer };
    };
    const factory = new OmniCMapReaderFactory({
      baseUrl: "https://example.test/cmaps",
      isCompressed: true,
    });
    // Embedded tables hit locally first with zero network requests.
    const embedded = await factory.fetch({ name: "UniGB-UTF16-H" });
    assert.ok(embedded.cMapData.byteLength > 100);
    assert.equal(urls.length, 0, "embedded CMap served locally with zero fetches");

    // Only non-embedded tables fall back to the configured remote URL.
    const ok = await factory.fetch({ name: "Custom-Remote-CMap" });
    assert.equal(ok.cMapData.length, 3);
    assert.equal(urls[0], "https://example.test/cmaps/Custom-Remote-CMap.bcmap");

    const reasons = [];
    const options = buildPdfDocumentOptions("https://example.test/cmaps", (reason) =>
      reasons.push(reason),
    );
    const Factory = options.CMapReaderFactory;
    globalThis.fetch = async () => ({ ok: false, status: 404 });
    const hooked = new Factory({ baseUrl: options.cMapUrl, isCompressed: true });
    await assert.rejects(() => hooked.fetch({ name: "Missing-CMap" }));
    assert.equal(reasons.length, 1);
    assert.ok(reasons[0].includes("Missing-CMap"));
  } finally {
    globalThis.fetch = prevFetch;
  }
});

test("pdf embed destroys an in-flight loading task as soon as it is disposed", async () => {
  installFakeDom();
  const { renderPdfEmbed } = await loadSource("src/embed/renderers/pdf.ts");
  const gate = deferred();
  let destroyed = 0;
  const task = {
    promise: gate.promise,
    destroy() {
      destroyed++;
      gate.reject(new Error("destroyed"));
      return Promise.resolve();
    },
  };
  const previousLib = globalThis.pdfjsLib;
  globalThis.pdfjsLib = { getDocument: () => task };
  const disposers = [];
  const stage = document.createElement("div");
  const ctx = {
    file: { path: "paper.pdf" },
    fragment: undefined,
    stage,
    root: stage,
    isStale: () => false,
    registerDispose: (cb) => disposers.push(cb),
    plugin: {
      app: { vault: { readBinary: async () => new Uint8Array([1, 2, 3]).buffer } },
      settings: { pdfCmapUrl: "off" },
      onPdfCmapFallback() {},
    },
  };
  try {
    const pending = renderPdfEmbed(ctx);
    await flush(6);
    assert.equal(disposers.length, 1, "disposer is registered before the loading task resolves");
    assert.equal(destroyed, 0, "task still in flight");
    for (const dispose of disposers) dispose();
    assert.equal(destroyed, 1, "closing the embed destroys the unfinished task immediately");
    await pending;
    for (const dispose of disposers) dispose();
    assert.equal(destroyed, 1, "destroy stays idempotent");
  } finally {
    globalThis.pdfjsLib = previousLib;
  }
});

test("closed popout windows are pruned from the document observers", async () => {
  const dom = installFakeDom();
  const { FakeElement } = require("./fake-dom.cjs");
  const popoutDoc = {
    defaultView: { closed: false, MutationObserver: dom.MutationObserver },
    createElement(tag) {
      return new FakeElement(tag, popoutDoc);
    },
  };
  popoutDoc.body = new FakeElement("body", popoutDoc);
  popoutDoc.documentElement = popoutDoc.body;

  const file = makeFile("docs/data.tsv", "a\tb\n1\t2\n");
  const { plugin } = makePlugin([file]);
  const controller = new EmbedController(plugin);
  controller.register();

  const span = popoutDoc.createElement("span");
  span.className = "internal-embed";
  span.setAttribute("src", "docs/data.tsv");
  popoutDoc.body.appendChild(span);
  controller.sweep(popoutDoc.body, "note.md");

  assert.equal(controller.activeCount, 1, "popout embed claimed");
  assert.equal(controller.observers.has(popoutDoc), true, "popout document observed");
  const observer = controller.observers.get(popoutDoc);

  // Closing the popout window must disconnect and drop its observer.
  popoutDoc.defaultView.closed = true;
  controller.runSweep();
  assert.equal(observer.disconnected, true, "closed popout observer disconnected");
  assert.equal(controller.observers.has(popoutDoc), false, "closed popout removed from observers");

  // A sweep touching the closed window must not recreate its observer.
  controller.sweep(popoutDoc.body, "note.md");
  assert.equal(controller.observers.has(popoutDoc), false, "closed document is not re-observed");
  controller.dispose();
});

test("remount reclaims the same span and modify events refresh only the affected file", async () => {
  const dom = installFakeDom();
  const file = makeFile("first.tsv", "before\t1");
  const { plugin } = makePlugin([file, makeFile("second.tsv")]);
  const callbacks = new Map();
  plugin.app.vault.on = (event, callback) => { callbacks.set(event, callback); return { event }; };
  plugin.app.vault.offref = ref => callbacks.delete(ref.event);
  const first = makeSpan("first.tsv");
  const second = makeSpan("second.tsv");
  dom.body.appendChild(first);
  dom.body.appendChild(second);
  const controller = new EmbedController(plugin);
  controller.register();
  first.remove();
  controller.sweep(dom.body);
  dom.body.appendChild(first);
  controller.sweep(dom.body);
  assert.equal(controller.activeCount, 2);
  const other = second.querySelector(".omni-embed");
  dom.IntersectionObserver.intersectAll();
  await flush();
  assert.equal(first.querySelector("td").textContent, "before");
  file.text = "after\t1";
  callbacks.get("modify")(file);
  callbacks.get("modify")(file);
  await new Promise(resolve => setTimeout(resolve, 160));
  dom.IntersectionObserver.intersectAll();
  await flush();
  assert.equal(first.querySelector("td").textContent, "after");
  assert.equal(second.querySelector(".omni-embed"), other);
  controller.dispose();
  assert.equal(callbacks.size, 0);
});

test("PDF preference alone cannot claim a foreign-owned embed", () => {
  const dom = installFakeDom();
  const { plugin } = makePlugin([makeFile("paper.pdf")]);
  plugin.settings.pdfOwned = true;
  plugin.ownsPdf = () => false;
  dom.body.appendChild(makeSpan("paper.pdf"));
  const controller = new EmbedController(plugin);
  controller.register();
  assert.equal(controller.activeCount, 0);
  controller.dispose();
});

test("delete and rename release all old-path embeds and create or late link edits reclaim once", async () => {
  const dom = installFakeDom();
  const files = [makeFile("old.tsv"), makeFile("other.tsv")];
  const { plugin } = makePlugin(files);
  const callbacks = new Map();
  const vault = plugin.app.vault;
  vault.on = (name, fn) => { callbacks.set(name, fn); return { name }; };
  vault.offref = ref => callbacks.delete(ref.name);
  vault.getAbstractFileByPath = path => files.find(file => file.path === path) ?? null;
  const spans = [makeSpan("old.tsv"), makeSpan("old.tsv#A1")];
  const other = makeSpan("other.tsv");
  for (const span of [...spans, other]) dom.body.appendChild(span);
  const controller = new EmbedController(plugin);
  controller.register();
  const otherRoot = other.querySelector(".omni-embed");
  let sweeps = 0;
  const run = controller.runSweep.bind(controller);
  controller.runSweep = () => { sweeps++; run(); };
  const wait = () => new Promise(resolve => setTimeout(resolve, 160));
  function checkReleased() {
    assert.equal(controller.activeCount, 1);
    for (const span of spans) {
      assert.equal(span.classList.contains("omni-embed-done"), false);
      assert.equal(span.querySelector(".omni-embed"), null);
      dom.MutationObserver.fire(span);
      controller.onMutations([{ type: "childList", target: span, removedNodes: [otherRoot] }]);
    }
  }
  try {
    assert.equal(controller.activeCount, 3);
    callbacks.get("modify")(files[0]);
    files.shift();
    callbacks.get("delete")(makeFile("old.tsv"));
    checkReleased();
    await wait();
    assert.equal(controller.activeCount, 1);
    plugin.app.metadataCache.getFirstLinkpathDest = vault.getAbstractFileByPath;
    const next = makeFile("old.tsv");
    files.push(next);
    callbacks.get("create")(next);
    await wait();
    assert.equal(controller.activeCount, 3);
    Object.assign(next, makeFile("new.tsv"));
    callbacks.get("rename")(next, "old.tsv");
    checkReleased();
    await wait();
    assert.equal(controller.activeCount, 1);
    spans[0].setAttribute("src", "new.tsv");
    controller.onMutations([{ type: "attributes", target: spans[0], attributeName: "src" }]);
    await wait();
    await wait();
    assert.equal(controller.activeCount, 2);
    assert.equal(spans[0].classList.contains("omni-embed-done"), true);
    assert.equal(other.querySelector(".omni-embed"), otherRoot);
    assert.equal(sweeps, 4);
    assert.equal(controller.sweepTimer, null);
  } finally { controller.dispose(); }
  assert.equal(callbacks.size, 0);
});


test("global hover bars update existing previews in place and apply to new cards", () => {
  const dom = installFakeDom();
  for (const hoverBars of [undefined, false, "true", 1, true]) {
    assert.equal(normalizeSettings({ format: 2, embeds: { hoverBars } }).embeds.hoverBars, hoverBars === true);
  }
  const files = ["a.docx", "b.pptx", "c.pdf", "d.xlsx", "e.csv", "f.tsv"].map(name => makeFile(name));
  const { plugin } = makePlugin(files);
  plugin.settings.pdfOwned = true;
  const controller = new EmbedController(plugin);
  const spans = files.map(file => makeSpan(file.path));
  dom.body.appendChild(spans[0]);
  controller.sweep(dom.body, "note.md");
  const first = spans[0].querySelector(".omni-embed");
  const hover = root => root.classList.contains("omni-sheet-hover-bars");
  assert.equal(hover(first), false);
  plugin.settings.embeds.hoverBars = true;
  controller.refreshHoverBars();
  assert.equal(hover(first), true);
  for (const span of spans.slice(1)) dom.body.appendChild(span);
  controller.sweep(dom.body, "note.md");
  const roots = spans.map(span => span.querySelector(".omni-embed"));
  assert.ok(roots.every(hover));
  first.classList.remove("omni-sheet-hover-bars");
  controller.refreshAppearance();
  assert.equal(hover(first), false);
  assert.ok(roots.slice(1).every(hover));
  plugin.settings.embeds.hoverBars = false;
  controller.refreshHoverBars();
  assert.ok(roots.every((root, i) => !hover(root) && spans[i].firstChild === root));
  controller.dispose();
});

test("sheet preview defaults, settings validation and modifier overrides", async () => {
  const { sheetOpenDestination } = await loadSource("src/embed/renderers/sheet.ts");
  for (const embeds of [{}, { openMode: "unknown", tableFitMode: 1 }]) {
    const normalized = normalizeSettings({ format: 2, embeds }).embeds;
    assert.equal(normalized.tableFitMode, "fit");
    assert.equal(normalized.openMode, "tab");
  }
  for (const openMode of ["current", "tab", "split"]) {
    const settings = normalizeSettings({ format: 2, embeds: { openMode, tableFitMode: "original" } }).embeds;
    assert.equal(settings.tableFitMode, "original");
    assert.equal(sheetOpenDestination(settings.openMode), openMode);
    assert.equal(sheetOpenDestination(openMode, { metaKey: true }), openMode === "current" ? "tab" : "split");
    assert.equal(sheetOpenDestination(openMode, { ctrlKey: true, altKey: true }), "split");
    assert.equal(sheetOpenDestination(openMode, { button: 1, metaKey: true, altKey: true }), "tab");
  }
});
