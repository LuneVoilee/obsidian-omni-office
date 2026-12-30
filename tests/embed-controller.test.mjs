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
  assert.equal(root.querySelector(".omni-embed-header-title").textContent, "data.tsv");
  assert.ok(root.querySelector(".omni-embed-badge").textContent.includes("A1:B2"));
  assert.ok(root.querySelector(".omni-embed-loading"), "shows loading before intersection");
  assert.equal(root.querySelector("table"), null, "no table rendered before intersecting");

  dom.IntersectionObserver.intersectAll();
  await flush();

  assert.equal(root.dataset.omniState, "ready");
  const table = root.querySelector("table");
  assert.ok(table, "table rendered after intersection");
  assert.equal(table.classList.contains("omni-table"), true);
  const cells = root.querySelectorAll("td.sheet-cell");
  assert.equal(cells.length, 4, "A1:B2 window renders 2x2 cells");
  assert.equal(cells[0].textContent, "Name");
  assert.equal(cells[3].textContent, "99");
  assert.equal(root.querySelector(".omni-embed-loading"), null);

  controller.dispose();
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
  }

  // Unknown / non-Office embeds and unresolved files are left alone.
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
    assert.equal(missing.classList.contains("omni-embed-skip"), true);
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
  assert.ok(note.querySelector(".omni-embed-note-btn"));
  controller.dispose();
});
