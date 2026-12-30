import test from "node:test";
import assert from "node:assert/strict";
import { createRequire } from "node:module";
import { execFileSync } from "node:child_process";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { pathToFileURL } from "node:url";
import { installBrowserGlobals } from "./setup-globals.cjs";
import { installFakeDom } from "./fake-dom.cjs";

installBrowserGlobals();

// Track window listeners on globalThis (fake-dom aliases window = globalThis).
const __winListeners = new Map();
if (typeof globalThis.addEventListener !== "function" || !globalThis.__trackingWinListeners) {
  globalThis.__trackingWinListeners = true;
  globalThis.addEventListener = (type, cb) => {
    if (!__winListeners.has(type)) __winListeners.set(type, new Set());
    __winListeners.get(type).add(cb);
  };
  globalThis.removeEventListener = (type, cb) => {
    __winListeners.get(type)?.delete(cb);
  };
}

const require = createRequire(import.meta.url);
const obsidianStub = require("./obsidian-stub.cjs");
const { TFile } = obsidianStub;
const { makeFakeApp } = require("./fake-app.cjs");
const Module = require("node:module");
const origLoad = Module._load;
Module._load = function (request, ...rest) {
  if (request === "obsidian") return obsidianStub;
  if (request === "electron") return { shell: { openPath: async () => "" } };
  return origLoad.call(this, request, ...rest);
};

const { loadSource, root } = await import("./bundle.mjs");
const { normalizeSettings } = await loadSource("src/settings.ts");
const { EmbedController } = await loadSource("src/embed/controller.ts");
const { OmniCMapReaderFactory, buildPdfDocumentOptions } = await loadSource("src/pdf/cmaps.ts");
const { PptxSlideshow } = await loadSource(
  "vendor/office-suite/src/presentation/pptx/pptx-slideshow.ts",
);
const { PptxView } = await loadSource(
  "vendor/office-suite/src/presentation/pptx/pptx-view.ts",
);

// ---------------------------------------------------------------------------
// P1-02: migration snapshot survives second startup and user saves (idempotent)
// ---------------------------------------------------------------------------

test("P1-02 normalizeSettings is idempotent and never nests or drops legacySnapshot", () => {
  const legacy = {
    format: 1,
    routing: { handlers: { pdf: "native" } },
    anyViewer: { tableStripe: false, legacyOnly: "preserved" },
    officeSuite: { pdfAutoSave: false, pdfProfiles: [] },
    topLevelLegacyOnly: { nested: [1, 2, 3] },
  };
  const once = normalizeSettings(legacy);
  assert.deepEqual(once.legacySnapshot, legacy, "first normalization stores original snapshot");
  const twice = normalizeSettings(once);
  assert.deepEqual(twice.legacySnapshot, legacy, "second normalization keeps original snapshot");
  assert.equal(twice.legacySnapshot.legacySnapshot, undefined, "snapshot is never nested");
  assert.deepEqual(twice, once, "second normalization is structurally identical");
});

test("P1-02 two consecutive real plugin startups preserve legacy-only fields in snapshot", async () => {
  const HostPluginModule = require(path.join(root, "main.js"));
  const HostPlugin = HostPluginModule.default ?? HostPluginModule;
  const manifest = {
    id: "omni-office",
    name: "Omni Office",
    version: "1.0.0",
    minAppVersion: "1.13.0",
    description: "test",
    author: "test",
    dir: ".obsidian/plugins/omni-office",
    isDesktopOnly: true,
  };
  const legacy = {
    format: 1,
    routing: { handlers: { pdf: "native" } },
    anyViewer: { tableStripe: false, legacyOnly: "preserved" },
    officeSuite: { pdfAutoSave: false },
    topLevelLegacyOnly: { nested: [1, 2, 3] },
  };

  const app1 = makeFakeApp({ rootDir: root });
  app1.dataStore.set("omni-office", structuredClone(legacy));
  const host1 = new HostPlugin(app1, { ...manifest });
  await host1.onload();
  host1.unload();

  const persistedAfterFirst = structuredClone(app1.dataStore.get("omni-office"));
  assert.equal(persistedAfterFirst.format, 2);
  assert.deepEqual(persistedAfterFirst.legacySnapshot, legacy);

  // Second startup against the persisted data.json.
  const app2 = makeFakeApp({ rootDir: root });
  app2.dataStore.set("omni-office", structuredClone(persistedAfterFirst));
  const host2 = new HostPlugin(app2, { ...manifest });
  await host2.onload();
  assert.deepEqual(
    host2.settings.legacySnapshot,
    legacy,
    "legacy-only fields still in snapshot after second startup",
  );
  assert.deepEqual(host2.settings.legacySnapshot, persistedAfterFirst.legacySnapshot);
  assert.equal(
    app2.saveCalls.length,
    0,
    "second startup is idempotent and does not rewrite settings",
  );

  // An explicit later save still carries the snapshot on disk.
  await host2.saveSettings();
  assert.deepEqual(app2.dataStore.get("omni-office").legacySnapshot, legacy);
  host2.unload();
});

// ---------------------------------------------------------------------------
// P1-04: Style Settings YAML uses group name + item title fields
// ---------------------------------------------------------------------------

test("P1-04 Style Settings block parses with js-yaml/yaml and gives all 14 items a title", () => {
  const YAML = require("yaml");
  const css = fs.readFileSync(path.join(root, "styles.css"), "utf8");
  const start = css.indexOf("/* @settings");
  assert.ok(start >= 0, "@settings block exists in built styles.css");
  const end = css.indexOf("*/", start);
  const block = css.slice(start + "/* @settings".length, end);
  const doc = YAML.parse(block);
  assert.equal(doc.name, "Omni Office", "top-level group keeps name");
  assert.equal(doc.id, "omni-office");
  assert.ok(Array.isArray(doc.settings));
  assert.equal(doc.settings.length, 14);
  assert.doesNotMatch(css, /--omni-table-row-hover|--omni-ss-table-row-hover/);
  for (const item of doc.settings) {
    assert.ok(typeof item.title === "string" && item.title.length > 0, `${item.id} has title`);
    assert.equal(item.name, undefined, `${item.id} does not misuse group-level name`);
    assert.ok(item.type, `${item.id} has control type`);
    assert.ok(css.includes(`var(--${item.id}`), `${item.id} is consumed by CSS variables`);
  }
});

// ---------------------------------------------------------------------------
// P1-03: real Chromium computed style for preserve / theme / selection
// ---------------------------------------------------------------------------

test("P1-03 Chromium computed style keeps source font color in editor preserve mode and honors theme/selection", () => {
  const chromeCandidates = [
    process.env.CHROME_PATH,
    ...(process.env.PATH ?? "").split(path.delimiter).filter(Boolean).flatMap(dir =>
      ["google-chrome", "google-chrome-stable", "chromium", "chromium-browser"].map(name => path.join(dir, name))),
    "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
    "C:/Program Files/Google/Chrome/Application/chrome.exe",
    "C:/Program Files (x86)/Google/Chrome/Application/chrome.exe",
    "C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe",
    "C:/Program Files/Microsoft/Edge/Application/msedge.exe",
  ].filter(Boolean);
  const chrome = chromeCandidates.find((p) => fs.existsSync(p));
  assert.ok(chrome, "Set CHROME_PATH to the Chrome or Chromium executable for computed-style tests");

  const css = fs.readFileSync(path.join(root, "styles.css"), "utf8").replace(/<\/style/gi, "<\\/style");
  const html = `<!doctype html><html><head><meta charset="utf-8"><style>${css}</style></head>
<body class="theme-light">
<div id="preserve" data-omni-surface="" class="sheet-editor-root docx-editor-root">
  <table class="sheet-table omni-table"><tbody><tr>
    <td id="p-cell" class="sheet-cell" data-has-color="1" style="--omni-cell-color: rgb(255, 0, 0)">A</td>
    <td id="p-plain" class="sheet-cell">B</td>
    <td id="p-sel" class="sheet-cell sheet-cell-selected" data-has-color="1" style="--omni-cell-color: rgb(255, 0, 0)">C</td>
  </tr></tbody></table>
</div>
<div id="theme" data-omni-surface="" data-omni-cell-override="theme" class="sheet-editor-root docx-editor-root">
  <table class="sheet-table omni-table"><tbody><tr>
    <td id="t-cell" class="sheet-cell" data-has-color="1" style="--omni-cell-color: rgb(255, 0, 0)">A</td>
    <td id="t-plain" class="sheet-cell">B</td>
  </tr></tbody></table>
</div>
<div id="embed" data-omni-surface="" class="omni-embed" data-omni-embed-kind="sheet">
  <table class="sheet-table omni-table"><tbody><tr>
    <td id="e-cell" class="sheet-cell" data-has-color="1" style="--omni-cell-color: rgb(255, 0, 0)">A</td>
  </tr></tbody></table>
</div>
<pre id="out"></pre>
<script>
const colorOf = (id) => getComputedStyle(document.getElementById(id)).color;
const res = {
  preserveSource: colorOf("p-cell"),
  preservePlain: colorOf("p-plain"),
  preserveSelected: colorOf("p-sel"),
  themeSource: colorOf("t-cell"),
  themePlain: colorOf("t-plain"),
  embedSource: colorOf("e-cell"),
};
document.getElementById("out").textContent = btoa(JSON.stringify(res));
</script>
</body></html>`;
  const tmp = path.join(os.tmpdir(), `omni-cmap-css-${process.pid}-${Date.now()}.html`);
  fs.writeFileSync(tmp, html, "utf8");
  try {
    const dom = execFileSync(
      chrome,
      ["--headless=new", "--disable-gpu", "--no-sandbox", "--disable-dev-shm-usage", "--dump-dom", pathToFileURL(tmp).href],
      { encoding: "utf8", timeout: 45000, stdio: ["ignore", "pipe", "pipe"] },
    );
    const m = dom.match(/<pre id="out">([^<]+)<\/pre>/);
    assert.ok(m, "computed-style probe produced output");
    const res = JSON.parse(Buffer.from(m[1], "base64").toString("utf8"));
    assert.equal(res.preserveSource, "rgb(255, 0, 0)", "editor preserve mode keeps red source font");
    assert.equal(res.embedSource, "rgb(255, 0, 0)", "embed keeps red source font");
    assert.notEqual(res.preservePlain, "rgb(255, 0, 0)", "plain editor cell uses theme font");
    assert.equal(res.themeSource, res.themePlain, "theme override switches source font to theme color");
    assert.notEqual(res.themeSource, "rgb(255, 0, 0)");
    assert.equal(res.preserveSelected, "rgb(255, 0, 0)", "selected cell with source font keeps font color");
  } finally {
    try { fs.unlinkSync(tmp); } catch { /* ignore */ }
  }
});

// ---------------------------------------------------------------------------
// P1-05: CMap builtin-first, remote fallback for non-embedded, offline strict
// ---------------------------------------------------------------------------

test("P1-05 default CMap config fetches embedded Adobe-GB1-UCS2 with zero network requests", async () => {
  const defaults = normalizeSettings(null);
  assert.ok(defaults.pdfCmapUrl.length > 0, "default config has non-empty CDN URL");
  const options = buildPdfDocumentOptions(defaults.pdfCmapUrl);
  const factory = new options.CMapReaderFactory({
    baseUrl: options.cMapUrl,
    isCompressed: true,
  });
  const prevFetch = globalThis.fetch;
  let calls = 0;
  globalThis.fetch = async () => {
    calls++;
    throw new Error("unexpected network request for embedded CMap");
  };
  try {
    const result = await factory.fetch({ name: "Adobe-GB1-UCS2" });
    assert.equal(calls, 0, "built-in CMap served with zero fetch calls");
    assert.equal(result.cMapData.byteLength, 33974);
    assert.equal(result.isCompressed, true);
  } finally {
    globalThis.fetch = prevFetch;
  }
});

test("P1-05 non-embedded CMap tries remote when online and fails cleanly offline or on 503", async () => {
  const prevFetch = globalThis.fetch;
  try {
    // Online success for non-embedded table.
    let urls = [];
    globalThis.fetch = async (url) => {
      urls.push(String(url));
      return { ok: true, status: 200, arrayBuffer: async () => new Uint8Array([7, 6, 5]).buffer };
    };
    const online = new OmniCMapReaderFactory({
      baseUrl: "https://unpkg.com/pdfjs-dist@3.11.174/cmaps",
      isCompressed: true,
    });
    const remote = await online.fetch({ name: "Custom-Unbuilt-CMap" });
    assert.deepEqual(Array.from(remote.cMapData), [7, 6, 5]);
    assert.deepEqual(urls, [
      "https://unpkg.com/pdfjs-dist@3.11.174/cmaps/Custom-Unbuilt-CMap.bcmap",
    ]);

    // Remote HTTP 503 for non-embedded table: rejects with tagged CMapLoadError.
    globalThis.fetch = async () => ({ ok: false, status: 503, arrayBuffer: async () => new ArrayBuffer(0) });
    await assert.rejects(
      () => online.fetch({ name: "Custom-Unbuilt-CMap" }),
      (err) => err.cmapName === "Custom-Unbuilt-CMap" && /503/.test(err.message),
    );

    // Offline mode for non-embedded table: zero requests, tagged rejection.
    let offlineCalls = 0;
    globalThis.fetch = async () => {
      offlineCalls++;
      throw new Error("network should not be touched in offline mode");
    };
    const offline = new OmniCMapReaderFactory({ baseUrl: "off" });
    await assert.rejects(
      () => offline.fetch({ name: "Custom-Unbuilt-CMap" }),
      (err) => err.cmapName === "Custom-Unbuilt-CMap",
    );
    assert.equal(offlineCalls, 0);
  } finally {
    globalThis.fetch = prevFetch;
  }
});

// ---------------------------------------------------------------------------
// P2-02: PPTX slideshow stop/destroy release presentation, delegate and timers
// ---------------------------------------------------------------------------

function fakePresentation(label = "Deck A") {
  return {
    title: label,
    width: 960,
    height: 540,
    slides: [
      { index: 0, slideNumber: 1, elements: [], transition: { type: "fade", durationMs: 200 } },
      { index: 1, slideNumber: 2, elements: [], transition: { type: "fade", durationMs: 200 } },
    ],
  };
}

test("P2-02 PptxSlideshow.stop releases references, cancels transition timer and resets state", async () => {
  installFakeDom();
  window.innerWidth = 1280;
  window.innerHeight = 720;
  const slideshow = new PptxSlideshow();
  try {
    const presA = fakePresentation("A");
    let exitCalls = 0;
    slideshow.start(presA, 0, "fade", {
      onExit() { exitCalls++; },
      onSlideChanged() {},
    });
    assert.equal(slideshow.presentation, presA);
    assert.ok((__winListeners.get("keydown")?.size ?? 0) >= 1, "keydown listener attached");
    // Start a transition so transitionTimer and isTransitioning are active.
    slideshow.goToSlide(1);
    assert.equal(slideshow.isTransitioning, true);
    assert.ok(slideshow.transitionTimer, "transition timer scheduled");
    assert.ok(document.body.querySelector(".office-pptx-slideshow-overlay"), "overlay attached");

    slideshow.stop();
    assert.equal(slideshow.presentation, null);
    assert.equal(slideshow.delegate, null);
    assert.equal(slideshow.stageEl, null);
    assert.equal(slideshow.hudEl, null);
    assert.equal(slideshow.overlayEl, null);
    assert.equal(slideshow.timerInterval, null);
    assert.equal(slideshow.transitionTimer, null);
    assert.equal(slideshow.isTransitioning, false);
    assert.equal(__winListeners.get("keydown")?.size ?? 0, 0, "keydown listener removed");
    assert.equal(__winListeners.get("resize")?.size ?? 0, 0, "resize listener removed");
    assert.equal(exitCalls, 1, "user exit notifies delegate once");
    assert.equal(document.body.querySelector(".office-pptx-slideshow-overlay"), null);

    // Reuse after destroy() (view reused for another file) must work cleanly.
    slideshow.destroy();
    const presB = fakePresentation("B");
    let exitB = 0;
    slideshow.start(presB, 0, "fade", { onExit() { exitB++; }, onSlideChanged() {} });
    assert.equal(slideshow.presentation, presB, "start after destroy works on reused instance");
    slideshow.destroy();
    slideshow.destroy(); // idempotent teardown
    assert.equal(slideshow.presentation, null);
    assert.equal(exitB, 1, "destroy after stop/start fires exit at most once per run");
  } finally {
    slideshow.destroy();
  }
});

test("P2-02 PptxView cleanupSession destroys slideshow once and releases session references", async () => {
  installFakeDom();
  window.innerWidth = 1280;
  window.innerHeight = 720;
  const view = new PptxView({ app: {} });
  try {
    view.cleaned = false;
    view.pptxDoc = { getSlideCount: () => 2 };
    let stageDestroyed = 0;
    view.stage = { destroy() { stageDestroyed++; } };
    view.toolbar = { closeMenus() {} };
    view.dirty = false;

    const pres = fakePresentation("view-deck");
    view.slideshow.start(pres, 0, "auto", { onExit() {}, onSlideChanged() {} });
    assert.ok(document.body.querySelector(".office-pptx-slideshow-overlay"));

    await view.cleanupSession(true);
    await view.cleanupSession(true); // onClose after onUnloadFile is a no-op

    assert.equal(view.cleaned, true);
    assert.equal(view.pptxDoc, null);
    assert.equal(stageDestroyed, 1, "session cleanup is idempotent");
    assert.equal(view.slideshow.presentation, null, "no stale presentation retained");
    assert.equal(view.slideshow.delegate, null, "no stale delegate retained");
    assert.equal(view.slideshow.stageEl, null);
    assert.equal(document.body.querySelector(".office-pptx-slideshow-overlay"), null);
  } finally {
    view.slideshow.destroy();
  }
});

// ---------------------------------------------------------------------------
// P2-03: Live Preview native PDF readiness bounded wait with DOM event sequence
// ---------------------------------------------------------------------------

function makePdfPlugin(file) {
  const settings = normalizeSettings(null);
  return {
    settings,
    app: {
      metadataCache: { getFirstLinkpathDest: (lp) => (lp === "paper.pdf" ? file : null) },
      vault: {
        getFiles: () => [file],
        read: async () => "",
        readBinary: async () => new Uint8Array(0),
      },
      workspace: { getActiveFile: () => null },
    },
    registerMarkdownPostProcessor() {},
    saveSettings: async () => {},
    refreshAppearance() {},
  };
}

test("P2-03 Live Preview PDF candidate waits for native mount via DOM mutation without touching span", async () => {
  const dom = installFakeDom();
  const file = new TFile("docs/paper.pdf");
  file.stat = { size: 128 };
  const controller = new EmbedController(makePdfPlugin(file));
  const wrapper = document.createElement("div");
  wrapper.className = "cm-embed-block";
  const span = document.createElement("span");
  span.className = "internal-embed";
  span.setAttribute("src", "paper.pdf");
  wrapper.appendChild(span);
  dom.body.appendChild(wrapper);

  controller.sweep(dom.body, "note.md");
  assert.equal(controller.activeCount, 0, "not claimed synchronously before native mount settles");
  assert.equal(controller.pendingNativePdf.size, 1, "one bounded readiness wait registered");
  assert.equal(span.classList.contains("omni-embed-done"), false, "span classes untouched during wait");

  // Repeated sweeps while native is loading do not stack timers/observers.
  controller.sweep(dom.body, "note.md");
  assert.equal(controller.pendingNativePdf.size, 1);

  // Real DOM sequence: native PDF mount inserts its container into the span.
  const nativeBox = document.createElement("div");
  nativeBox.className = "pdf-embed";
  span.appendChild(nativeBox);
  span.classList.add("is-loaded");
  dom.MutationObserver.fire(span);
  await new Promise((r) => setTimeout(r, 5));

  assert.equal(controller.activeCount, 1, "claimed after native mount settled");
  assert.equal(controller.pendingNativePdf.size, 0, "wait observer/timer cleaned up");
  assert.equal(span.querySelectorAll(".pdf-embed").length, 0, "native box removed on single clean claim");
  assert.ok(span.querySelector(".omni-embed"), "our embed root mounted once");
  controller.dispose();
});

test("P2-03 bounded wait times out once and dispose/releaseKind cancel pending claims", async () => {
  const dom = installFakeDom();
  const file = new TFile("docs/paper.pdf");
  file.stat = { size: 128 };

  // Timeout path: native never mounts -> claim happens once after timeout.
  {
    const controller = new EmbedController(makePdfPlugin(file));
    controller.nativePdfReadyTimeoutMs = 25;
    const wrapper = document.createElement("div");
    wrapper.className = "cm-embed-block";
    const span = document.createElement("span");
    span.className = "internal-embed";
    span.setAttribute("src", "paper.pdf");
    wrapper.appendChild(span);
    dom.body.appendChild(wrapper);

    controller.sweep(wrapper, "note.md");
    assert.equal(controller.activeCount, 0);
    await new Promise((r) => setTimeout(r, 50));
    assert.equal(controller.activeCount, 1, "claimed once after bounded timeout");
    assert.equal(controller.pendingNativePdf.size, 0);
    controller.dispose();
  }

  // Dispose path: pending timer is cancelled on dispose.
  {
    const controller = new EmbedController(makePdfPlugin(file));
    controller.nativePdfReadyTimeoutMs = 25;
    const wrapper2 = document.createElement("div");
    wrapper2.className = "cm-embed-block";
    const span2 = document.createElement("span");
    span2.className = "internal-embed";
    span2.setAttribute("src", "paper.pdf");
    wrapper2.appendChild(span2);
    dom.body.appendChild(wrapper2);

    controller.sweep(wrapper2, "note.md");
    assert.equal(controller.pendingNativePdf.size, 1);
    controller.dispose();
    assert.equal(controller.pendingNativePdf.size, 0);
    await new Promise((r) => setTimeout(r, 50));
    assert.equal(controller.activeCount, 0, "disposed controller never claims from a timer");
  }
});

test('PPTX only exits fullscreen owned by the current slideshow', () => {
  installFakeDom();
  const slideshow = new PptxSlideshow();
  const previous = document.fullscreenElement;
  const exit = document.exitFullscreen;
  let exits = 0;
  try {
    document.fullscreenElement = document.body;
    document.exitFullscreen = async () => { exits++; };
    slideshow.start(fakePresentation(), 0, 'auto', { onExit() {}, onSlideChanged() {} });
    slideshow.stop();
    assert.equal(exits, 0);
    slideshow.start(fakePresentation(), 0, 'auto', { onExit() {}, onSlideChanged() {} });
    document.fullscreenElement = slideshow.overlayEl;
    slideshow.destroy();
    assert.equal(exits, 1);
  } finally {
    slideshow.destroy();
    document.fullscreenElement = previous;
    document.exitFullscreen = exit;
  }
});

test("DOCX and PPTX teardown retains unsaved models until binary recovery succeeds", async () => {
  installFakeDom();
  const { DocxView } = await loadSource("vendor/office-suite/src/presentation/docx/docx-view.ts");
  for (const ext of ["docx", "pptx"]) {
    const file = new TFile(`notes/work.${ext}`);
    const local = Uint8Array.of(1, 2, 3);
    const vault = {
      readBinary: async () => Uint8Array.of(7).buffer,
      createBinary: async () => { throw Error("disk full"); },
    };
    const leaf = { app: { vault } };
    const view = ext === "docx" ? new DocxView(leaf) : new PptxView(leaf);
    view.file = file;
    view.session.opened(file, Uint8Array.of(6).buffer);
    view.dirty = true;
    view.toolbar = { setSaveStatus() {}, updateSaveStatus() {}, closeMenus() {}, dispose() {} };
    if (ext === "docx") {
      view.sessionCleaned = false;
      view.docxDoc = { getSectPr: () => null, save: async () => local.buffer };
      view.editorView = { state: { doc: { forEach() {} } }, destroy() {} };
    } else {
      view.cleaned = false;
      view.pptxDoc = { save: async () => local };
    }
    await assert.rejects(view.cleanupSession(true), /disk full/);
    assert.ok(view[`${ext}Doc`]);
    assert.equal(view.dirty, true);
    const copies = [];
    vault.createBinary = async (path, bytes) => copies.push([path, new Uint8Array(bytes)]);
    await view.cleanupSession(true);
    assert.equal(copies.length, 1);
    assert.ok(copies[0][0].startsWith("notes/work.recovery-"));
    assert.deepEqual(copies[0][1], local);
    assert.equal(view[`${ext}Doc`], null);
  }
});

test("DOCX image resize releases popout listeners on blur and destruction", async () => {
  installFakeDom();
  const { DocxImageView } = await loadSource("vendor/office-suite/src/presentation/docx/docx-image-view.ts");
  const listeners = new Map();
  const win = {
    addEventListener(type, fn) { listeners.set(type, fn); },
    removeEventListener(type, fn) { if (listeners.get(type) === fn) listeners.delete(type); },
  };
  const image = Object.create(DocxImageView.prototype);
  image.img = document.createElement("img");
  image.img.ownerDocument.defaultView = win;
  image.node = { attrs: { naturalWidth: 200, naturalHeight: 100 } };
  image.showTooltip = () => {};
  const start = () => image.onHandleMouseDown({ preventDefault() {}, stopPropagation() {}, clientX: 42 }, "se");
  start();
  assert.equal(listeners.size, 3);
  listeners.get("blur")();
  assert.equal(listeners.size, 0);
  start();
  image.destroy();
  assert.equal(listeners.size, 0);
});
