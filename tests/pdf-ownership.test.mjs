import test from "node:test";
import assert from "node:assert/strict";
import { createRequire } from "node:module";
import { installBrowserGlobals } from "./setup-globals.cjs";

installBrowserGlobals();

const require = createRequire(import.meta.url);
const obsidianStub = require("./obsidian-stub.cjs");
const Module = require("node:module");
const origLoad = Module._load;
Module._load = function (request, ...rest) {
  if (request === "obsidian") return obsidianStub;
  if (request === "electron") return { shell: { openPath: async () => "" } };
  return origLoad.call(this, request, ...rest);
};

const { loadSource } = await import("./bundle.mjs");
const cmaps = await loadSource("src/pdf/cmaps.ts");
const { ExtensionOwnership } = await loadSource("src/core/extensions.ts");

// ---------------------------------------------------------------------------
// PDF CMap: offline-friendly options and pdf.js 3.x / 5.x compatible results
// ---------------------------------------------------------------------------

test("normalizeCMapUrl treats empty/off/none as offline and ensures a trailing slash", () => {
  const { normalizeCMapUrl } = cmaps;
  for (const offline of [undefined, null, "", "   ", "off", "OFF", "none", " false "]) {
    assert.equal(normalizeCMapUrl(offline), null, `${String(offline)} means offline`);
  }
  assert.equal(normalizeCMapUrl("https://example.test/cmaps"), "https://example.test/cmaps/");
  assert.equal(normalizeCMapUrl(" https://example.test/cmaps/ "), "https://example.test/cmaps/");
  assert.equal(normalizeCMapUrl("file:///tmp/cmaps"), "file:///tmp/cmaps/");
});

test("buildPdfDocumentOptions omits cMapUrl for offline settings and exposes a factory", () => {
  const { buildPdfDocumentOptions, DEFAULT_PDF_CMAP_URL } = cmaps;

  const defaulted = buildPdfDocumentOptions();
  assert.equal(defaulted.cMapPacked, true);
  assert.equal(defaulted.cMapUrl, DEFAULT_PDF_CMAP_URL);
  assert.equal(typeof defaulted.CMapReaderFactory, "function");

  for (const offline of ["", "   ", "off", "none"]) {
    const opts = buildPdfDocumentOptions(offline);
    assert.equal("cMapUrl" in opts, false, `no cMapUrl key for "${offline}"`);
    assert.equal(opts.cMapPacked, true);
    assert.equal(typeof opts.CMapReaderFactory, "function");
  }

  const custom = buildPdfDocumentOptions("https://cdn.example.test/cmaps");
  assert.equal(custom.cMapUrl, "https://cdn.example.test/cmaps/");
});

test("offline CMap factory serves embedded tables without network and reports pdf.js-compatible fields", async () => {
  const { OmniCMapReaderFactory, CMAP_COMPRESSION_BINARY } = cmaps;
  const previousFetch = globalThis.fetch;
  let fetchCalls = 0;
  globalThis.fetch = async () => {
    fetchCalls++;
    throw new Error("offline mode must not fetch");
  };
  try {
    const factory = new OmniCMapReaderFactory({ baseUrl: "off" });
    const result = await factory.fetch({ name: "UniGB-UCS2-H.bcmap" });
    assert.ok(result.cMapData instanceof Uint8Array);
    assert.ok(result.cMapData.length > 0, "embedded table decoded");
    assert.equal(result.compressionType, CMAP_COMPRESSION_BINARY, "pdf.js 3.x field");
    assert.equal(result.isCompressed, true, "pdf.js 5.x field");
    assert.equal(fetchCalls, 0, "offline factory never touches the network");

    await assert.rejects(
      () => factory.fetch({ name: "Not-A-Real-CMap" }),
      (err) => err.cmapName === "Not-A-Real-CMap" && /offline/i.test(err.message),
    );
    assert.equal(fetchCalls, 0, "missing embedded table stays offline too");
  } finally {
    globalThis.fetch = previousFetch;
  }
});

test("CMap factory maps compressionType to isCompressed for remote lookups", async () => {
  const { OmniCMapReaderFactory } = cmaps;
  const previousFetch = globalThis.fetch;
  const urls = [];
  globalThis.fetch = async (url) => {
    urls.push(url);
    if (url.includes("404")) return { ok: false, status: 404 };
    return { ok: true, status: 200, arrayBuffer: async () => new Uint8Array([9, 8, 7]).buffer };
  };
  try {
    // pdf.js 3.x passes `compressionType`; 0 means uncompressed `.cmap` files.
    // Non-embedded encodings use the remote fallback URL.
    const plain = new OmniCMapReaderFactory({
      baseUrl: "https://example.test/cmaps",
      compressionType: 0,
    });
    const plainResult = await plain.fetch({ name: "Custom-Plain-Table" });
    assert.equal(urls[0], "https://example.test/cmaps/Custom-Plain-Table");
    assert.equal(plainResult.compressionType, 0);
    assert.equal(plainResult.isCompressed, false);

    // pdf.js 5.x passes `isCompressed`.
    const packed = new OmniCMapReaderFactory({
      baseUrl: "https://example.test/cmaps",
      isCompressed: true,
    });
    const packedResult = await packed.fetch({ name: "Custom-Table" });
    assert.equal(urls[1], "https://example.test/cmaps/Custom-Table.bcmap");
    assert.equal(packedResult.compressionType, 1);
    assert.equal(packedResult.isCompressed, true);

    // Embedded tables are served first with zero remote requests.
    const embedded = await packed.fetch({ name: "UniGB-UCS2-H" });
    assert.ok(embedded.cMapData.byteLength > 100);
    assert.equal(urls.length, 2, "embedded table must not trigger a network request");

    // Missing embedded table and failed remote lookup rejects.
    await assert.rejects(() => packed.fetch({ name: "Missing-404" }));
  } finally {
    globalThis.fetch = previousFetch;
  }
});

// ---------------------------------------------------------------------------
// Extension ownership: real ViewRegistry shape, third-party takeovers
// ---------------------------------------------------------------------------

function makeRegistry({ nativePdf = true } = {}) {
  const extensionMap = nativePdf ? { pdf: "pdf", md: "markdown" } : { md: "markdown" };
  const views = new Set([
    "markdown",
    "docx-editor-view",
    "spreadsheet-editor-view",
    "pptx-view",
    "pdf-editor-view",
    ...(nativePdf ? ["pdf"] : []),
  ]);
  const calls = { register: [], unregister: [] };
  const registry = {
    extensionMap,
    views,
    calls,
    getTypeByExtension(ext) {
      return extensionMap[ext] || "";
    },
    registerExtensions(exts, viewType) {
      if (!views.has(viewType)) throw new Error(`unknown view ${viewType}`);
      for (const ext of exts) {
        if (Object.prototype.hasOwnProperty.call(extensionMap, ext)) {
          throw new Error(`already registered: ${ext}`);
        }
      }
      for (const ext of exts) extensionMap[ext] = viewType;
      calls.register.push({ exts: [...exts], viewType });
    },
    unregisterExtensions(exts) {
      for (const ext of exts) delete extensionMap[ext];
      calls.unregister.push([...exts]);
    },
  };
  return registry;
}

function makeOwnership(registry) {
  const notices = [];
  const ownership = new ExtensionOwnership({ viewRegistry: registry }, (m) => notices.push(m));
  return { ownership, notices };
}

test("ownership follows the real ViewRegistry contract (plain object + getTypeByExtension)", () => {
  const registry = makeRegistry();
  assert.equal(registry.extensionMap instanceof Map, false, "registry map is a plain object");
  const { ownership, notices } = makeOwnership(registry);

  const result = ownership.sync(true);
  assert.deepEqual(result.conflicts, []);
  assert.equal(registry.extensionMap.docx, "docx-editor-view");
  assert.equal(registry.extensionMap.xlsx, "spreadsheet-editor-view");
  assert.equal(registry.extensionMap.csv, "spreadsheet-editor-view");
  assert.equal(registry.extensionMap.tsv, "spreadsheet-editor-view");
  assert.equal(registry.extensionMap.pptx, "pptx-view");
  assert.equal(registry.extensionMap.pdf, "pdf-editor-view");
  assert.equal(registry.extensionMap.md, "markdown", "unrelated extension untouched");
  assert.equal(registry.getTypeByExtension("pdf"), "pdf-editor-view");
  assert.equal(notices.length, 0);
});

test("third-party takeover is respected when releasing pdf or disposing", () => {
  const registry = makeRegistry();
  const { ownership } = makeOwnership(registry);
  ownership.sync(true);

  // Another plugin overwrites our pdf mapping behind our back.
  registry.extensionMap.pdf = "other-pdf-view";
  registry.unregisterCallsBefore = registry.calls.unregister.length;

  ownership.sync(false);
  assert.equal(registry.extensionMap.pdf, "other-pdf-view", "foreign pdf mapping not deleted");
  const pdfUnregistered = registry.calls.unregister
    .slice(registry.unregisterCallsBefore)
    .some((exts) => exts.includes("pdf"));
  assert.equal(pdfUnregistered, false, "must not unregister a mapping we no longer own");
  assert.equal(registry.extensionMap.docx, "docx-editor-view", "other claims untouched");

  // Another plugin overwrites docx; unloading must not delete their mapping either.
  registry.extensionMap.docx = "other-docx-view";
  ownership.dispose();
  assert.equal(registry.extensionMap.docx, "other-docx-view", "foreign docx mapping survives unload");
  assert.equal(registry.extensionMap.xlsx, undefined, "our still-owned extensions are released");
});

test("sync reports a conflict instead of stealing an extension owned by a third party", () => {
  const registry = makeRegistry();
  registry.extensionMap.xlsx = "other-sheet-view";
  const { ownership, notices } = makeOwnership(registry);

  const result = ownership.sync(true);
  assert.ok(result.conflicts.includes("xlsx"));
  assert.equal(registry.extensionMap.xlsx, "other-sheet-view");
  assert.equal(registry.extensionMap.docx, "docx-editor-view");
  assert.equal(notices.length, 1);
  assert.ok(notices[0].includes(".xlsx"));

  // Reporting is deduplicated across repeated syncs with the same conflict.
  ownership.sync(true);
  assert.equal(notices.length, 1);
});

test("missing registration API reports conflicts instead of pretending to own extensions", () => {
  const registry = { extensionMap: { md: "markdown" } };
  const { ownership } = makeOwnership(registry);
  const result = ownership.sync(true);
  assert.deepEqual(result.claimed, []);
  assert.ok(result.conflicts.includes("docx"));
  assert.ok(result.conflicts.includes("pdf"));
});

test("plain-object fallback works when getTypeByExtension is absent", () => {
  const registry = makeRegistry();
  delete registry.getTypeByExtension;
  const { ownership } = makeOwnership(registry);
  const result = ownership.sync(true);
  assert.deepEqual(result.conflicts, []);
  assert.equal(registry.extensionMap.pdf, "pdf-editor-view");
  ownership.dispose();
  assert.equal(registry.extensionMap.pdf, "pdf", "native pdf restored on unload");
  assert.equal(registry.extensionMap.docx, undefined);
});
