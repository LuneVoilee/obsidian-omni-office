import test from "node:test";
import assert from "node:assert/strict";
import { createRequire } from "node:module";
import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { installBrowserGlobals } from "./setup-globals.cjs";

installBrowserGlobals();
const require = createRequire(import.meta.url);
const esbuild = require("esbuild");
const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");

function bundleTs(entryPath, outfile, extra = {}) {
  esbuild.buildSync({
    entryPoints: [entryPath],
    bundle: true,
    platform: "node",
    format: "cjs",
    target: "node20",
    logLevel: "error",
    outfile,
    ...extra,
  });
}

const tmp = mkdtempSync(path.join(tmpdir(), "omni-office-core-"));
const routingFile = path.join(tmp, "routing.cjs");
const storageFile = path.join(tmp, "storage.cjs");
const driftFile = path.join(tmp, "drift.cjs");

bundleTs(path.join(root, "src/core/routing.ts"), routingFile);
bundleTs(path.join(root, "src/core/storage.ts"), storageFile);

// Bundle vendor view modules together so view-type constants are compared
// against their real upstream definitions after every subtree pull.
esbuild.buildSync({
  stdin: {
    contents: `
      export { VIEW_TYPE_DOCX } from "./vendor/office-suite/src/presentation/docx/docx-view";
      export { VIEW_TYPE_SHEET } from "./vendor/office-suite/src/presentation/spreadsheet/spreadsheet-view";
      export { VIEW_TYPE_PPTX } from "./vendor/office-suite/src/presentation/pptx/pptx-view";
      export { VIEW_TYPE_PDF } from "./vendor/office-suite/src/presentation/pdf/pdf-view";
      export { ANY_VIEW_TYPE, VIEWABLE_EXTS } from "./vendor/any-viewer/src/util";
    `,
    resolveDir: root,
    loader: "ts",
  },
  bundle: true,
  platform: "node",
  format: "cjs",
  target: "node20",
  logLevel: "error",
  alias: { obsidian: path.join(root, "tests/obsidian-stub.cjs") },
  outfile: driftFile,
});

process.on("exit", () => rmSync(tmp, { recursive: true, force: true }));

const R = require(routingFile);
const S = require(storageFile);
const D = require(driftFile);

const defaultToggles = {
  enableDocx: true, enableSheet: true, enablePptx: true,
  enableHtml: true, enableText: true, enableIwork: false,
};

test("view type constants match upstream exports (drift guard)", () => {
  assert.equal(R.ANY_VIEW_TYPE, D.ANY_VIEW_TYPE);
  assert.equal(R.OFFICE_VIEW_TYPE_DOCX, D.VIEW_TYPE_DOCX);
  assert.equal(R.OFFICE_VIEW_TYPE_SHEET, D.VIEW_TYPE_SHEET);
  assert.equal(R.OFFICE_VIEW_TYPE_PPTX, D.VIEW_TYPE_PPTX);
  assert.equal(R.OFFICE_VIEW_TYPE_PDF, D.VIEW_TYPE_PDF);
});

test("default policy routes Office Suite formats and PDF to office views, others to Any Viewer", () => {
  const plan = R.computeExtensionPlan(R.defaultRoutingSettings(), defaultToggles);
  const officeMap = Object.fromEntries(plan.office.map((x) => [x.ext, x.viewType]));
  const avExts = new Set(plan.anyViewer.map((x) => x.ext));

  assert.deepEqual(officeMap, {
    docx: R.OFFICE_VIEW_TYPE_DOCX,
    xlsx: R.OFFICE_VIEW_TYPE_SHEET,
    csv: R.OFFICE_VIEW_TYPE_SHEET,
    tsv: R.OFFICE_VIEW_TYPE_SHEET,
    pptx: R.OFFICE_VIEW_TYPE_PPTX,
    pdf: R.OFFICE_VIEW_TYPE_PDF,
  });
  assert.equal(plan.nativePdf, false);
  for (const ext of ["docx", "xlsx", "csv", "tsv", "pptx", "pdf"]) assert.equal(avExts.has(ext), false);
  for (const ext of ["xls", "html", "htm", "txt"]) assert.equal(avExts.has(ext), true);
  assert.equal(avExts.has("pages"), false); // iwork toggle off by default
});

test("every combination of routing choices and format toggles yields disjoint extension claims", () => {
  // 2^5 (office/any-viewer for docx..pptx) * 2 (pdf office/native) = 64 combos, x 4 toggle sets.
  const nonPdfChoices = ["office", "any-viewer"];
  const keys = ["docx", "xlsx", "csv", "tsv", "pptx"];
  const togglesVariants = [
    defaultToggles,
    { ...defaultToggles, enableDocx: false, enableSheet: false, enablePptx: false },
    { ...defaultToggles, enableHtml: false, enableText: false, enableIwork: true },
    { ...defaultToggles, enableDocx: false, enableHtml: false },
  ];
  let checked = 0;
  for (const pdfChoice of ["office", "native"]) {
    for (let mask = 0; mask < 32; mask++) {
      const handlers = { pdf: pdfChoice };
      keys.forEach((k, i) => { handlers[k] = nonPdfChoices[(mask >> i) & 1]; });
      const routing = { handlers };
      for (const toggles of togglesVariants) {
        const plan = R.computeExtensionPlan(routing, toggles);
        const officeExts = plan.office.map((x) => x.ext);
        const avExts = plan.anyViewer.map((x) => x.ext);
        const all = [...officeExts, ...avExts];
        assert.equal(new Set(all).size, all.length, "extensions must be claimed by at most one view");
        // Non-iwork / native formats never get claimed.
        assert.equal(avExts.includes("md"), false);
        assert.equal(avExts.includes("pdf"), false);
        assert.equal(officeExts.includes("xls"), false);
        assert.equal(plan.nativePdf, pdfChoice === "native");
        // VIEWABLE_EXTS coverage: every AnyViewer viewable ext is only claimed via AV.
        for (const ext of avExts) assert.ok(D.VIEWABLE_EXTS.includes(ext), `${ext} must be viewable by AV`);
        checked++;
      }
    }
  }
  assert.equal(checked, 2 * 32 * 4);
});

test("normalizeRoutingSettings rejects invalid handler/ext pairs and lowercases keys", () => {
  const r = R.normalizeRoutingSettings({
    handlers: { DOCX: "any-viewer", pdf: "any-viewer", xlsx: "native", docx: "office", md: "office", zip: "office" },
  });
  assert.deepEqual(r, { handlers: { docx: "office" } });
});

test("NamespacedStore isolates sections and never loses concurrent writes", async () => {
  let persisted = null;
  const delays = [25, 1, 15, 2, 30];
  let idx = 0;
  const raw = {
    async loadData() { return persisted; },
    async saveData(d) {
      const ms = delays[idx++ % delays.length];
      await new Promise((r) => setTimeout(r, ms));
      persisted = d;
    },
  };
  const store = new S.NamespacedStore(raw);
  await store.init();
  assert.deepEqual(store.loadSection("routing"), { handlers: {} });

  const ops = [];
  for (let i = 0; i < 30; i++) {
    ops.push(store.saveValue("anyViewer", { format: 2, settings: { idx: i } }));
    ops.push(store.saveValue("officeSuite", { pdfAutoSave: i % 2 === 0, rev: i }));
    ops.push(store.saveRouting({ handlers: { docx: i % 2 ? "any-viewer" : "office" } }));
  }
  await Promise.all(ops);
  await store.flush();

  assert.equal(persisted.format, 1);
  assert.equal(persisted.anyViewer.settings.idx, 29);
  assert.equal(persisted.officeSuite.rev, 29);
  assert.deepEqual(persisted.routing.handlers, { docx: "any-viewer" });

  // Deep clone isolation: mutating returned section must not mutate store.
  const av = store.loadSection("anyViewer");
  av.settings.idx = -999;
  assert.equal(store.loadSection("anyViewer").settings.idx, 29);

  // seedSectionIfAbsent only writes when missing.
  const seedResult = store.seedSectionIfAbsent("officeSuite", { pdfAutoSave: false });
  assert.equal(seedResult, null);
});

test("NamespacedStore seeds absent sections and rejects corrupt persisted data", async () => {
  let persisted = { format: 1, routing: { handlers: { pdf: "any-viewer" } }, officeSuite: "corrupt-string" };
  const raw = {
    async loadData() { return persisted; },
    async saveData(d) { persisted = d; },
  };
  const store = new S.NamespacedStore(raw);
  await store.init();
  assert.deepEqual(store.loadSection("routing"), { handlers: {} });
  await store.seedSectionIfAbsent("anyViewer", { format: 2, settings: { language: "en" } });
  await store.flush();
  assert.equal(persisted.anyViewer.settings.language, "en");
});
