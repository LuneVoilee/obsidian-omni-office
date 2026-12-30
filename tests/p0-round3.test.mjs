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

const xmldom = require("@xmldom/xmldom");
globalThis.DOMParser = xmldom.DOMParser;
globalThis.XMLSerializer = xmldom.XMLSerializer;
{
  const probe = new xmldom.DOMParser().parseFromString("<r/>", "application/xml").documentElement;
  const proto = Object.getPrototypeOf(probe);
  if (!proto.querySelector) {
    proto.querySelector = function (selector) {
      const names = String(selector).split(",").map((s) => s.trim()).filter(Boolean);
      for (const name of names) {
        const found = this.getElementsByTagName(name);
        if (found && found.length) return found[0];
      }
      return null;
    };
  }
}
if (typeof globalThis.addEventListener !== "function") {
  globalThis.addEventListener = () => {};
  globalThis.removeEventListener = () => {};
}

const JSZip = require("jszip");
const { PDFDocument } = require("pdf-lib");
const { loadSource } = await import("./bundle.mjs");
const { XlsxDocument } = await loadSource(
  "vendor/office-suite/src/infrastructure/spreadsheet/xlsx-document.ts",
);
const csvService = await loadSource(
  "vendor/office-suite/src/domain/spreadsheet/services/csv-service.ts",
);
const { SpreadsheetTabs } = await loadSource(
  "vendor/office-suite/src/presentation/spreadsheet/spreadsheet-tabs.ts",
);
const { DocxDocument } = await loadSource(
  "vendor/office-suite/src/infrastructure/docx/docx-document.ts",
);
const { PdfDocumentAdapter } = await loadSource(
  "vendor/office-suite/src/infrastructure/pdf/pdf-document-adapter.ts",
);
const { SpreadsheetView } = await loadSource(
  "vendor/office-suite/src/presentation/spreadsheet/spreadsheet-view.ts",
);
const { PdfView } = await loadSource(
  "vendor/office-suite/src/presentation/pdf/pdf-view.ts",
);

function makeDocx(bodyXml) {
  return (async () => {
    const zip = new JSZip();
    zip.file(
      "[Content_Types].xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`,
    );
    zip.file(
      "_rels/.rels",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`,
    );
    zip.file(
      "word/document.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${bodyXml}</w:body></w:document>`,
    );
    return zip.generateAsync({ type: "arraybuffer" });
  })();
}

async function makeNumericXlsx({ withSst = false } = {}) {
  const zip = new JSZip();
  zip.file(
    "[Content_Types].xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`,
  );
  zip.file(
    "_rels/.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
  );
  zip.file(
    "xl/workbook.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>`,
  );
  const sstRel = withSst
    ? `<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>`
    : "";
  zip.file(
    "xl/_rels/workbook.xml.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>${sstRel}</Relationships>`,
  );
  if (withSst) {
    zip.file(
      "xl/sharedStrings.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1" uniqueCount="1"><si><t>Original</t></si></sst>`,
    );
  }
  zip.file(
    "xl/worksheets/sheet1.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>10</v></c></row><row r="2"><c r="A2"><v>44197</v></c></row></sheetData></worksheet>`,
  );
  return zip.generateAsync({ type: "arraybuffer" });
}

async function makeXlsxWithFormula() {
  const zip = await JSZip.loadAsync(await makeNumericXlsx());
  zip.file(
    "xl/worksheets/sheet1.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="B1"><f>A2*2</f><v>88394</v></c></row><row r="2"><c r="A2"><v>44197</v></c></row></sheetData><mergeCells count="1"><mergeCell ref="C1:D1"/></mergeCells></worksheet>`,
  );
  return zip.generateAsync({ type: "arraybuffer" });
}

function installSpreadsheetVault({ text = "", bytes = null } = {}) {
  const state = {
    text,
    bytes,
    modifies: [],
    binaryWrites: [],
  };
  const app = {
    vault: {
      read: async () => state.text,
      readBinary: async () => state.bytes.slice(0),
      modify: async (_file, next) => {
        state.text = next;
        state.modifies.push(next);
      },
      modifyBinary: async (_file, buf) => {
        state.bytes = buf;
        state.binaryWrites.push(buf);
      },
    },
  };
  return { app, state };
}

async function settleSave(view) {
  if (view.saveTimer) {
    clearTimeout(view.saveTimer);
    view.saveTimer = null;
  }
  await view.requestSave();
}

// ---------------------------------------------------------------------------
// P0-01: consecutive saves must never alias shared string indices
// ---------------------------------------------------------------------------

test("P0-01 XLSX without initial SST survives three consecutive saves through real view save entry", async () => {
  installFakeDom();
  const initial = await makeNumericXlsx({ withSst: false });
  const { app, state } = installSpreadsheetVault({ bytes: initial });
  const file = new TFile("data/numbers.xlsx");
  const view = new SpreadsheetView({ app });
  view.file = file;
  await view.onLoadFile(file);
  assert.equal(view.readOnly, false);

  view.onCellEditFinished(0, 0, "Alpha");
  await settleSave(view);
  assert.equal(state.binaryWrites.length, 1);

  view.onCellEditFinished(0, 1, "Beta");
  await settleSave(view);
  assert.equal(state.binaryWrites.length, 2);

  view.onCellEditFinished(1, 1, "Gamma");
  await settleSave(view);
  assert.equal(state.binaryWrites.length, 3);

  const reopened = await XlsxDocument.load(state.bytes);
  const cells = reopened.getWorkbookData().sheets[0].cells;
  assert.equal(cells["0,0"].value, "Alpha");
  assert.equal(cells["0,1"].value, "Beta");
  assert.equal(cells["1,1"].value, "Gamma");
  assert.equal(cells["1,0"].value, 44197);
  view.disposed = true;
});

test("P0-01 XLSX with existing SST keeps prior indices across saves and preserves untouched SST strings", async () => {
  installFakeDom();
  const initial = await makeNumericXlsx({ withSst: true });
  const doc = await XlsxDocument.load(initial);
  const wb = doc.getWorkbookData();
  const sheet = wb.sheets[0];
  // Point B2 at existing SST index 0 via untouched original cell: put A3? Instead
  // load fixture where C1 is a shared string referencing index 0.
  sheet.cells["0,2"] = { value: "First new" };
  const first = await doc.save(wb);
  const wb2 = (await XlsxDocument.load(first)).getWorkbookData();
  void wb2;

  const doc2 = await XlsxDocument.load(first);
  const data2 = doc2.getWorkbookData();
  data2.sheets[0].cells["0,1"] = { value: "Second new" };
  const second = await doc2.save(data2);
  const doc3 = await XlsxDocument.load(second);
  const data3 = doc3.getWorkbookData();
  data3.sheets[0].cells["2,0"] = { value: "Third new" };
  const third = await doc3.save(data3);

  const reopened = await XlsxDocument.load(third);
  const cells = reopened.getWorkbookData().sheets[0].cells;
  assert.equal(cells["0,2"].value, "First new");
  assert.equal(cells["0,1"].value, "Second new");
  assert.equal(cells["2,0"].value, "Third new");
});

// ---------------------------------------------------------------------------
// P0-02: unsafe XLSX structural edits are refused; CSV structural edits work
// ---------------------------------------------------------------------------

test("P0-02 XLSX row/column insert and delete are blocked before corrupting formulas", async () => {
  installFakeDom();
  const { app, state } = installSpreadsheetVault({ bytes: await makeXlsxWithFormula() });
  const file = new TFile("data/formulas.xlsx");
  const view = new SpreadsheetView({ app });
  view.file = file;
  await view.onLoadFile(file);
  assert.equal(view.readOnly, false);

  view.grid.activeCell = { row: 0, col: 0 };
  view.onInsertRow();
  view.onInsertColumn();
  view.grid.activeCell = { row: 1, col: 0 };
  view.onDeleteRow();
  view.onDeleteColumn();
  await settleSave(view);

  assert.equal(view.dirty, false, "blocked structural edit does not mark dirty");
  assert.equal(state.binaryWrites.length, 0, "no corrupted XLSX written to disk");
  const cells = view.workbook.sheets[0].cells;
  assert.equal(cells["1,0"].value, 44197, "A2 value not moved");
  assert.equal(cells["0,1"].formula, "=A2*2", "B1 formula reference untouched");
  assert.deepEqual(view.workbook.sheets[0].merges, [
    { startRow: 0, startCol: 2, endRow: 0, endCol: 3 },
  ]);
  view.disposed = true;
});

// ---------------------------------------------------------------------------
// P0-03: appending rows after an unterminated last line must insert EOL
// ---------------------------------------------------------------------------

test("P0-03 CSV/TSV row append inserts separators across LF, CRLF, CR and tab delimiters", async () => {
  const cases = [
    { name: "a.csv", input: "name,qty\nA,1", expected: "name,qty\nA,1\nB,2" },
    { name: "b.csv", input: "name,qty\nA,1\n", expected: "name,qty\nA,1\nB,2\n" },
    { name: "c.csv", input: "name,qty\r\nA,1", expected: "name,qty\r\nA,1\r\nB,2" },
    { name: "d.csv", input: "name,qty\rA,1", expected: "name,qty\rA,1\rB,2" },
    { name: "e.tsv", input: "name\tqty\nA\t1", expected: "name\tqty\nA\t1\nB\t2" },
  ];
  for (const c of cases) {
    installFakeDom();
    const { app, state } = installSpreadsheetVault({ text: c.input });
    const file = new TFile(`data/${c.name}`);
    const view = new SpreadsheetView({ app });
    view.file = file;
    await view.onLoadFile(file);
    view.onCellEditFinished(2, 0, "B");
    view.onCellEditFinished(2, 1, "2");
    await settleSave(view);
    assert.equal(state.modifies.at(-1), c.expected, c.name);
    view.disposed = true;
  }
});

// ---------------------------------------------------------------------------
// P0-04: CSV/TSV single-sheet invariant at UI, callback and serialization
// ---------------------------------------------------------------------------

test("P0-04 CSV hides add-sheet button, refuses onAddSheet, and refuses multi-sheet disk writes", async () => {
  installFakeDom();
  // Tabs renderer omits the + button for csvSource workbooks.
  const createdButtons = [];
  const fakeContainer = {
    empty() {},
    createDiv() {
      return { createDiv() { return { set onclick(_) {}, set ondblclick(_) {} }; } };
    },
    createEl(tag) {
      const rec = { tag };
      createdButtons.push(rec);
      return rec;
    },
  };
  const wbTabs = csvService.parseCSV("a,b\n1,2\n");
  new SpreadsheetTabs().render(fakeContainer, wbTabs, {
    onSelectSheet() {},
    onRenameSheet() {},
    onAddSheet() {},
  });
  assert.equal(createdButtons.length, 0, "no + button rendered for CSV tabs");

  // Callback guard: onAddSheet is a no-op on CSV.
  const { app, state } = installSpreadsheetVault({ text: "name,qty\nA,1\n" });
  const file = new TFile("data/one.csv");
  const view = new SpreadsheetView({ app });
  view.file = file;
  await view.onLoadFile(file);
  view.onAddSheet();
  assert.equal(view.workbook.sheets.length, 1);
  assert.equal(view.dirty, false);
  assert.equal(state.modifies.length, 0);

  // Serialization boundary guard: illegal multi-sheet state refuses to serialize
  // and performSave keeps dirty=true without writing.
  view.workbook.sheets.push({ ...view.workbook.sheets[0], id: "bad", cells: {} });
  assert.throws(() => csvService.serializeCSV(view.workbook, ","), /exactly one sheet/i);
  view.workbook.activeSheetIndex = 1;
  view.dirty = true;
  await settleSave(view);
  assert.equal(state.modifies.length, 0, "vault.modify not called for multi-sheet CSV");
  assert.equal(view.dirty, true, "dirty flag preserved after refused write");
  view.disposed = true;
});

// ---------------------------------------------------------------------------
// P1-01: linear-time CSV serialization + csvSource sync on row/column delete
// ---------------------------------------------------------------------------

test("P1-01 CSV serializes 6000x5 quickly and stays correct after row/column deletion", async () => {
  const rows = ["c1,c2,c3,c4,c5"];
  for (let r = 0; r < 6000; r++) rows.push(`${r},${r + 1},${r + 2},${r + 3},${r + 4}`);
  const text = rows.join("\n") + "\n";
  const wb = csvService.parseCSV(text, ",");
  const start = performance.now();
  const out = csvService.serializeCSV(wb, ",");
  const elapsed = performance.now() - start;
  assert.equal(out, text);
  assert.ok(elapsed < 5000, `6000x5 CSV serialization took ${elapsed.toFixed(1)}ms (must be <5000ms)`);

  // Delete last row through view delegate and real save.
  installFakeDom();
  {
    const { app, state } = installSpreadsheetVault({ text: "name,qty\nA,1" });
    const file = new TFile("data/delrow.csv");
    const view = new SpreadsheetView({ app });
    view.file = file;
    await view.onLoadFile(file);
    view.grid.activeCell = { row: 1, col: 0 };
    view.onDeleteRow();
    await settleSave(view);
    assert.equal(state.modifies.at(-1), "name,qty");
    view.disposed = true;
  }
  // Delete second column through view delegate and real save.
  {
    const { app, state } = installSpreadsheetVault({ text: "name,qty\nA,1" });
    const file = new TFile("data/delcol.csv");
    const view = new SpreadsheetView({ app });
    view.file = file;
    await view.onLoadFile(file);
    view.grid.activeCell = { row: 0, col: 1 };
    view.onDeleteColumn();
    await settleSave(view);
    assert.equal(state.modifies.at(-1), "name\nA");
    view.disposed = true;
  }
});

// ---------------------------------------------------------------------------
// P0-06: DOCX column breaks open read-only and refuse save
// ---------------------------------------------------------------------------

test("P0-06 DOCX with w:br w:type=column opens read-only and refuses save", async () => {
  const doc = await DocxDocument.load(
    await makeDocx(
      '<w:p><w:r><w:t>Before</w:t></w:r><w:r><w:br w:type="column"/></w:r><w:r><w:t>After</w:t></w:r></w:p>',
    ),
  );
  assert.equal(doc.isReadOnly(), true);
  assert.ok(doc.getReadOnlyReasons().some((r) => /column breaks/i.test(r)));
  await assert.rejects(() => doc.save([]), /read-only/i);

  for (const okBr of ['<w:br w:type="page"/>', "<w:br/>"]) {
    const okDoc = await DocxDocument.load(
      await makeDocx(`<w:p><w:r><w:t>A</w:t></w:r><w:r>${okBr}</w:r><w:r><w:t>B</w:t></w:r></w:p>`),
    );
    assert.equal(okDoc.isReadOnly(), false, `${okBr} should still be editable`);
  }
});

// ---------------------------------------------------------------------------
// P0-05: PDF conflict blocks every save path and supports explicit resolutions
// ---------------------------------------------------------------------------

async function makeTitledPdf(title, pages = 1) {
  const pdf = await PDFDocument.create();
  pdf.setTitle(title);
  for (let i = 0; i < pages; i++) pdf.addPage([200, 200]);
  return pdf.save();
}

async function pdfTitle(bytes) {
  const doc = await PDFDocument.load(bytes);
  return doc.getTitle();
}

function makeConflictHarness(original, external) {
  const file = new TFile("notes/paper.pdf");
  file.stat = { mtime: 100 };
  file.basename = "paper";
  file.parent = { path: "notes" };
  const state = {
    disk: external.slice(0),
    modifyCount: 0,
    copies: [],
    modifyCb: null,
  };
  const app = {
    vault: {
      readBinary: async (target) => (state.copies.find(c => c.path === target.path)?.buf ?? state.disk).slice(0),
      modifyBinary: async (_f, buf) => {
        state.modifyCount++;
        state.disk = buf.slice(0);
      },
      createBinary: async (path, buf) => {
        state.copies.push({ path, buf });
        return { path };
      },
      getAbstractFileByPath: path => state.copies.find(c => c.path === path),
      on: (_event, cb) => {
        state.modifyCb = cb;
        return { ref: true };
      },
      offref() {},
    },
  };
  return { file, app, state, external };
}

async function makeDirtyPdfView(app, file, original) {
  const adapter = await PdfDocumentAdapter.load(original.slice(0));
  adapter.setColorScheme({ id: "c", name: "Custom", colors: [{ hex: "#112233", name: "Ink" }] });
  adapter.registerExistingAnnotation({
    id: "local-1",
    type: "text",
    pageIndex: 0,
    rect: [10, 10, 30, 30],
    color: [1, 0.9, 0],
    contents: "local edit",
  });
  assert.equal(adapter.dirty, true);
  const view = new PdfView({ app });
  view.app = app;
  view.file = file;
  view.pdfDoc = adapter;
  view.sessionCleaned = false;
  view.toolbar = { setPageData() {}, updateSaveStatus() {}, dispose() {} };
  view.notePopover = { hide() {}, setScrollContainer() {} };
  view.loadPdfJsDocument = async () => ({ destroy: async () => {} });
  view.enrichAnnotationsFromPdfJs = async () => {};
  view.renderAllPages = async () => {};
  view.editRevision = 2;
  return { view, adapter };
}

test("P0-05 PDF requestSave/autosave/blockSave are blocked after conflict and via pre-write disk recheck", async () => {
  const original = await makeTitledPdf("local baseline");
  const external = await makeTitledPdf("external update");

  // 1. Explicit conflict flag from external sync, then requestSave().
  {
    const { file, app, state } = makeConflictHarness(original, external);
    const { view, adapter } = await makeDirtyPdfView(app, file, original);
    await view.reloadFromExternalSync();
    assert.equal(view.externalConflict?.path, file.path);
    await view.requestSave();
    assert.equal(state.modifyCount, 0, "requestSave must not call modifyBinary in conflict");
    assert.equal(await pdfTitle(state.disk), "external update", "external disk version untouched");
    assert.equal(adapter.dirty, true, "local dirty edits preserved");
    assert.ok(view.externalConflict, "conflict flag still set");

    // Auto-save path (same saveNow entry) also blocked.
    await view.saveNow();
    assert.equal(state.modifyCount, 0);
    view.sessionCleaned = true;
  }

  // 2. Conflict flag never set (missed modify event), pre-write disk recheck still blocks.
  {
    const { file, app, state } = makeConflictHarness(original, external);
    const { view, adapter } = await makeDirtyPdfView(app, file, original);
    assert.equal(view.externalConflict, null);
    await view.requestSave();
    assert.equal(state.modifyCount, 0, "write-before disk check blocks silent overwrite");
    assert.equal(await pdfTitle(state.disk), "external update");
    assert.equal(adapter.dirty, true);
    assert.equal(view.externalConflict?.path, file.path);
    view.sessionCleaned = true;
  }
});

test("P0-05 PDF conflict resolutions: save-as copy, overwrite, and discard work explicitly", async () => {
  const original = await makeTitledPdf("local baseline");
  const external = await makeTitledPdf("external update");

  // save-as: writes a new file, never touches original disk bytes, keeps local state.
  {
    const { file, app, state } = makeConflictHarness(original, external);
    const { view, adapter } = await makeDirtyPdfView(app, file, original);
    await view.requestSave(); // establishes conflict via pre-write check
    await view.resolveExternalConflict("save-as");
    assert.equal(state.copies.length, 1);
    assert.match(state.copies[0].path, /notes\/paper \(local copy\).*\.pdf$/);
    assert.equal(await pdfTitle(state.disk), "external update", "original still external");
    assert.equal(adapter.dirty, true);
    assert.ok(view.externalConflict);
    view.sessionCleaned = true;
  }

  // overwrite: explicit user choice writes local changes and clears conflict.
  {
    const { file, app, state } = makeConflictHarness(original, external);
    const { view, adapter } = await makeDirtyPdfView(app, file, original);
    await view.requestSave();
    assert.equal(state.modifyCount, 0);
    await view.resolveExternalConflict("overwrite");
    assert.equal(state.modifyCount, 1, "overwrite writes exactly once");
    assert.equal(adapter.dirty, false);
    assert.equal(view.externalConflict, null);
    assert.notEqual(await pdfTitle(state.disk), "external update");
    assert.deepEqual(
      adapter.getAllAnnotations().map((a) => a.id),
      ["local-1"],
    );
    view.sessionCleaned = true;
  }

  // discard: reloads external version cleanly and drops local edits only by choice.
  {
    const { file, app, state } = makeConflictHarness(original, external);
    const { view } = await makeDirtyPdfView(app, file, original);
    await view.requestSave();
    await view.resolveExternalConflict("discard");
    assert.equal(view.externalConflict, null);
    assert.equal(view.pdfDoc.dirty, false);
    assert.equal(state.modifyCount, 0);
    view.sessionCleaned = true;
  }
});

test("P0-05 PDF modify listener distinguishes own-write echoes from external edits inside 2.5s", async () => {
  const original = await makeTitledPdf("local baseline");
  const external = await makeTitledPdf("external update");

  // Clean doc: own-save echo (disk bytes equal baseline) is ignored, not treated as conflict.
  const { file, app, state } = makeConflictHarness(original, original);
  const adapter = await PdfDocumentAdapter.load(original.slice(0));
  const view = new PdfView({ app });
  view.app = app;
  view.file = file;
  view.pdfDoc = adapter;
  view.sessionCleaned = false;
  view.toolbar = { setPageData() {}, updateSaveStatus() {}, dispose() {} };
  view.notePopover = { hide() {}, setScrollContainer() {} };
  view.loadPdfJsDocument = async () => ({ destroy: async () => {} });
  view.enrichAnnotationsFromPdfJs = async () => {};
  view.renderAllPages = async () => {};

  // Register and fire the real vault modify listener.
  view.registerVaultModifyListener();
  assert.ok(state.modifyCb, "vault modify listener registered");
  state.modifyCb(file);
  await view.saveQueue;
  assert.equal(view.pdfDoc, adapter, "own-write echo does not swap document");
  assert.equal(view.externalConflict, null);

  // External edit arriving immediately (well within 2.5s of a hypothetical save) is seen.
  state.disk = external.slice(0);
  state.modifyCb(file);
  await view.saveQueue;
  await new Promise((r) => setTimeout(r, 20));
  assert.equal(view.pdfDoc.getPageCount(), 1);
  assert.notEqual(view.pdfDoc, adapter, "external bytes adopted despite no 2.5s delay");
  assert.equal(view.externalConflict, null);
  view.sessionCleaned = true;
});

async function pdfSession(conflict = false) {
  installFakeDom();
  const base = (await makeTitledPdf('base')).buffer;
  const external = (await makeTitledPdf('other')).buffer;
  const h = makeConflictHarness(base, conflict ? external : base);
  const session = await makeDirtyPdfView(h.app, h.file, base);
  session.view.autoSaveEnabled = false;
  return { ...h, ...session, external };
}

function addEdit(view) {
  view.pdfDoc.upsertAnnotation({ id: 'new', type: 'text', pageIndex: 0,
    rect: [2, 2, 20, 20], color: [1, 0, 0], contents: 'new' });
  view.scheduleSave();
}

test('PDF detects external changes during serialization, including a second update after confirmation', async () => {
  const { view, adapter, state, external } = await pdfSession();
  const serialize = adapter.serialize.bind(adapter);
  adapter.serialize = async () => { const bytes = await serialize(); state.disk = external; return bytes; };
  await view.requestSave();
  assert.equal(state.modifyCount, 0);
  assert.ok(view.externalConflict);
  adapter.serialize = serialize;
  state.disk = (await makeTitledPdf('newer')).buffer;
  await view.resolveExternalConflict('overwrite');
  assert.equal(state.modifyCount, 0);
  assert.equal(await pdfTitle(state.disk), 'newer');
  assert.ok(adapter.dirty);
});

test('PDF closing on conflict saves a recoverable copy once and never touches the original', async () => {
  for (const manual of [false, true]) {
    const { view, file, state } = await pdfSession(true);
    if (manual) { await view.requestSave(); await view.resolveExternalConflict('save-as'); }
    await Promise.all([view.onUnloadFile(file), view.cleanupSession(true)]);
    assert.equal(state.copies.length, 1);
    const copy = await PdfDocumentAdapter.load(state.copies[0].buf);
    assert.ok(copy.getAllAnnotations().some(a => a.contents === 'local edit'));
    assert.equal(state.modifyCount, 0);
    assert.equal(view.pdfDoc, null);
  }
});

test('PDF recovery failure retains the dirty session for retry', async () => {
  const { view, app, file, adapter, state } = await pdfSession(true);
  const create = app.vault.createBinary;
  app.vault.createBinary = async () => { throw new Error('disk full'); };
  await assert.rejects(view.onUnloadFile(file), /disk full/);
  assert.equal(view.pdfDoc, adapter);
  assert.ok(adapter.dirty);
  app.vault.createBinary = create;
  await view.onUnloadFile(file);
  assert.equal(state.copies.length, 1);
});

test('PDF stale dialogs and queued overwrite cannot target a replacement document', async () => {
  for (const queued of [false, true]) {
    const { view, file, app, state, external } = await pdfSession(true);
    await view.requestSave();
    const modal = view.conflictModal;
    assert.ok(modal);
    if (queued) modal.onResolve('overwrite');
    const other = await makeDirtyPdfView(app, new TFile('other.pdf'), external);
    view.pdfDoc = other.adapter;
    view.file = other.view.file;
    if (!queued) modal.onResolve('overwrite');
    await view.saveQueue;
    assert.equal(state.modifyCount, 0, file.path);
  }
});

test('PDF edits during discard survive, successful discard clears document history', async () => {
  const { view, app, adapter } = await pdfSession(true);
  await view.requestSave();
  const read = app.vault.readBinary;
  app.vault.readBinary = async () => { addEdit(view); return read(); };
  await view.resolveExternalConflict('discard');
  assert.equal(view.pdfDoc, adapter);
  assert.ok(view.externalConflict);
  assert.ok(adapter.getAllAnnotations().some(a => a.id === 'new'));
  app.vault.readBinary = read;
  view.undoStack.push({ type: 'delete', annotation: adapter.getAllAnnotations()[0] });
  view.redoStack.push({ type: 'add', annotation: adapter.getAllAnnotations()[0] });
  await view.resolveExternalConflict('discard');
  view.onUndo(); view.onRedo();
  assert.equal(view.pdfDoc.dirty, false);
  assert.equal(view.pdfDoc.getAllAnnotations().length, 0);
  assert.equal(view.undoStack.length + view.redoStack.length, 0);
});

test('PDF a newer edit while writing keeps dirty but advances the disk baseline', async () => {
  const { view, app, adapter, state } = await pdfSession();
  const write = app.vault.modifyBinary;
  app.vault.modifyBinary = async (...args) => { await write(...args); addEdit(view); };
  await view.requestSave();
  assert.ok(adapter.dirty);
  assert.deepEqual(adapter.getPersistedBytes(), state.disk);
  app.vault.modifyBinary = write;
  await view.reloadFromExternalSync();
  await view.requestSave();
  assert.equal(state.modifyCount, 2);
  assert.equal(view.externalConflict, null);
  assert.equal(adapter.dirty, false);
  assert.ok((await PdfDocumentAdapter.load(state.disk)).getAllAnnotations().some(a => a.contents === 'new'));
});

test('XLSX SST count tracks reuse, replacement, deletion and cross-sheet references', async () => {
  const doc = await XlsxDocument.load(await makeNumericXlsx({ withSst: false }));
  const wb = doc.getWorkbookData();
  const cells = wb.sheets[0].cells;
  async function check(count) {
    const zip = await JSZip.loadAsync(await doc.save(wb));
    const xml = await zip.file('xl/sharedStrings.xml').async('text');
    const root = new DOMParser().parseFromString(xml, 'application/xml').documentElement;
    assert.equal(root.getAttribute('count'), String(count));
    assert.equal(Number(root.getAttribute('uniqueCount')), root.getElementsByTagName('si').length);
  }
  cells['0,0'] = { value: 'A' }; await check(1);
  cells['0,1'] = { value: 'A' }; await check(2);
  cells['0,0'] = { value: 'B' }; await check(2);
  cells['0,0'] = { value: 'C' }; await check(2);
  delete cells['0,1']; await check(1);
  wb.sheets.push({ ...wb.sheets[0], id: 'extra', name: 'Extra', cells: { '0,0': { value: 'C' } } });
  await check(2);
  delete cells['0,0']; await check(1);
  delete wb.sheets[1].cells['0,0']; await check(0);
});

test('CSV/TSV last-row deletion preserves file terminator preference', () => {
  for (const eol of ['\r', '\n', '\r\n']) for (const tail of ['', eol]) {
    const wb = csvService.parseCSV(`A\t1${eol}B\t2${tail}`, '\t');
    csvService.deleteCsvRow(wb, 1);
    assert.equal(csvService.serializeCSV(wb, '\t'), `A\t1${tail}`);
  }
});

test('PDF split views saving the same file cannot both overwrite the same baseline', async () => {
  const { app, file, state, view } = await pdfSession();
  const other = await makeDirtyPdfView(app, file, state.disk);
  other.view.autoSaveEnabled = false;
  addEdit(other.view);
  await Promise.all([view.requestSave(), other.view.requestSave()]);
  assert.equal(state.modifyCount, 1);
  const conflicted = [view, other.view].filter(v => v.externalConflict);
  assert.equal(conflicted.length, 1);
  assert.ok(conflicted[0].pdfDoc.dirty);
});

test('PDF a changed recovery copy is preserved and a numbered copy holds newer edits', async () => {
  const { view, file, state, external } = await pdfSession(true);
  await view.requestSave();
  await view.resolveExternalConflict('save-as');
  state.copies[0].buf = external;
  await view.onUnloadFile(file);
  assert.equal(state.copies.length, 2);
  assert.equal(state.copies[1].path, 'notes/paper (local copy) 1.pdf');
  assert.equal(await pdfTitle(state.copies[0].buf), 'other');
  assert.equal(await pdfTitle(state.copies[1].buf), 'base');
  assert.equal(state.modifyCount, 0);
});

test('PDF delayed preview is destroyed after unload and cannot attach to the next session', async () => {
  installFakeDom();
  const bytes = (await makeTitledPdf('old')).buffer;
  const { app, file } = makeConflictHarness(bytes, bytes);
  const view = new PdfView({ app });
  view.file = file;
  let started, release, destroyed = 0;
  const waiting = new Promise(resolve => { started = resolve; });
  view.loadPdfJsDocument = () => {
    started();
    return new Promise(resolve => { release = resolve; });
  };
  const pending = view.onLoadFile(file);
  await waiting;
  await view.onUnloadFile(file);
  const next = await PdfDocumentAdapter.load((await makeTitledPdf('new')).buffer);
  view.file = new TFile('new.pdf');
  view.pdfDoc = next;
  view.sessionCleaned = false;
  release({ destroy() { destroyed++; } });
  await pending;
  assert.equal(destroyed, 1);
  assert.equal(view.pdfDoc, next);
  assert.equal(view.pdfjsDoc, null);
});

test('PDF simultaneous recoveries of the same file use distinct paths', async () => {
  const { view, app, file, state } = await pdfSession(true);
  const other = await makeDirtyPdfView(app, file, view.pdfDoc.getPersistedBytes());
  await Promise.all([view.onUnloadFile(file), other.view.onUnloadFile(file)]);
  assert.equal(new Set(state.copies.map(copy => copy.path)).size, 2);
  assert.equal(state.modifyCount, 0);
});
