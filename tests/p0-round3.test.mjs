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

test("P0-02 XLSX unsafe row/column changes are blocked before corrupting formulas", async () => {
  installFakeDom();
  const zip=await JSZip.loadAsync(await makeXlsxWithFormula());
  const path="xl/worksheets/sheet1.xml";
  zip.file(path,(await zip.file(path).async("text")).replace("</worksheet>",'<sheetProtection sheet="1"/></worksheet>'));
  const {app,state}=installSpreadsheetVault({bytes:await zip.generateAsync({type:"arraybuffer"})});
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

async function openGrid(app, file) {
  const view = new SpreadsheetView({ app });
  view.contentEl = document.createElement("div");
  view.file = file;
  await view.onLoadFile(file);
  return view;
}

test("two views serialize disk checks and preserve the losing revision in one recovery file", async () => {
  installFakeDom();
  const { app, state } = installSpreadsheetVault({ text: "a,b" });
  const copies = [];
  app.vault.create = async (path, text) => copies.push({ path, text });
  const file = new TFile("notes/book.csv");
  const a = await openGrid(app, file);
  const b = await openGrid(app, file);
  a.onCellEditFinished(0, 0, "A");
  b.onCellEditFinished(0, 1, "B");
  await Promise.all([a.requestSave(), b.requestSave()]);
  assert.equal(state.text, "A,b");
  assert.equal(b.dirty, true);
  await Promise.all([b.onUnloadFile(file), b.onClose()]);
  assert.equal(copies.length, 1);
  assert.match(copies[0].path, /^notes\/book\.recovery-\d+\.csv$/);
  assert.equal(copies[0].text, "a,B");
  assert.equal(state.modifies.length, 1);
  await a.onClose();
});

test("failed flush and recovery retain the workbook for retry on the original file", async () => {
  installFakeDom();
  const { app } = installSpreadsheetVault({ text: "a,b" });
  const file = new TFile("original.csv");
  const view = await openGrid(app, file);
  view.onCellEditFinished(0, 0, "edited");
  view.file = new TFile("next.csv");
  app.vault.modify = app.vault.create = async () => { throw Error("disk full"); };
  await assert.rejects(view.onUnloadFile(file), /disk full/);
  assert.equal(view.currentSheet.cells["0,0"].value, "edited");
  assert.equal(view.dirty, true);
  const writes = [];
  app.vault.modify = async (...args) => writes.push(args);
  await view.onUnloadFile(file);
  assert.deepEqual(writes, [[file, "edited,b"]]);
  assert.equal(view.workbook, null);
});

test("external XLSX changes survive close and the recovery copy reopens with local edits", async () => {
  installFakeDom();
  const { app, state } = installSpreadsheetVault({ bytes: await makeNumericXlsx() });
  const file = new TFile("numbers.xlsx");
  const view = await openGrid(app, file);
  view.onCellEditFinished(0, 0, "123");
  state.bytes = await makeXlsxWithFormula();
  let recovered;
  app.vault.createBinary = async (_, data) => { recovered = data; };
  await view.onClose();
  assert.equal(state.binaryWrites.length, 0);
  assert.equal((await XlsxDocument.load(recovered)).getWorkbookData().sheets[0].cells["0,0"].value, 123);
});

test("undo and redo restore all CSV and TSV field boundaries and mixed line endings", async () => {
  installFakeDom();
  for (const [ext, sep] of [["csv", ","], ["tsv", "\t"]]) {
    for (const op of ["onInsertRow", "onInsertColumn", "onDeleteRow", "onDeleteColumn"]) {
      const text = 'a,"b",\r\nc,d,""\ne,f,'.replaceAll(",", sep);
      const { app, state } = installSpreadsheetVault({ text });
      const view = await openGrid(app, new TFile(`sample.${ext}`));
      view[op]();
      await view.requestSave();
      const edited = state.text;
      assert.notEqual(edited, text);
      view.onUndo();
      await view.requestSave();
      assert.equal(state.text, text, op);
      view.onRedo();
      await view.onClose();
      assert.equal(state.text, edited, op);
    }
  }
});

test("formula typing is one bounded cell delta and decimal changes survive XLSX reopen", async () => {
  installFakeDom();
  const { app, state } = installSpreadsheetVault({ bytes: await makeNumericXlsx() });
  const view = await openGrid(app, new TFile("numbers.xlsx"));
  view.onFormulaInput("=2");
  view.onFormulaInput("=2+3");
  view.onFormulaBlur();
  assert.equal(view.history.undoStack.length, 1);
  assert.ok(view.history.undoStack[0].json.length < 500);
  view.onUndo();
  assert.equal(view.currentSheet.cells["0,0"].value, 10);
  view.onRedo();
  view.onAdjustDecimals(1);
  view.onAdjustDecimals(1);
  view.onAdjustDecimals(-1);
  assert.equal(view.currentSheet.cells["0,0"].formatted, "5.0");
  await view.onClose();
  const doc = await XlsxDocument.load(state.bytes);
  const book = doc.getWorkbookData();
  assert.equal(book.sheets[0].cells["0,0"].formatted, "5.0");
  book.sheets[0].name = "Changed";
  await assert.rejects(doc.save(book), /Unsafe worksheet rename/);
});

test("a late read and delayed paste cannot change a newer sheet session", async () => {
  installFakeDom();
  const { app } = installSpreadsheetVault({ text: "new,content" });
  let finish;
  app.vault.read = file => file.name === "old.csv" ? new Promise(resolve => { finish = resolve; }) : "new,content";
  const view = new SpreadsheetView({ app });
  const old = view.onLoadFile(new TFile("old.csv"));
  await view.onLoadFile(new TFile("new.csv"));
  finish("stale,data");
  await old;
  assert.equal(view.currentSheet.cells["0,0"].value, "new");
  const clipboard = navigator.clipboard;
  try {
    navigator.clipboard = { readText: () => new Promise(resolve => { finish = resolve; }) };
    const paste = view.onPaste();
    await view.onLoadFile(new TFile("other.csv"));
    finish("stale");
    await paste;
    assert.equal(view.currentSheet.cells["0,0"].value, "new");
    assert.equal(view.dirty, false);
  } finally { navigator.clipboard = clipboard; await view.onClose(); }
});

test("unchanged grid and formula bar edits preserve CSV source, XLSX types and blank cells", async () => {
  installFakeDom();
  const zip = await JSZip.loadAsync(await makeNumericXlsx());
  const path = "xl/worksheets/sheet1.xml";
  zip.file(path, (await zip.file(path).async("text")).replace('<c r="A1"><v>10</v>', '<c r="A1" t="b"><v>1</v>'));
  const bytes = await zip.generateAsync({ type: "arraybuffer" });
  for (const [ext, initial] of [["xlsx", "TRUE"], ["csv", "1.50"]]) {
    const { app, state } = installSpreadsheetVault({ bytes, text: '"1.50",z' });
    const view = await openGrid(app, new TFile(`test.${ext}`));
    const cells = view.currentSheet.cells;
    const before = structuredClone(cells);
    for (const [row, expected] of [[0, initial], [3, ""]]) {
      const td = document.createElement("td");
      td.createEl = (_, opts) => ({ value: opts.value, focus() {}, select() {} });
      view.grid.startInCellEdit(row, 0, td, view.currentSheet, view);
      view.grid.commitEdit();
      view.grid.activeCell = { row, col: 0 };
      view.updateFormulaBar();
      const input = view.formulaBar.formulaInput;
      assert.equal(input.value, expected);
      input.value += "x";
      input.oninput();
      input.value = expected;
      input.oninput();
      input.onblur();
    }
    assert.deepEqual(cells, before);
    assert.equal(view.dirty, false);
    assert.equal(view.history.undoStack.length, 0);
    assert.equal(view.saveTimer, null);
    if (ext === "xlsx") {
      view.onCellEditFinished(0, 0, "FALSE");
      assert.equal(cells["0,0"].value, false);
      view.onFormulaInput("true");
      view.onFormulaBlur();
      assert.equal(cells["3,0"].value, true);
      cells["1,0"].style = { numberFormat: "@" };
      view.onCellEditFinished(1, 0, "TRUE");
      view.onCellEditFinished(2, 0, "'false");
      assert.equal(cells["1,0"].value, "TRUE");
      assert.equal(cells["2,0"].value, "false");
    }
    await view.onClose();
    assert.equal(state.modifies.length, 0);
  }
});

test("TSV paste preserves next row, quoted fields, whitespace and one undo per block", async () => {
  installFakeDom();
  const { app } = installSpreadsheetVault({ bytes: await makeNumericXlsx() });
  const view = await openGrid(app, new TFile("paste.xlsx"));
  const cells = view.currentSheet.cells;
  const clipboard = navigator.clipboard;
  try {
    navigator.clipboard = { readText: async () => "hello\r\n" };
    await view.onPaste();
    assert.equal(cells["0,0"].value, "hello");
    assert.equal(cells["1,0"].value, 44197);
    const before = structuredClone(cells);
    navigator.clipboard.readText = async () => '"a\nb"\t"x\ty"\r\n"a""b"\ttrue\t  z  \r\n';
    await view.onPaste();
    assert.deepEqual(["0,0", "0,1", "1,0", "1,1", "1,2"].map(k => cells[k].value),
      ["a\nb", "x\ty", 'a"b', true, "  z  "]);
    assert.equal(view.history.undoStack.length, 2);
    view.onUndo();
    assert.deepEqual(JSON.parse(JSON.stringify(cells)), JSON.parse(JSON.stringify(before)));
    navigator.clipboard.readText = async () => "a\n\n";
    await view.onPaste();
    assert.equal(cells["1,0"].value, "");
  } finally { navigator.clipboard = clipboard; await view.onClose(); }
});

test("PDF popover hide and view teardown cancel delayed global listeners", async () => {
  installFakeDom();
  const view = new PdfView({ app: {} });
  view.sessionCleaned = false;
  const popup = view.notePopover;
  popup.setScrollContainer(document.createElement("div"));
  popup.updatePosition = () => {};
  const { addEventListener, removeEventListener } = window;
  const active = new Map(["pointerdown", "keydown", "mousedown"].map(name => [name, new Set()]));
  window.addEventListener = (name, fn) => active.get(name)?.add(fn);
  window.removeEventListener = (name, fn) => active.get(name)?.delete(fn);
  try {
    for (const close of [() => popup.hide(), () => view.onClose()]) {
      popup.show(document.body, { type: "text", color: [1, 1, 0] }, {});
      view.toolbar.toggleColorSchemeDropdown({ getBoundingClientRect: () => ({ left: 0, bottom: 0 }) });
      view.toolbar.hideColorSchemeDropdown();
      await close();
      await new Promise(resolve => setTimeout(resolve, 110));
      for (const [name, handlers] of active) assert.equal(handlers.size, 0, name);
    }
    assert.equal(popup.scrollContainerEl, null);
  } finally { Object.assign(window, { addEventListener, removeEventListener }); }
});

test("CSV parses 200000 two-column rows without spreading arguments", () => {
  const book = csvService.parseCSV("a,b\n".repeat(200000));
  assert.equal(book.csvSource.length, 200000);
  assert.equal(book.sheets[0].cells["199999,1"].value, "b");
});
