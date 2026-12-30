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
// @xmldom/xmldom does not implement querySelector; the DOCX parser falls back
// to it only for local-name lookups. Provide a minimal shim for the tests.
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
  if (!proto.querySelectorAll) {
    proto.querySelectorAll = function (selector) {
      const out = [];
      for (const name of String(selector).split(",").map((s) => s.trim()).filter(Boolean)) {
        const found = this.getElementsByTagName(name);
        for (let i = 0; i < (found?.length ?? 0); i++) out.push(found[i]);
      }
      return out;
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

// ---------------------------------------------------------------------------
// XLSX: patch-based save keeps everything outside the edited cells
// ---------------------------------------------------------------------------

async function makeXlsxFixture() {
  const zip = new JSZip();
  zip.file("[Content_Types].xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>`);
  zip.file("_rels/.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
  zip.file("xl/workbook.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <workbookPr date1904="1"/>
  <bookViews><workbookView activeTab="0" windowWidth="16000"/></bookViews>
  <sheets><sheet name="Data" sheetId="7" r:id="rId1"/></sheets>
  <definedNames><definedName name="Rates">Data!$A$1:$A$3</definedName></definedNames>
  <calcPr calcId="123"/>
</workbook>`);
  zip.file("xl/_rels/workbook.xml.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/></Relationships>`);
  zip.file("xl/theme/theme1.xml", `<?xml version="1.0" encoding="UTF-8"?><a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Custom"/>`);
  zip.file("xl/styles.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles><dxfs count="2"><dxf><font><b/></font></dxf><dxf><fill><patternFill patternType="solid"/></fill></dxf></dxfs></styleSheet>`);
  zip.file("xl/sharedStrings.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1" uniqueCount="1"><si><r><t>Rich</t></r><r><t xml:space="preserve"> text</t></r></si></sst>`);
  zip.file("xl/worksheets/sheet1.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetViews><sheetView workbookViewId="0"><pane ySplit="1" state="frozen"/></sheetView></sheetViews>
  <cols><col min="1" max="2" width="12.5" customWidth="1" hidden="1"/><col min="3" max="3" width="9" style="2"/></cols>
  <sheetData>
    <row r="1" ht="20" customHeight="1" hidden="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="str"><f>CONCAT("a","b")</f><v>ab</v></c><c r="C1" t="e"><f>1/0</f><v>#DIV/0!</v></c></row>
    <row r="2" spans="1:3"><c r="A2"><v>44197</v></c></row>
    <row r="5" hidden="1"/>
  </sheetData>
  <mergeCells count="1"><mergeCell ref="A3:B3"/></mergeCells>
  <pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>
</worksheet>`);
  return zip.generateAsync({ type: "arraybuffer", compression: "DEFLATE" });
}

test("xlsx patch preserves workbook/rels/theme/hidden/rich strings & formula cache types", async () => {
  const bytes = await makeXlsxFixture();
  const doc = await XlsxDocument.load(bytes);
  assert.equal(doc.isReadOnly(), false, JSON.stringify(doc.getReadOnlyReasons()));
  const wb = doc.getWorkbookData();
  assert.equal(wb.date1904, true);
  const sheet = wb.sheets[0];
  assert.equal(sheet.cells["0,0"].value, "Rich text");
  assert.equal(sheet.cells["0,1"].value, "ab");
  assert.equal(sheet.cells["0,1"].formula, '=CONCAT("a","b")');
  assert.equal(sheet.cells["0,2"].value, "#DIV/0!");
  assert.equal(sheet.cells["1,0"].value, 44197);
  assert.ok(sheet.cells["1,0"].formatted);

  // edit only one cell
  sheet.cells["1,1"] = { value: "New text" };
  const out = await doc.save(wb);
  const zip = await JSZip.loadAsync(out);
  const wbXml = await zip.file("xl/workbook.xml").async("text");
  assert.match(wbXml, /date1904="1"/);
  assert.match(wbXml, /<definedName name="Rates">Data!\$A\$1:\$A\$3<\/definedName>/);
  assert.match(wbXml, /<workbookView activeTab="0"/);
  assert.match(wbXml, /<sheet name="Data" sheetId="7" r:id="rId1"\/>/);
  const rels = await zip.file("xl/_rels/workbook.xml.rels").async("text");
  assert.match(rels, /theme\/theme1\.xml/);
  const ws = await zip.file("xl/worksheets/sheet1.xml").async("text");
  assert.match(ws, /hidden="1"/, "row hidden preserved");
  {
    const colTag = ws.match(/<col [^>]*min="1"[^>]*>/)[0];
    assert.match(colTag, /hidden="1"/, "hidden col preserved");
    assert.match(colTag, /width="12.5"/);
  }
  assert.match(ws, /<pane ySplit="1" state="frozen"\/>/);
  assert.match(ws, /<pageMargins/);
  assert.match(ws, /<c r="B1" t="str"><f>CONCAT\("a","b"\)<\/f><v>ab<\/v><\/c>/);
  assert.match(ws, /<c r="C1" t="e"><f>1\/0<\/f><v>#DIV\/0!<\/v><\/c>/);
  assert.match(ws, /<row r="1"[^>]*hidden="1"/);
  assert.match(ws, /<row r="5" hidden="1"\/>/);
  assert.match(ws, /<mergeCell ref="A3:B3"\/>/);
  assert.match(ws, /<c r="B2" t="s"><v>1<\/v><\/c>/, "new shared string appended");
  const sst = await zip.file("xl/sharedStrings.xml").async("text");
  assert.match(sst, /<r><t>Rich<\/t><\/r><r><t xml:space="preserve"> text<\/t><\/r>/, "rich text preserved");
  assert.match(sst, /<si><t>New text<\/t><\/si>/);
  const styles = await zip.file("xl/styles.xml").async("text");
  assert.match(styles, /<cellStyle name="Normal" xfId="0" builtinId="0"\/>/);
  assert.match(styles, /<dxfs count="2">/);
  assert.match(styles, /<cellStyleXfs count="1">/);
});

test("xlsx refuses to save workbooks with shared formulas or chart sheets (read-only)", async () => {
  // Shared formulas cannot be patched cell-by-cell without losing the master.
  {
    const zip = await JSZip.loadAsync(await makeXlsxFixture());
    const ws = await zip.file("xl/worksheets/sheet1.xml").async("text");
    zip.file(
      "xl/worksheets/sheet1.xml",
      ws.replace(
        '<c r="A2"><v>44197</v></c>',
        '<c r="A2"><f t="shared" ref="A2:A3" si="0">A1+1</f><v>2</v></c><c r="A3"><f t="shared" si="0"/><v>3</v></c>',
      ),
    );
    const doc = await XlsxDocument.load(await zip.generateAsync({ type: "arraybuffer" }));
    assert.equal(doc.isReadOnly(), true);
    assert.ok(
      doc.getReadOnlyReasons().some((r) => /shared|共享/i.test(r)),
      `shared formula reason, got: ${JSON.stringify(doc.getReadOnlyReasons())}`,
    );
    await assert.rejects(() => doc.save(doc.getWorkbookData()), /read-only/i);
  }

  // Chart sheets live outside the cell/worksheet model.
  {
    const zip = await JSZip.loadAsync(await makeXlsxFixture());
    zip.file(
      "xl/chartsheets/sheet1.xml",
      `<?xml version="1.0"?><chartsheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>`,
    );
    const rels = await zip.file("xl/_rels/workbook.xml.rels").async("text");
    zip.file(
      "xl/_rels/workbook.xml.rels",
      rels.replace("worksheets/sheet1.xml", "chartsheets/sheet1.xml"),
    );
    const doc = await XlsxDocument.load(await zip.generateAsync({ type: "arraybuffer" }));
    assert.equal(doc.isReadOnly(), true);
    assert.ok(
      doc.getReadOnlyReasons().some((r) => /chart|图表/i.test(r)),
      `chart sheet reason, got: ${JSON.stringify(doc.getReadOnlyReasons())}`,
    );
    await assert.rejects(() => doc.save(doc.getWorkbookData()), /read-only/i);
  }
});

// ---------------------------------------------------------------------------
// CSV / TSV: identifiers, precision, delimiter, EOL and raw round-trips
// ---------------------------------------------------------------------------

test("parseNumericCell keeps identifiers and lossy numbers as text", () => {
  const { parseNumericCell } = csvService;
  assert.equal(parseNumericCell("42"), 42);
  assert.equal(parseNumericCell("-3.5"), -3.5);
  assert.equal(parseNumericCell("1.50"), 1.5);
  assert.equal(parseNumericCell("1e6"), 1000000);

  // Leading zeros / plus / whitespace look like identifiers.
  assert.equal(parseNumericCell("00123"), null);
  assert.equal(parseNumericCell("+86"), null);
  assert.equal(parseNumericCell(" 42"), null);
  assert.equal(parseNumericCell("42 "), null);
  // More than 15 significant digits or beyond 2^53 lose precision as a double.
  assert.equal(parseNumericCell("1234567890123456"), null);
  assert.equal(parseNumericCell("9007199254740993"), null);
  // Not numbers at all.
  assert.equal(parseNumericCell("NaN"), null);
  assert.equal(parseNumericCell("1,5"), null);
  assert.equal(parseNumericCell(""), null);
});

test("csv/tsv round-trip preserves raw fields, delimiter, CRLF/LF and trailing newline", () => {
  const { parseCSV, serializeCSV } = csvService;
  const source = 'id,amount,note\r\n00123,1.50,"a,b"\r\n9007199254740993,hello,"line1\nline2"\r\n';
  const wb = parseCSV(source, ",");
  const sheet = wb.sheets[0];
  assert.equal(sheet.cells["1,0"].value, "00123", "identifier stays text");
  assert.equal(sheet.cells["1,0"].raw, "00123");
  assert.equal(sheet.cells["1,1"].value, 1.5);
  assert.equal(sheet.cells["1,1"].formatted, "1.50");
  assert.equal(sheet.cells["2,0"].value, "9007199254740993");
  assert.equal(wb.csvDelimiter, ",");
  assert.equal(wb.csvEol, "\r\n");
  assert.equal(wb.csvTrailingNewline, true);

  // Unedited workbook serializes byte-for-byte back to the original text.
  assert.equal(serializeCSV(wb, wb.csvDelimiter), source);

  // Editing one field keeps untouched raw fields/quoting and the CRLF EOL.
  sheet.cells["1,1"] = { value: 7, formatted: "7" };
  const edited = serializeCSV(wb, wb.csvDelimiter);
  assert.equal(
    edited,
    'id,amount,note\r\n00123,7,"a,b"\r\n9007199254740993,hello,"line1\nline2"\r\n',
  );
  assert.equal(edited.endsWith("\r\n"), true, "trailing newline preserved");

  // LF without trailing newline stays LF without trailing newline.
  const lf = "a\tb\n1\t2";
  const tsv = parseCSV(lf, "\t");
  assert.equal(tsv.csvDelimiter, "\t");
  assert.equal(tsv.csvEol, "\n");
  assert.equal(tsv.csvTrailingNewline, false);
  assert.equal(serializeCSV(tsv, tsv.csvDelimiter), lf);

  // Semicolon delimiter survives an explicit round-trip even with commas in fields.
  const semiSource = "name;qty\r\nwidget, large;2\r\n";
  const semi = parseCSV(semiSource, ";");
  assert.equal(semi.csvDelimiter, ";");
  assert.equal(serializeCSV(semi, semi.csvDelimiter), semiSource);
});

// ---------------------------------------------------------------------------
// DOCX: unsupported structures make the document read-only
// ---------------------------------------------------------------------------

async function makeDocx(bodyXml) {
  const zip = new JSZip();
  zip.file(
    "[Content_Types].xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`,
  );
  zip.file(
    "_rels/.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`,
  );
  zip.file(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>${bodyXml}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body></w:document>`,
  );
  return zip.generateAsync({ type: "arraybuffer", compression: "DEFLATE" });
}

test("docx opens read-only when saving would drop unsupported structures", async () => {
  // Plain paragraphs are representable and stay editable.
  {
    const clean = await DocxDocument.load(
      await makeDocx('<w:p><w:r><w:t>Hello</w:t></w:r></w:p>'),
    );
    assert.equal(clean.isReadOnly(), false, JSON.stringify(clean.getReadOnlyReasons()));
    assert.deepEqual(clean.getReadOnlyReasons(), []);
  }

  // Hyperlinks, bookmarks, tracked changes and content controls are not in the
  // ProseMirror round-trip subset: opening read-only protects the source.
  for (const [label, body, pattern] of [
    ["hyperlink", '<w:p><w:hyperlink r:id="rId9"><w:r><w:t>link</w:t></w:r></w:hyperlink></w:p>', /hyperlink/i],
    ["bookmark", '<w:p><w:bookmarkStart w:id="0" w:name="a"/><w:r><w:t>x</w:t></w:r><w:bookmarkEnd w:id="0"/></w:p>', /bookmark/i],
    ["tracked change", '<w:p><w:r><w:t>x</w:t></w:r><w:ins w:id="1" w:author="a"><w:r><w:t>y</w:t></w:r></w:ins></w:p>', /tracked/i],
    ["content control", '<w:sdt><w:sdtContent><w:p><w:r><w:t>x</w:t></w:r></w:p></w:sdtContent></w:sdt>', /content control/i],
  ]) {
    const doc = await DocxDocument.load(await makeDocx(body));
    assert.equal(doc.isReadOnly(), true, `${label} must open read-only`);
    assert.ok(
      doc.getReadOnlyReasons().some((r) => pattern.test(r)),
      `${label}: got ${JSON.stringify(doc.getReadOnlyReasons())}`,
    );
  }
});

// ---------------------------------------------------------------------------
// Save queue: serialized writes, rejected writes keep dirty, edits during save
// ---------------------------------------------------------------------------

function deferred() {
  let resolve;
  let reject;
  const promise = new Promise((res, rej) => {
    resolve = res;
    reject = rej;
  });
  return { promise, resolve, reject };
}

test("spreadsheet saves serialize, keep dirty on failure and retry cleanly", async () => {
  installFakeDom();
  const { parseCSV } = csvService;
  const file = new TFile("notes/data.csv");
  const writes = [];
  let failing = true;
  const app = {
    vault: {
      modify: async (_file, text) => {
        writes.push(text);
        if (failing) {
          failing = false;
          throw new Error("disk full");
        }
      },
      modifyBinary: async () => {},
    },
  };
  const view = new SpreadsheetView({ app });
  view.file = file;
  view.isCsv = true;
  view.workbook = parseCSV("a,b\r\n00123,x\r\n", ",");
  view.dirty = true;
  globalThis.__notices.length = 0;

  // First attempt fails: dirty must stay true so the next request retries.
  await view.requestSave();
  assert.equal(writes.length, 1);
  assert.equal(writes[0], "a,b\r\n00123,x\r\n");
  assert.equal(view.dirty, true, "failed write keeps the document dirty");
  assert.ok(globalThis.__notices.some((n) => n.message.includes("data.csv")));

  // Retry succeeds and only then clears dirty.
  await view.requestSave();
  assert.equal(writes.length, 2);
  assert.equal(view.dirty, false, "successful write clears dirty");
  assert.equal(writes[1], writes[0], "retry writes the same snapshot");
});

test("spreadsheet edits made while a write is in flight keep the document dirty", async () => {
  installFakeDom();
  const { parseCSV } = csvService;
  const file = new TFile("notes/data.csv");
  const writes = [];
  const gate = deferred();
  let first = true;
  const app = {
    vault: {
      read: async () => writes.at(-1),
      modify: (_file, text) => {
        writes.push(text);
        if (first) {
          first = false;
          return gate.promise;
        }
        return Promise.resolve();
      },
      modifyBinary: async () => {},
    },
  };
  const view = new SpreadsheetView({ app });
  view.file = file;
  view.isCsv = true;
  view.workbook = parseCSV("a,b\r\n1,2\r\n", ",");
  view.dirty = true;

  const pending = view.requestSave();
  // Let the queued save start and hit the slow vault write before editing.
  await new Promise((resolve) => setTimeout(resolve, 0));
  assert.equal(writes.length, 1, "first write is in flight");
  // Simulate an edit arriving while the first write is still in flight.
  view.scheduleSave();
  if (view.saveTimer) {
    clearTimeout(view.saveTimer);
    view.saveTimer = null;
  }
  gate.resolve();
  await pending;

  assert.equal(writes.length, 1);
  assert.equal(view.dirty, true, "edit during write must keep dirty");

  await view.requestSave();
  assert.equal(writes.length, 2, "follow-up save is serialized after the first write");
  assert.equal(view.dirty, false);
});

// ---------------------------------------------------------------------------
// PDF: preview bytes never clear dirty; only a completed write commits
// ---------------------------------------------------------------------------

test("pdf getBytes/serialize are non-committing; markSaved commits a successful write", async () => {
  const pdf = await PDFDocument.create();
  pdf.addPage([200, 200]);
  const original = await pdf.save();
  const adapter = await PdfDocumentAdapter.load(original);
  assert.equal(adapter.dirty, false);
  const cleanBytes = await adapter.getBytes();
  assert.equal(cleanBytes.byteLength, original.byteLength, "clean getBytes returns original bytes");
  assert.equal(adapter.dirty, false);

  adapter.setColorScheme({ id: "test", name: "Test", colors: [{ hex: "#123456", name: "Ink" }] });
  assert.equal(adapter.dirty, true);

  // Previewing / reloading PDF.js via getBytes must NOT commit the change.
  const preview = await adapter.getBytes();
  assert.ok(preview.byteLength > 0);
  assert.equal(adapter.dirty, true, "getBytes must not clear dirty");

  // Serializing for a disk write must NOT clear dirty either; if the write
  // throws, the document stays dirty for the next attempt.
  const serialized = await adapter.serialize();
  assert.equal(adapter.dirty, true, "serialize must not clear dirty");
  const retry = await adapter.serialize();
  assert.equal(adapter.dirty, true, "retryable while dirty");

  // Only markSaved() after the bytes hit disk commits the save state.
  adapter.markSaved(retry);
  assert.equal(adapter.dirty, false, "markSaved clears dirty");
  assert.ok(serialized.byteLength > 0);
});

// ---------------------------------------------------------------------------
// P0-02: sheets created in-session must survive subsequent saves
// ---------------------------------------------------------------------------

test("xlsx new sheet saved once can be edited and renamed and saved again", async () => {
  const doc = await XlsxDocument.load(await makeXlsxFixture());
  const wb = doc.getWorkbookData();
  wb.sheets.push({
    id: "sheet_added",
    name: "New",
    cells: { "0,0": { value: 11 } },
    rowCount: 40,
    colCount: 26,
    colWidths: {},
    rowHeights: {},
  });
  const first = await doc.save(wb);
  const zip1 = await JSZip.loadAsync(first);
  const newSheetPath = "xl/worksheets/sheet2.xml";
  assert.ok(zip1.file(newSheetPath), "first save writes the new worksheet part");
  assert.match(await zip1.file(newSheetPath).async("text"), /<c r="A1"><v>11<\/v><\/c>/);

  // Same session: edit the created sheet, rename it, then save again.
  const wb2 = doc.getWorkbookData();
  const added = wb2.sheets[1];
  assert.equal(added.cells["0,0"].value, 11);
  added.cells["0,0"] = { value: 22 };
  added.cells["1,0"] = { value: "Hello" };
  added.name = "Renamed";
  const second = await doc.save(wb2);

  const zip2 = await JSZip.loadAsync(second);
  const wbXml = await zip2.file("xl/workbook.xml").async("text");
  assert.match(wbXml, /<sheet name="Renamed"/, "renamed sheet persisted");
  assert.doesNotMatch(wbXml, /<sheet name="New"/, "stale sheet name replaced");
  const ws2 = await zip2.file(newSheetPath).async("text");
  assert.match(ws2, /<c r="A1"><v>22<\/v><\/c>/, "second save writes the edited value");
  assert.doesNotMatch(ws2, /<v>11<\/v>/, "stale value is not kept");
  assert.match(ws2, /<c r="A2" t="s"><v>\d+<\/v><\/c>/, "new string cell written");

  // Reopen the final bytes: the second sheet is intact with both edits.
  const reopened = await XlsxDocument.load(second);
  const rwb = reopened.getWorkbookData();
  assert.deepEqual(rwb.sheets.map((s) => s.name), ["Data", "Renamed"]);
  assert.equal(rwb.sheets[1].cells["0,0"].value, 22);
  assert.equal(rwb.sheets[1].cells["1,0"].value, "Hello");
  assert.equal(reopened.isReadOnly(), false);
});

test("xlsx save fails loudly when a worksheet original part is missing", async () => {
  const doc = await XlsxDocument.load(await makeXlsxFixture());
  // Simulate the state the previous code silently skipped: workbook.xml still
  // lists the sheet but no editable worksheet DOM is registered for it.
  doc.originalWsDocs.clear();
  await assert.rejects(() => doc.save(doc.getWorkbookData()), /worksheet part.*missing/i);
});

// ---------------------------------------------------------------------------
// P0-03: XLSX only rewrites dirty cells; untouched OOXML stays verbatim
// ---------------------------------------------------------------------------

async function makeXlsxWithOpaqueCells() {
  const zip = await JSZip.loadAsync(await makeXlsxFixture());
  const ws = await zip.file("xl/worksheets/sheet1.xml").async("text");
  const sheetData = `<sheetData>
    <row r="1" ht="20" customHeight="1"><c r="A1" t="inlineStr"><is><r><rPr><b/></rPr><t>Bold</t></r><r><t xml:space="preserve"> tail</t></r></is></c><c r="B1" t="e"><v>#N/A</v></c><c r="C1"><v>5</v></c></row>
    <row r="2"><c r="A2" s="1"><v>1</v></c></row>
  </sheetData>`;
  zip.file("xl/worksheets/sheet1.xml", ws.replace(/<sheetData>[\s\S]*?<\/sheetData>/, sheetData));
  return zip.generateAsync({ type: "arraybuffer", compression: "DEFLATE" });
}

test("xlsx editing one cell preserves untouched inline rich text and static error cells", async () => {
  const doc = await XlsxDocument.load(await makeXlsxWithOpaqueCells());
  assert.equal(doc.isReadOnly(), false, JSON.stringify(doc.getReadOnlyReasons()));
  const wb = doc.getWorkbookData();
  const sheet = wb.sheets[0];
  assert.equal(sheet.cells["0,0"].value, "Bold");
  assert.equal(sheet.cells["0,1"].value, "#N/A");

  // Only add D1; A1 (inlineStr rich text) and B1 (static error, no formula) are untouched.
  sheet.cells["0,3"] = { value: "Edited" };
  const out = await doc.save(wb);
  const zip = await JSZip.loadAsync(out);
  const ws = await zip.file("xl/worksheets/sheet1.xml").async("text");

  assert.match(
    ws,
    /<c r="A1" t="inlineStr"><is><r><rPr><b\/><\/rPr><t>Bold<\/t><\/r><r><t xml:space="preserve"> tail<\/t><\/r><\/is><\/c>/,
    "inlineStr runs and bold run properties preserved verbatim",
  );
  assert.match(ws, /<c r="B1" t="e"><v>#N\/A<\/v><\/c>/, "static error cell stays t=\"e\", not shared string");
  assert.match(ws, /<c r="C1"><v>5<\/v><\/c>/);
  assert.match(ws, /<c r="D1" t="s"><v>\d+<\/v><\/c>/, "edited cell written");
  const sst = await zip.file("xl/sharedStrings.xml").async("text");
  assert.doesNotMatch(sst, /Bold/, "untouched inline string is not duplicated into shared strings");

  // The untouched row 2 cell keeps its style reference verbatim.
  const reopened = await XlsxDocument.load(out);
  assert.equal(reopened.getWorkbookData().sheets[0].cells["0,3"].value, "Edited");
});

// ---------------------------------------------------------------------------
// P0-03: DOCX preserves untouched paragraphs; unsupported edits go read-only
// ---------------------------------------------------------------------------

test("docx opens read-only for paragraph/run properties the editor cannot round-trip", async () => {
  for (const [label, body, pattern] of [
    [
      "keepNext",
      '<w:p><w:pPr><w:keepNext/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>',
      /keepNext/i,
    ],
    [
      "spacing before",
      '<w:p><w:pPr><w:spacing w:before="240"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>',
      /spacing.*before/i,
    ],
    [
      "caps",
      '<w:p><w:r><w:rPr><w:caps/></w:rPr><w:t>x</w:t></w:r></w:p>',
      /caps/i,
    ],
    [
      "non-roundtripping indent",
      '<w:p><w:pPr><w:ind w:left="360"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>',
      /indent/i,
    ],
    [
      "underline style",
      '<w:p><w:r><w:rPr><w:u w:val="double"/></w:rPr><w:t>x</w:t></w:r></w:p>',
      /w:u/i,
    ],
    [
      "table borders",
      '<w:tbl><w:tblPr><w:tblBorders><w:bottom w:val="single" w:sz="4" w:color="000000"/></w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>x</w:t></w:r></w:p></w:tc></w:tr></w:tbl>',
      /table property/i,
    ],
  ]) {
    const doc = await DocxDocument.load(await makeDocx(body));
    assert.equal(doc.isReadOnly(), true, `${label} must open read-only`);
    assert.ok(
      doc.getReadOnlyReasons().some((r) => pattern.test(r)),
      `${label}: got ${JSON.stringify(doc.getReadOnlyReasons())}`,
    );
  }
});

test("docx editing one paragraph reuses the original XML of untouched paragraphs", async () => {
  const docxDomain = await loadSource("vendor/office-suite/src/domain/docx/index.ts");
  const schema = docxDomain.docxSchema;
  const bodyXml = [
    '<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:rStyle w:val="CodeChar"/></w:rPr><w:t>Keep me</w:t></w:r></w:p>',
    '<w:p><w:r><w:t>Edit me</w:t></w:r></w:p>',
  ].join("");
  const doc = await DocxDocument.load(await makeDocx(bodyXml));
  assert.equal(doc.isReadOnly(), false, JSON.stringify(doc.getReadOnlyReasons()));

  const pmDoc = await docxDomain.docxToProseMirrorDoc(doc);
  const blocks = [];
  pmDoc.forEach((node) => blocks.push(node));
  assert.equal(blocks.length, 2);
  const editedSecond = schema.nodes.paragraph.create(
    blocks[1].attrs,
    schema.text("Changed text"),
  );
  // Keep the first paragraph node object identical (as ProseMirror does for
  // untouched blocks) and replace only the second paragraph.
  const nextDoc = schema.nodes.doc.create(null, [blocks[0], editedSecond]);
  const bodyChildren = docxDomain.proseMirrorDocToDocxBody(doc, nextDoc);
  const saved = await doc.save(bodyChildren);

  const zip = await JSZip.loadAsync(saved);
  const documentXml = await zip.file("word/document.xml").async("text");
  assert.match(documentXml, /<w:t>Keep me<\/w:t>/, "untouched paragraph text kept verbatim");
  assert.match(documentXml, /<w:rStyle w:val="CodeChar"\/>/, "original run style kept");
  assert.match(documentXml, /<w:jc w:val="center"\/>/, "original paragraph alignment kept");
  const firstParagraph = documentXml.slice(documentXml.indexOf("<w:p>"), documentXml.indexOf("Keep me"));
  assert.doesNotMatch(
    firstParagraph,
    /Courier New/,
    "untouched paragraph is imported verbatim instead of rebuilt from marks",
  );
  assert.match(documentXml, /Changed text/);
});

// ---------------------------------------------------------------------------
// P0-04: real spreadsheet view edit paths keep identifiers/raw text
// ---------------------------------------------------------------------------

test("spreadsheet view edit paths keep identifiers and raw input when serialized", async () => {
  installFakeDom();
  const { parseCSV, serializeCSV } = csvService;
  const file = new TFile("notes/data.csv");
  const app = {
    vault: {
      read: async () => "id,value,note\r\n1,a,first\r\n2,b,second\r\n",
      modify: async () => {},
      modifyBinary: async () => {},
    },
  };
  const view = new SpreadsheetView({ app });
  view.file = file;
  await view.onLoadFile(file);
  assert.equal(view.isCsv, true);
  assert.equal(view.readOnly, false);

  // Cell edit path: identifiers and values beyond 2^53 stay text.
  view.onCellEditFinished(1, 0, "000123");
  view.onCellEditFinished(1, 1, "9007199254740993");
  // Formula bar path on a numeric-looking value must keep the typed "1.50".
  view.grid.activeCell = { row: 1, col: 2 };
  view.onFormulaInput("1.50");
  // Paste path on a fresh row.
  view.grid.activeCell = { row: 2, col: 0 };
  globalThis.navigator.clipboard = { readText: async () => "000777\t9007199254740999\t2.500" };
  await view.onPaste();
  if (view.saveTimer) {
    clearTimeout(view.saveTimer);
    view.saveTimer = null;
  }

  const sheet = view.workbook.sheets[0];
  assert.equal(sheet.cells["1,0"].value, "000123");
  assert.equal(sheet.cells["1,1"].value, "9007199254740993");
  assert.equal(sheet.cells["1,2"].value, 1.5);
  assert.equal(sheet.cells["2,0"].value, "000777");
  assert.equal(sheet.cells["2,1"].value, "9007199254740999");
  assert.equal(sheet.cells["2,2"].value, 2.5);

  const out = serializeCSV(view.workbook, view.workbook.csvDelimiter);
  assert.equal(
    out,
    "id,value,note\r\n000123,9007199254740993,1.50\r\n000777,9007199254740999,2.500\r\n",
    "serialized CSV preserves the exact user-entered text",
  );
  view.disposed = true;
});

test("csv delimiter detection ignores commas inside quoted fields and preserves empty fields/lines", () => {
  const { parseCSV, serializeCSV } = csvService;

  const semi = '"Company, Inc.";id\n"Acme, LLC";2\n';
  const wb = parseCSV(semi);
  assert.equal(wb.csvDelimiter, ";", "semicolon detected outside quotes");
  const sheet = wb.sheets[0];
  assert.equal(sheet.cells["0,0"].value, "Company, Inc.");
  assert.equal(sheet.cells["0,1"].value, "id");
  assert.equal(sheet.cells["1,0"].value, "Acme, LLC");
  assert.equal(sheet.cells["1,1"].value, 2);
  assert.equal(serializeCSV(wb, wb.csvDelimiter), semi, "two-column structure round-trips");

  for (const source of [
    "a,b,\r\n\r\n1,2,\r",
    "a,b,\n\n1,2,\n",
    "h1\th2\t\n1\t2\t",
  ]) {
    const parsed = parseCSV(source);
    assert.equal(serializeCSV(parsed, parsed.csvDelimiter), source, `round-trip: ${JSON.stringify(source)}`);
  }
});

// ---------------------------------------------------------------------------
// Severe: spreadsheet view must recompute readOnly per loaded file
// ---------------------------------------------------------------------------

test("spreadsheet view clears readOnly when switching from a restricted xlsx to a normal file", async () => {
  installFakeDom();
  // Restricted workbook: shared formula makes saving unsafe.
  const restrictedZip = await JSZip.loadAsync(await makeXlsxFixture());
  const ws = await restrictedZip.file("xl/worksheets/sheet1.xml").async("text");
  restrictedZip.file(
    "xl/worksheets/sheet1.xml",
    ws.replace(
      '<c r="A2"><v>44197</v></c>',
      '<c r="A2"><f t="shared" ref="A2:A3" si="0">A1+1</f><v>2</v></c><c r="A3"><f t="shared" si="0"/><v>3</v></c>',
    ),
  );
  const restrictedBytes = await restrictedZip.generateAsync({ type: "arraybuffer" });
  const normalBytes = await makeXlsxFixture();

  const restrictedFile = new TFile("notes/restricted.xlsx");
  const normalFile = new TFile("notes/normal.xlsx");
  const csvFile = new TFile("notes/data.csv");
  const app = {
    vault: {
      readBinary: async (file) =>
        file.path === restrictedFile.path ? restrictedBytes : normalBytes,
      read: async () => "a,b\n1,2\n",
      modify: async () => {},
      modifyBinary: async () => {},
    },
  };
  const view = new SpreadsheetView({ app });
  globalThis.__notices.length = 0;

  await view.onLoadFile(restrictedFile);
  assert.equal(view.readOnly, true, "restricted xlsx opens read-only");
  assert.equal(view.grid.readOnly, true);

  await view.onLoadFile(normalFile);
  assert.equal(view.readOnly, false, "normal xlsx is editable again");
  assert.equal(view.grid.readOnly, false, "grid receives the recomputed readOnly=false");

  await view.onLoadFile(restrictedFile);
  assert.equal(view.readOnly, true);
  await view.onLoadFile(csvFile);
  assert.equal(view.readOnly, false, "switching to CSV also clears readOnly");
  assert.equal(view.grid.readOnly, false);
  view.disposed = true;
});

// ---------------------------------------------------------------------------
// P0-05: external PDF sync shares the save queue / revision contract
// ---------------------------------------------------------------------------

async function makePdfBytes(pages = 1) {
  const pdf = await PDFDocument.create();
  for (let i = 0; i < pages; i++) pdf.addPage([200, 200]);
  return pdf.save();
}

function makePdfView(app, file, adapter) {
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
  return view;
}

test("pdf external sync keeps local dirty annotations and enters conflict handling", async () => {
  const original = await makePdfBytes(1);
  const incoming = await makePdfBytes(2);
  const file = new TFile("notes/paper.pdf");
  file.stat = { mtime: 10 };
  const app = {
    vault: {
      readBinary: async () => incoming.slice(0),
      modifyBinary: async () => {},
    },
  };
  const adapter = await PdfDocumentAdapter.load(original.slice(0));
  adapter.setColorScheme({ id: "c", name: "Custom", colors: [{ hex: "#112233", name: "Ink" }] });
  adapter.registerExistingAnnotation({
    id: "pending",
    type: "text",
    pageIndex: 0,
    rect: [10, 10, 30, 30],
    color: [1, 0.9, 0],
    contents: "pending",
  });
  assert.equal(adapter.dirty, true);

  const view = makePdfView(app, file, adapter);
  view.editRevision = 3;
  globalThis.__notices.length = 0;

  await view.reloadFromExternalSync();

  assert.equal(view.pdfDoc, adapter, "current document is kept");
  assert.equal(adapter.dirty, true, "dirty flag is not cleared");
  assert.deepEqual(
    adapter.getAllAnnotations().map((a) => a.id),
    ["pending"],
    "unsaved local annotations survive",
  );
  assert.equal(view.externalConflict?.path, file.path, "conflict recorded");
  assert.ok(
    globalThis.__notices.some((n) => /unsaved local edits|本地未保存/i.test(n.message)),
    `conflict notice shown, got ${JSON.stringify(globalThis.__notices.map((n) => n.message))}`,
  );
  assert.equal(view.pdfDoc.getPageCount(), 1, "external snapshot did not replace the document");
});

test("pdf external sync replaces a clean document, but not after an edit during the async read", async () => {
  const original = await makePdfBytes(1);
  const incoming = await makePdfBytes(2);
  const file = new TFile("notes/paper.pdf");
  file.stat = { mtime: 10 };
  let gate = null;
  let reads = 0;
  const app = {
    vault: {
      readBinary: async () => {
        reads++;
        if (gate) await gate.promise;
        return incoming.slice(0);
      },
      modifyBinary: async () => {},
    },
  };

  // Clean document: the incoming bytes replace the current document.
  {
    const adapter = await PdfDocumentAdapter.load(original.slice(0));
    const view = makePdfView(app, file, adapter);
    let oldDestroyed = false;
    view.pdfjsDoc = { destroy: async () => { oldDestroyed = true; } };
    view.toolbar = { setPageData() {}, updateSaveStatus() {}, dispose() {} };
    globalThis.__notices.length = 0;
    await view.reloadFromExternalSync();
    assert.notEqual(view.pdfDoc, adapter, "clean document reloaded");
    assert.equal(view.pdfDoc.getPageCount(), 2);
    assert.equal(oldDestroyed, true, "previous pdf.js document destroyed");
    assert.equal(view.externalConflict, null);
    assert.ok(globalThis.__notices.some((n) => /synchronized/i.test(n.message)));
  }

  // Local edit arrives while the external read is in flight: keep local doc.
  {
    const adapter = await PdfDocumentAdapter.load(original.slice(0));
    const view = makePdfView(app, file, adapter);
    view.editRevision = 1;
    gate = deferred();
    globalThis.__notices.length = 0;
    const pending = view.reloadFromExternalSync();
    // Wait until readBinary has started, then simulate a local edit.
    await new Promise((r) => setTimeout(r, 0));
    view.editRevision++;
    // A dirty document at the time of the check goes to conflict handling.
    adapter.setColorScheme({ id: "c2", name: "Custom", colors: [{ hex: "#abcdef", name: "Ink" }] });
    gate.resolve();
    await pending;
    assert.equal(view.pdfDoc, adapter, "in-flight edit prevents replacement");
    assert.equal(adapter.dirty, true);
    assert.equal(view.externalConflict?.path, file.path);
    gate = null;
    assert.ok(reads >= 2);
  }
});

test("pdf cleanupSession unsubscribes through vault.offref (real API, no __dispose)", async () => {
  const original = await makePdfBytes(1);
  const adapter = await PdfDocumentAdapter.load(original.slice(0));
  const file = new TFile("notes/paper.pdf");
  const offrefCalls = [];
  const ref = { id: "vault-modify-ref" };
  const app = {
    vault: {
      on: () => ref,
      offref: (r) => offrefCalls.push(r),
      readBinary: async () => new ArrayBuffer(0),
      modifyBinary: async () => {},
    },
  };
  const view = makePdfView(app, file, adapter);
  view.vaultModifyRef = ref;
  view.sessionCleaned = false;
  await view.cleanupSession(false);
  assert.deepEqual(offrefCalls, [ref], "vault.offref called with the registered ref");
  assert.equal(view.vaultModifyRef, null);
  assert.equal(view.sessionCleaned, true);
  assert.equal(view.pdfDoc, null);
});

test("XLSX unsupported names and functions retain Excel caches only until edited", async () => {
  installFakeDom();
  const zip = await JSZip.loadAsync(await makeXlsxFixture());
  const path = "xl/worksheets/sheet1.xml";
  zip.file("xl/workbook.xml", (await zip.file("xl/workbook.xml").async("text")).replace("Data!$A$1:$A$3", "Data!A1:A3"));
  const original = '<c r="B1"><f>SUM(Rates)</f><v>44197</v></c>';
  zip.file(path, (await zip.file(path).async("text"))
    .replace('<c r="B1" t="str"><f>CONCAT("a","b")</f><v>ab</v></c>', original)
    .replace('<v>#DIV/0!</v>', '<v>123</v>')
    .replace('</row>', '<c r="D1"><f>FUTUREFUNC(1)</f><v>42</v></c></row>'));
  let bytes = await zip.generateAsync({ type: "arraybuffer" });
  const view = new SpreadsheetView({ app: { vault: {
    readBinary: async () => bytes,
    modifyBinary: async (_, next) => { bytes = next; },
  } } });
  await view.onLoadFile(new TFile("names.xlsx"));
  const cells = view.currentSheet.cells;
  assert.equal(view.readOnly, false);
  assert.equal(cells["0,1"].value, 44197);
  assert.equal(cells["0,1"].formatted, "44197");
  assert.equal(cells["0,2"].value, "#DIV/0!");
  assert.equal(cells["0,3"].value, 42);
  view.onCellEditFinished(3, 0, "unrelated");
  await view.requestSave();
  assert.ok((await (await JSZip.loadAsync(bytes)).file(path).async("text")).includes(original));
  view.onCellEditFinished(0, 1, "=SUM(MissingName)");
  assert.equal(cells["0,1"].value, "#NAME?");
  view.onCellEditFinished(0, 1, "=SUM(Rates)");
  assert.equal(cells["0,1"].value, "#NAME?");
  view.onCellEditFinished(1, 1, "=UNKNOWNFUNC(1)");
  assert.equal(cells["1,1"].value, "#NAME?");
  await view.onClose();
});
