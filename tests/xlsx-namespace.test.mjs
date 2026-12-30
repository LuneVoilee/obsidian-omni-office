import test from "node:test";
import assert from "node:assert/strict";
import { createRequire } from "node:module";
import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";

const require = createRequire(import.meta.url);
const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const esbuild = require("esbuild");
const xmldom = require("@xmldom/xmldom");

const SPREADSHEETML_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

const tmp = mkdtempSync(path.join(tmpdir(), "omni-office-xlsx-"));
const outfile = path.join(tmp, "xlsx-namespace.cjs");
esbuild.buildSync({
  stdin: {
    contents: `
      export { installXlsxNamespaceFix, repairWorksheetNamespaces, repairStylesCellStyleXfs } from "./src/core/xlsx-namespace";
      export { XlsxDocument } from "./vendor/office-suite/src/infrastructure/spreadsheet/xlsx-document";
      export { default as JSZip } from "jszip";
    `,
    resolveDir: root,
    loader: "ts",
  },
  bundle: true,
  platform: "node",
  format: "cjs",
  target: "node20",
  logLevel: "error",
  outfile,
});
process.on("exit", () => rmSync(tmp, { recursive: true, force: true }));

const M = require(outfile);

function parseXml(xml) {
  return new xmldom.DOMParser().parseFromString(xml, "application/xml");
}

/**
 * Browser-like XMLSerializer: xmldom drops the null-namespace reset, while
 * real browsers serialize imported null-namespace elements as `xmlns=""`.
 */
class BrowserLikeXMLSerializer extends xmldom.XMLSerializer {
  serializeToString(node) {
    let xml = super.serializeToString(node);
    if (node && typeof node.getElementsByTagName === "function") {
      for (const tag of ["cols", "sheetData", "mergeCells"]) {
        const el = node.getElementsByTagName(tag)[0];
        if (el && !el.namespaceURI) {
          xml = xml.replace(new RegExp(`<${tag}(?=[\\s>])`), `<${tag} xmlns=""`);
        }
      }
    }
    return xml;
  }
}

async function makeFixture() {
  const zip = new M.JSZip();
  zip.file(
    "[Content_Types].xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
</Types>`
  );
  zip.file(
    "_rels/.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`
  );
  zip.file(
    "xl/workbook.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
</workbook>`
  );
  zip.file(
    "xl/_rels/workbook.xml.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`
  );
  zip.file(
    "xl/sharedStrings.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="2" uniqueCount="2"><si><t>Hello</t></si><si><t>World</t></si></sst>`
  );
  zip.file(
    "xl/styles.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>
</styleSheet>`
  );
  zip.file(
    "xl/worksheets/sheet1.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<dimension ref="A1:B2"/>
<sheetViews><sheetView tabSelected="1" workbookViewId="0"/></sheetViews>
<sheetFormatPr defaultRowHeight="15"/>
<cols><col min="1" max="1" width="12" customWidth="1"/></cols>
<sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row></sheetData>
</worksheet>`
  );
  return zip.generateAsync({ type: "arraybuffer" });
}

async function editAndSave(bytes) {
  const doc = await M.XlsxDocument.load(bytes);
  const data = doc.getWorkbookData();
  data.sheets[0].cells["0,0"].value = "Edited";
  data.sheets[0].merges = [{ startRow: 0, startCol: 0, endRow: 0, endCol: 1 }];
  const saved = await doc.save(data);
  const zip = await M.JSZip.loadAsync(saved);
  return zip.file("xl/worksheets/sheet1.xml").async("text");
}

test.before(() => {
  globalThis.DOMParser = xmldom.DOMParser;
  globalThis.XMLSerializer = BrowserLikeXMLSerializer;
});

test("unpatched upstream save reproduces empty-namespace elements", async () => {
  const xml = await editAndSave(await makeFixture());
  assert.match(xml, /<sheetData xmlns="">/);
  const parsed = parseXml(xml);
  assert.equal(parsed.getElementsByTagName("sheetData")[0].namespaceURI, null);
});

test("installXlsxNamespaceFix keeps worksheet children in the SpreadsheetML namespace", async () => {
  M.installXlsxNamespaceFix();
  M.installXlsxNamespaceFix(); // idempotent

  const bytes = await makeFixture();
  const xml = await editAndSave(bytes);

  assert.equal(xml.includes('xmlns=""'), false, `saved worksheet still resets namespace:\n${xml}`);
  const parsed = parseXml(xml);
  for (const tag of ["cols", "sheetData", "mergeCells"]) {
    const el = parsed.getElementsByTagName(tag)[0];
    assert.ok(el, `<${tag}> missing from saved worksheet`);
    assert.equal(el.namespaceURI, SPREADSHEETML_NS, `<${tag}> must be in SpreadsheetML namespace`);
  }

  const doc = await M.XlsxDocument.load(bytes);
  const data = doc.getWorkbookData();
  data.sheets[0].cells["0,0"].value = "Edited";
  const reloaded = await M.XlsxDocument.load(await doc.save(data));
  assert.equal(reloaded.getWorkbookData().sheets[0].cells["0,0"].value, "Edited");
});

test("repairStylesCellStyleXfs rebuilds the base style table when it is empty", () => {
  const broken = `<styleSheet xmlns="${SPREADSHEETML_NS}"><cellStyleXfs count="0">\n  </cellStyleXfs><cellXfs count="1"><xf xfId="0"/></cellXfs><cellStyles count="3"><cellStyle name="A" xfId="0"/><cellStyle name="B" xfId="1"/><cellStyle name="C" xfId="2"/></cellStyles></styleSheet>`;
  const fixed = M.repairStylesCellStyleXfs(broken);
  assert.match(fixed, /<cellStyleXfs count="3">/);
  assert.equal((fixed.match(/<xf numFmtId="0" fontId="0" fillId="0" borderId="0"\/>/g) || []).length, 3);
  const parsed = parseXml(fixed);
  assert.equal(parsed.getElementsByTagName("cellStyleXfs")[0].getElementsByTagName("xf").length, 3);

  const healthy = `<styleSheet xmlns="${SPREADSHEETML_NS}"><cellStyleXfs count="1"><xf xfId="0"/></cellStyleXfs></styleSheet>`;
  assert.equal(M.repairStylesCellStyleXfs(healthy), healthy);
});

test("repairWorksheetNamespaces handles both quote styles and leaves normal XML untouched", () => {
  const input = `<worksheet xmlns="${SPREADSHEETML_NS}"><cols xmlns=""><col min="1"/></cols><sheetData xmlns=''></sheetData></worksheet>`;
  const fixed = M.repairWorksheetNamespaces(input);
  assert.equal(fixed.includes('xmlns=""'), false);
  assert.equal(fixed.includes("xmlns=''"), false);
  assert.equal((fixed.match(new RegExp(SPREADSHEETML_NS, "g")) || []).length, 3);
  assert.equal(M.repairWorksheetNamespaces(`<worksheet xmlns="${SPREADSHEETML_NS}"/>`), `<worksheet xmlns="${SPREADSHEETML_NS}"/>`);
});
