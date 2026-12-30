import test from "node:test";
import assert from "node:assert/strict";
import Module from "node:module";
import JSZip from "jszip";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { installBrowserGlobals } from "./setup-globals.cjs";
import { installFakeDom } from "./fake-dom.cjs";
import { loadSource } from "./bundle.mjs";
import stub from "./obsidian-stub.cjs";

installBrowserGlobals();
Object.assign(globalThis, { DOMParser, XMLSerializer, addEventListener() {}, removeEventListener() {} });
const load = Module._load;
Module._load = function (id, ...args) {
  return id === "obsidian" ? stub : load.call(this, id, ...args);
};
const { SpreadsheetView } = await loadSource("vendor/office-suite/src/presentation/spreadsheet/spreadsheet-view.ts")
  .finally(() => { Module._load = load; });

const path = "xl/worksheets/sheet1.xml";
const pane = '<pane ySplit="1" topLeftCell="A2" state="frozen"/>';
const ext = '<extLst><ext uri="test"><x:settings xmlns:x="urn:test" flag="1"/></ext></extLst>';
for (const reopen of [false, true]) {
  test(`delete new sheet ${reopen ? "after reopening" : "after autosave"} with pane and extLst on another sheet`, async t => {
    installFakeDom();
    globalThis.__notices = [];
    const zip = new JSZip();
    const ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const ids = Array.from({ length: 9 }, (_, i) => i + 1);
    const parts = render => ids.map(render).join("");
    zip.file("xl/workbook.xml", `<workbook xmlns="${ns}" xmlns:r="${rel}"><sheets>${parts(i =>
      `<sheet name="Sheet${i}" sheetId="${i}" r:id="rId${i}"/>`)}</sheets></workbook>`);
    zip.file("xl/_rels/workbook.xml.rels", `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${parts(i =>
      `<Relationship Id="rId${i}" Type="${rel}/worksheet" Target="worksheets/sheet${i}.xml"/>`)}</Relationships>`);
    zip.file("[Content_Types].xml", `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">${parts(i =>
      `<Override PartName="/xl/worksheets/sheet${i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`)}</Types>`);
    for (const i of ids) {
      zip.file(`xl/worksheets/sheet${i}.xml`, `<worksheet xmlns="${ns}"><sheetViews><sheetView workbookViewId="0">${pane}</sheetView></sheetViews><sheetData><row r="1"><c r="A1"><v>${i}</v></c></row></sheetData>${ext}</worksheet>`);
    }
    let data = await zip.generateAsync({ type: 'arraybuffer' });
    const vault = { readBinary: async () => data, modifyBinary: async (_, bytes) => { data = bytes; } };
    async function open() {
      const view = new SpreadsheetView({ app: { vault } });
      view.contentEl = document.createElement('div');
      view.file = new stub.TFile('test.xlsx');
      await view.onLoadFile(view.file);
      return view;
    }
    let view = await open();
    t.after(() => view.onClose());
    view.onAddSheet();
    await view.requestSave();
    if (reopen) {
      await view.onClose();
      view = await open();
    }
    assert.equal(view.workbook.sheets[9].name, "Sheet10");
    t.mock.method(stub.Modal.prototype, 'open', function () {
      this.contentEl.children.at(-1).children.at(-1).onclick();
    });
    view.onDeleteSheet(9);
    assert.deepEqual(__notices.map(n => n.message), []);
    assert.equal(view.workbook.sheets.length, 9);
    await view.requestSave();
    await view.onClose();
    view = await open();
    assert.deepEqual(view.workbook.sheets.map(s => s.name), ids.map(i => `Sheet${i}`));
    assert.deepEqual(view.workbook.sheets.map(s => s.cells["0,0"].value), ids);
    const saved = await JSZip.loadAsync(data);
    const xml = await saved.file(path).async('text');
    assert.ok(xml.includes(ext));
    assert.ok(xml.includes(pane));
    assert.equal(saved.file('xl/worksheets/sheet10.xml'), null);
  });
}
