import test from "node:test";
import assert from "node:assert/strict";
import { createRequire } from "node:module";
import JSZip from "jszip";
import { installBrowserGlobals } from "./setup-globals.cjs";
import { installFakeDom } from "./fake-dom.cjs";
import { loadSource } from "./bundle.mjs";
import { fixture, plain, extra, path, names } from "./hf-fixture.mjs";
installBrowserGlobals();
globalThis.addEventListener = globalThis.removeEventListener = () => {};
const require = createRequire(import.meta.url),
  stub = require("./obsidian-stub.cjs");
const Module = require("node:module"),
  load = Module._load;
Module._load = function (id, ...args) {
  return id === "obsidian" ? stub : load.call(this, id, ...args);
};
const { DOMParser, XMLSerializer } = require("@xmldom/xmldom");
Object.assign(globalThis, { DOMParser, XMLSerializer });
const { ReloadableSpreadsheetView, SpreadsheetView, XlsxDocument, lifecycle, configureI18n } = await loadSource("tests/hf-entry.ts");
async function open(data, ext = "xlsx", View = SpreadsheetView) {
  installFakeDom();
  globalThis.__notices = [];
  const state = { data },
    view = new View({
      app: {
        vault: {
          read: async () => state.data,
          readBinary: async () => state.data,
          modifyBinary: async (_, bytes) => (state.data = bytes),
        },
      },
    });
  view.contentEl = document.createElement("div");
  view.file = new stub.TFile(`test.${ext}`);
  await view.onLoadFile(view.file);
  assert.ok(view.workbook);
  return { state, view };
}
const xml = async (state, file = path) => (await JSZip.loadAsync(state.data)).file(file).async("text");
test("names, local scope, prefixed XML, incremental edit, history, cross-sheet caches and destruction", async () => {
  const { view: v, state } = await open(await fixture());
  const book = v.workbook,
    c = book.sheets[0].cells,
    other = book.sheets[1].cells;
  const engine = v.xlsxDoc.formulas,
    h = engine.hf;
  assert.ok(h);
  assert.equal(c["0,1"].value, 6);
  assert.equal(other["0,1"].value, 9);
  assert.equal(book.definedNames[2].hidden, true);
  assert.equal(book.definedNames[3].unsupported, true);
  v.onCellEditFinished(0, 0, "10");
  assert.equal(c["0,1"].value, 15);
  assert.equal(other["0,2"].value, 16);
  assert.equal(c["0,3"].value, "10-2-3");
  v.onUndo();
  assert.equal(c["0,1"].value, 6);
  v.onRedo();
  assert.equal(c["0,1"].value, 15);
  assert.equal(engine.hf, h);
  await v.requestSave();
  const sheet = await xml(state);
  assert.ok(sheet.includes("<f>SUM(Rates)</f><v>15</v>"));
  assert.ok(sheet.includes('<f>_xlfn.TEXTJOIN("-",TRUE,A1:A3)</f><v>10-2-3</v>'));
  assert.ok((await xml(state, "xl/workbook.xml")).includes(names));
  assert.ok((await xml(state, "xl/worksheets/sheet2.xml")).includes("<v>16</v>"));
  await v.onClose();
  assert.equal(engine.hf, undefined);
  assert.equal(lifecycle.created, lifecycle.destroyed);
});
test("array lock is scoped, atomic and throttled, cached operands remain typed", async () => {
  const { view: v, state } = await open(await fixture(plain + extra));
  configureI18n("zh");
  assert.equal(v.readOnly, false);
  const c = v.currentSheet.cells;
  assert.equal(c["3,2"].cached, true);
  assert.equal(c["3,3"].value, 43);
  v.onCellEditFinished(3, 1, "5");
  v.onCellEditFinished(4, 1, "5");
  assert.equal(__notices.length, 1);
  assert.match(__notices[0].message, /数组公式区域.*B4:B5/);
  v.grid.selectionRange = { startRow: 0, startCol: 0, endRow: 4, endCol: 2 };
  v.onClear();
  assert.equal(c["0,0"].value, 1);
  v.grid.activeCell = { row: 3, col: 0 };
  Object.defineProperty(globalThis, "navigator", {
    configurable: true,
    value: { clipboard: { readText: async () => "12\t13" } },
  });
  await v.onPaste();
  assert.equal(c["3,0"], undefined);
  v.onInsertRow();
  assert.equal(v.dirty, false);
  v.onCellEditFinished(0, 0, "10");
  await v.requestSave();
  assert.ok((await xml(state)).includes(extra));
  await v.onClose();
});
test("valid shared masters and followers expand with absolute and mixed addresses and materialize only after an edit", async () => {
  const rows =
    '<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f t="shared" ref="B1:B2" si="4">$A1+A$1+$A$1</f><v>3</v></c></row><row r="2"><c r="A2"><v>2</v></c><c r="B2"><f t="shared" si="4"/><v>4</v></c></row>';
  const { view: v, state } = await open(await fixture(rows, ""));
  assert.equal(v.readOnly, false);
  const c = v.currentSheet.cells;
  assert.equal(c["1,1"].formula, "=$A2+A$1+$A$1");
  v.onCellEditFinished(1, 0, "4");
  assert.equal(c["1,1"].value, 6);
  await v.requestSave();
  assert.ok((await xml(state)).includes('<f t="shared" si="4"/><v>6</v>'));
  v.onCellEditFinished(0, 1, "=10");
  await v.requestSave();
  assert.doesNotMatch(await xml(state), /t="shared"/);
  assert.ok((await xml(state)).includes("<f>$A2+A$1+$A$1</f>"));
  v.onUndo();
  await v.requestSave();
  const afterUndo = await XlsxDocument.load(state.data);
  assert.equal(afterUndo.isReadOnly(), false);
  assert.equal(afterUndo.getWorkbookData().sheets[0].cells["1,1"].value, 6);
  await v.onClose();
});
test("unsupported formulas and invalid local names never silently bind to the global name", async () => {
  const defs = names.replace(
    "</definedNames>",
    `<definedName name="Rates" localSheetId="0">Data!A1:A3</definedName><definedName name="Ext">[1]Data!$A$1</definedName></definedNames>`,
  );
  const cells = [
    "SUM(Rates)",
    "IFERROR(Ext,0)",
    "SUM(Data:Other!A1)",
    "SUM(Table1[Col])",
    "IFERROR(FUTURE(1),0)",
    "[1]Data!A1",
    "SEQUENCE(2)",
  ].map((f, i) => `<c r='${String.fromCharCode(65 + i)}1' custom='flag'><f>${f}</f><v>${70 + i}</v></c>`);
  const { view: v, state } = await open(await fixture(`<row r="1">${cells.join("")}</row>`, defs));
  assert.equal(v.readOnly, false);
  for (const [i] of cells.entries()) {
    const c = v.currentSheet.cells[`0,${i}`];
    assert.equal(c.value, 70 + i, c.formula);
    assert.ok(c.cached, c.formula);
  }
  v.onCellEditFinished(3, 4, "unrelated");
  await v.requestSave();
  const text = await xml(state);
  for (const cell of cells) assert.ok(text.includes(cell), cell);
  v.onCellEditFinished(0, 1, "=UNKNOWN()");
  assert.equal(v.currentSheet.cells["0,1"].value, "#NAME?");
  v.onUndo();
  assert.equal(v.currentSheet.cells["0,1"].value, 71);
  await v.onClose();
});
test("safe shifts update references, names and OOXML; deleting a non-last sheet keeps its successor and local scope", async () => {
  const { view: v, state } = await open(await fixture());
  v.onInsertRow();
  assert.equal(v.currentSheet.cells["2,0"].value, 2);
  assert.equal(v.workbook.definedNames[0].expression, "Data!$A$1:$A$4");
  v.onCellEditFinished(1, 0, "5");
  assert.equal(v.currentSheet.cells["0,1"].value, 11);
  await v.requestSave();
  assert.ok((await xml(state, "xl/workbook.xml")).includes("Data!$A$1:$A$4"));
  v.onInsertColumn();
  assert.equal(v.currentSheet.cells["0,2"].value, 11);
  assert.equal(v.workbook.sheets[1].cells["0,2"].formula, "=Data!C1+1");
  v.onUndo();
  v.onRedo();
  await v.requestSave();
  let doc = await XlsxDocument.load(state.data);
  assert.equal(doc.getWorkbookData().sheets[0].cells["0,2"].value, 11);
  v.shift("sheet", -1, 0);
  await v.requestSave();
  doc = await XlsxDocument.load(state.data);
  const book = doc.getWorkbookData();
  assert.equal(book.sheets.length, 1);
  assert.equal(book.sheets[0].name, "Tax Table");
  assert.equal(book.sheets[0].cells["0,1"].value, 9);
  assert.equal(book.definedNames.find((n) => n.localSheetId === 0).name, "Rates");
  v.onDeleteSheet(0);
  assert.match(__notices.at(-1).message, /Tax Table/);
  v.onUndo();
  await v.requestSave();
  doc = await XlsxDocument.load(state.data);
  assert.equal(doc.getWorkbookData().sheets.length, 2);
  await v.onClose();
});
test("200k CSV, plain workbook, first and last formula, switching files and sparse XLSX", async () => {
  const count = lifecycle.created;
  const start = performance.now();
  const csv = await open("a,b\n".repeat(200000), "csv");
  assert.equal(csv.view.currentSheet.cells["199999,1"].value, "b");
  await csv.view.onClose();
  assert.equal(lifecycle.created, count);
  console.log("CSV 200k open/close ms", Math.round(performance.now() - start));
  const { view: v, state } = await open(await fixture('<row r="1"><c r="A1"><v>1</v></c></row>', ""));
  assert.equal(lifecycle.created, count);
  v.onCellEditFinished(0, 1, "=A1+1");
  assert.equal(lifecycle.created, count + 1);
  v.onUndo();
  assert.equal(lifecycle.created, lifecycle.destroyed);
  v.onRedo();
  await v.requestSave();
  const prev = v.xlsxDoc.formulas;
  state.data = await fixture(
    '<row r="1"><c r="A1"><f>A50001+1</f></c></row><row r="50001"><c r="A50001"><v>10</v></c></row>',
    "",
  );
  await v.onLoadFile(new stub.TFile("big.xlsx"));
  assert.equal(prev.hf, undefined);
  assert.equal(v.currentSheet.cells["0,0"].value, 11);
  await v.onClose();
  assert.equal(lifecycle.created, lifecycle.destroyed);
});
test("a failed write followed by a revert compares with the prepared DOM without advancing the persisted baseline", async () => {
  const { view: v, state } = await open(await fixture());
  const vault = v.app.vault,
    save = vault.modifyBinary,
    baseline = v.xlsxDoc.baselineById;
  vault.modifyBinary = async () => {
    throw Error("simulated disk failure");
  };
  v.onCellEditFinished(0, 0, "55");
  await v.requestSave();
  assert.equal(v.dirty, true);
  assert.equal(v.xlsxDoc.baselineById, baseline);
  vault.modifyBinary = save;
  v.onCellEditFinished(0, 0, "1");
  v.onCellEditFinished(2, 4, "other");
  await v.requestSave();
  assert.ok((await xml(state)).includes('<c r="A1"><v>1</v></c>'));
  assert.ok((await xml(state)).includes("<f>SUM(Rates)</f><v>6</v>"));
  await v.onClose();
});
test("typed fallback values, embedded formula metadata and empty strings survive repeat saves", async () => {
  const preserved = [
    '<c r="A1"><f>FUTURE(1)</f><v>0</v></c>',
    '<c r="B1" t="b"><f>FUTURE(1)</f><v>0</v></c>',
    '<c r="C1" t="str"><f>FUTURE(1)</f><v></v></c>',
    '<c r="D1" t="e"><f>FUTURE(1)</f><v>#N/A</v></c>',
    '<c r="E1" t="str"><f>FUTURE(1)</f><v>0012</v></c>',
  ];
  const { view: v, state } = await open(
    await fixture(
      `<row r="1">${preserved.join("")}<c r="F1"><f ca="1">G1+1</f><v>1</v><extLst><ext uri="test"/></extLst></c></row>`,
      "",
    ),
  );
  assert.deepEqual(
    preserved.map((_, i) => v.currentSheet.cells[`0,${i}`].value),
    [0, false, "", "#N/A", "0012"],
  );
  v.onCellEditFinished(0, 6, "8");
  await v.requestSave();
  v.onCellEditFinished(1, 6, "7");
  await v.requestSave();
  const out = await xml(state);
  for (const raw of preserved) assert.ok(out.includes(raw));
  assert.match(out, /<f ca="1">G1\+1<\/f><v>9<\/v><extLst>/);
  await v.onClose();
});
test("malformed shared groups are read-only and every attempted write gives localized feedback", async () => {
  const { view: v } = await open(
    await fixture('<row r="1"><c r="A1"><f t="shared" si="2"/><v>9</v></c></row>', ""),
  );
  assert.ok(v.readOnly);
  configureI18n("en");
  v.onCellEditFinished(0, 0, "overwrite");
  v.onClear();
  v.onInsertColumn();
  await v.onPaste();
  assert.match(__notices.at(-1).message, /read-only.*Data/);
  assert.equal(v.currentSheet.cells["0,0"].value, 9);
  assert.equal(v.dirty, false);
  await v.onClose();
});
test("date sequence, formatted cells and recalculated date cache round-trip", async () => {
  const { view: v, state } = await open(
    await fixture(
      '<row r="1"><c r="A1"><v>50039</v></c><c r="B1"><f>YEAR(A1)</f><v>2036</v></c><c r="C1"><f>MONTH(A1)</f><v>12</v></c><c r="D1"><f>DAY(A1)</f><v>30</v></c><c r="E1" t="str"><f>TEXT(A1,"yyyy-mm-dd")</f><v>2036-12-30</v></c></row>',
      "",
    ),
  );
  v.onCellEditFinished(0, 0, "50040");
  await v.requestSave();
  const doc = await XlsxDocument.load(state.data),
    cells = doc.getWorkbookData().sheets[0].cells;
  assert.deepEqual(
    [0, 1, 2, 3, 4].map((j) => cells[`0,${j}`].value),
    [50040, 2036, 12, 31, "2036-12-31"],
  );
  assert.ok((await xml(state)).includes("<v>2036-12-31</v>"));
  await v.onClose();
});
test("paste and undo use one session, update dependencies and preserve unrelated displayed nodes", async () => {
  const { view: v } = await open(await fixture());
  const h = v.xlsxDoc.formulas.hf;
  Object.defineProperty(globalThis, "navigator", {
    configurable: true,
    value: { clipboard: { readText: async () => "5\n6\n7" } },
  });
  const node = v.contentEl.querySelector('td[data-row="0"][data-col="5"]');
  await v.onPaste();
  assert.equal(v.currentSheet.cells["0,1"].value, 18);
  assert.equal(v.contentEl.querySelector('td[data-row="0"][data-col="5"]'), node);
  v.onUndo();
  assert.equal(v.currentSheet.cells["0,1"].value, 6);
  v.onRedo();
  assert.equal(v.currentSheet.cells["0,1"].value, 18);
  assert.equal(v.xlsxDoc.formulas.hf, h);
  await v.onClose();
});

test("spreadsheet save errors identify the cause and protect changes during retries", async () => {
  configureI18n("zh");
  const { view, state } = await open(await fixture());
  const vault = view.app.vault;
  const write = vault.modifyBinary;
  view.onCellEditFinished(0, 0, "10");
  for (const [code, reason] of Object.entries({
    EBUSY: /占用.*WPS/, EPERM: /系统阻止/, EACCES: /权限/, EROFS: /只读/,
    ENOSPC: /空间不足/, EDQUOT: /配额/, ENOENT: /找不到文件/, EIO: /读写异常/,
    ETIMEDOUT: /超时/, ENAMETOOLONG: /路径过长/, EOTHER: /unexpected/,
  })) {
    vault.modifyBinary = async () => { throw Object.assign(Error("unexpected"), { code }); };
    await view.requestSave();
    const message = __notices.at(-1).message;
    assert.match(message, /test.xlsx.*尚未保存/);
    assert.match(message, reason);
    assert.ok(message.includes(code));
    assert.equal(view.dirty, true);
    assert.equal(view.toolbar.saveIndicatorEl.textContent, "未保存 · 点击重试");
  }
  vault.modifyBinary = write;
  const external = state.data = await fixture(plain + extra);
  view.toolbar.saveIndicatorEl.children[0].onclick();
  await view.saveChain;
  assert.match(__notices.at(-1).message, /阻止覆盖/);
  assert.equal(state.data, external);
  let copy;
  vault.createBinary = async (_, bytes) => { copy = bytes; };
  await view.onClose();
  assert.match(__notices.at(-1).message, /保留外部修改.*recovery-/);
  assert.match(await xml({ data: copy }), /<f>SUM\(Rates\)<\/f><v>15<\/v>/);
  configureI18n("auto");
});

const clickDialog = (view, index) => view.dialog.contentEl.children.at(-1).children[index].onclick();
test("reload restores XLSX edits in memory on the newest disk data, recalculates and saves without a copy", async () => {
  const { view, state } = await open(await fixture(), "xlsx", ReloadableSpreadsheetView);
  const original = view.workbook;
  view.onCellEditFinished(0, 0, "10");
  state.data = await fixture(plain.replace("<v>3</v>", "<v>8</v>"));
  await view.requestSave();
  assert.ok(view.dialog);
  assert.equal(__notices.length, 0);
  clickDialog(view, 0);
  await view.saveNow();
  assert.ok(!view.dialog);
  await view.requestSave();
  clickDialog(view, 1);
  await view.saveChain;
  assert.notEqual(view.workbook, original);
  assert.equal(view.currentSheet.cells["0,1"].value, 20);
  assert.ok(view.dirty);
  await view.requestSave();
  assert.equal(view.dirty, false);
  assert.match(await xml(state), /<f>SUM\(Rates\)<\/f><v>20<\/v>/);
  await view.onClose();
});

for (const keepLocal of [true, false]) test(`CSV overlap keeps ${keepLocal ? 'local' : 'disk'} and independent changes`, async () => {
  const { view, state } = await open('a,b,c', 'csv', ReloadableSpreadsheetView);
  view.app.vault.modify = async (_, text) => { state.data = text; };
  view.onCellEditFinished(0, 0, 'mine');
  view.onCellEditFinished(0, 1, 'also');
  state.data = 'disk,b,"changed"';
  await view.requestSave();
  clickDialog(view, 1);
  await new Promise(resolve => setImmediate(resolve));
  clickDialog(view, keepLocal ? 2 : 1);
  await view.saveChain;
  await view.requestSave();
  assert.equal(state.data, `${keepLocal ? 'mine' : 'disk'},also,"changed"`);
  await view.onClose();
});

test('invalid replacement leaves the dirty spreadsheet open for retry', async () => {
  const { view, state } = await open(await fixture(), 'xlsx', ReloadableSpreadsheetView);
  const original = view.workbook, data = state.data;
  view.onCellEditFinished(0, 0, '10');
  state.data = new ArrayBuffer(10);
  await view.requestSave();
  clickDialog(view, 1);
  await view.saveChain;
  assert.equal(view.workbook, original);
  assert.equal(view.dirty, true);
  assert.equal(view.currentSheet.cells['0,0'].value, 10);
  assert.ok(__notices.length);
  state.data = data;
  await view.onClose();
});

test('TSV reload can be undone to the new disk baseline and repeated conflicts can be cancelled', async () => {
  const { view, state } = await open('a\tb', 'tsv', ReloadableSpreadsheetView);
  view.app.vault.modify = async (_, text) => { state.data = text; };
  view.onCellEditFinished(0, 0, 'mine');
  state.data = 'a\tnew';
  await view.requestSave();
  clickDialog(view, 1);
  await view.saveChain;
  assert.equal(view.currentSheet.cells['0,0'].value, 'mine');
  view.onUndo();
  assert.equal(view.currentSheet.cells['0,0'].value, 'a');
  assert.equal(view.currentSheet.cells['0,1'].value, 'new');
  view.onRedo();
  state.data = 'theirs\tnew';
  await view.requestSave();
  clickDialog(view, 1);
  await new Promise(resolve => setImmediate(resolve));
  view.dialog.close();
  await view.saveChain;
  assert.equal(view.currentSheet.cells['0,0'].value, 'mine');
  assert.equal(state.data, 'theirs\tnew');
  assert.equal(view.dirty, true);
  await view.requestSave();
  clickDialog(view, 1);
  await new Promise(resolve => setImmediate(resolve));
  clickDialog(view, 1);
  await view.saveChain;
  assert.equal(view.dirty, false);
  assert.equal(view.currentSheet.cells['0,0'].value, 'theirs');
  await view.onClose();
});
