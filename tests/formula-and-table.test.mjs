import test from "node:test";
import assert from "node:assert/strict";
import { createRequire } from "node:module";
import { installBrowserGlobals } from "./setup-globals.cjs";
import { installFakeDom } from "./fake-dom.cjs";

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

const xmldom = require("@xmldom/xmldom");
globalThis.DOMParser = xmldom.DOMParser;
globalThis.XMLSerializer = xmldom.XMLSerializer;

if (typeof globalThis.addEventListener !== "function") {
  globalThis.addEventListener = () => {};
  globalThis.removeEventListener = () => {};
}

const { loadSource } = await import("./bundle.mjs");
const spreadsheet = await loadSource("vendor/office-suite/src/domain/spreadsheet/index.ts");
const { XlsxDocument } = await loadSource(
  "vendor/office-suite/src/infrastructure/spreadsheet/xlsx-document.ts",
);
const { SpreadsheetGrid } = await loadSource(
  "vendor/office-suite/src/presentation/spreadsheet/spreadsheet-grid.ts",
);

function makeCrossSheetWorkbook(secondSheetValue) {
  const workbook = spreadsheet.createDefaultWorkbook();
  workbook.sheets[0].name = "Sheet1";
  workbook.sheets[0].cells["0,0"] = { formula: "=Sheet2!A1+1" };
  const sheet2 = spreadsheet.createDefaultSheet("sheet2", "Sheet2", 10, 5);
  sheet2.cells["0,0"] = { value: secondSheetValue };
  workbook.sheets.push(sheet2);
  return workbook;
}

test("cross-sheet formulas evaluate with an explicit workbook (no WorkspaceLeaf, no hidden global state)", () => {
  const { evaluateSheetFormulas, evaluateWorkbookFormulas, evaluateExpressionStandalone } =
    spreadsheet;

  const wbA = makeCrossSheetWorkbook(41);
  evaluateSheetFormulas(wbA.sheets[0], wbA);
  assert.equal(wbA.sheets[0].cells["0,0"].value, 42);

  // A second, independent workbook resolves its own values: proves there is no
  // global WeakMap / leaf cache leaking between workbooks.
  const wbB = makeCrossSheetWorkbook(99);
  evaluateWorkbookFormulas(wbB);
  assert.equal(wbB.sheets[0].cells["0,0"].value, 100);

  // Re-evaluating wbA is stable and still uses wbA's Sheet2.
  evaluateSheetFormulas(wbA.sheets[0], wbA);
  assert.equal(wbA.sheets[0].cells["0,0"].value, 42);

  // Standalone expression evaluation with explicit sheet + workbook context.
  assert.equal(evaluateExpressionStandalone("=Sheet2!A1*2", wbA.sheets[0], wbA), 82);

  // Without a workbook context it must not throw and must not resolve Sheet2
  // against some other cached workbook.
  const isolated = spreadsheet.createDefaultSheet("solo", "Solo", 5, 5);
  isolated.cells["0,0"] = { value: 5 };
  const noWorkbook = evaluateExpressionStandalone("=A1+1", isolated);
  assert.equal(noWorkbook, 6);
  assert.doesNotThrow(() => evaluateExpressionStandalone("=Sheet2!A1", isolated));
});

test("workbook round-trip preserves cell fills/fonts byte-for-byte in style data", async () => {
  const doc = XlsxDocument.createEmpty();
  const wb = doc.getWorkbookData();
  wb.sheets[0].cells["0,0"] = {
    value: "Header",
    style: { background: "#FFEE00", color: "#FF0000", bold: true },
  };
  wb.sheets[0].cells["0,1"] = { value: "Plain" };

  const bytes = await doc.save(wb);
  const loaded = await XlsxDocument.load(bytes.slice(0));
  const reloaded = loaded.getWorkbookData();
  const styled = reloaded.sheets[0].cells["0,0"];
  assert.ok(styled && styled.style, "cell style survives save → load");
  assert.match(String(styled.style.background).toUpperCase(), /FFEE00/);
  assert.match(String(styled.style.color).toUpperCase(), /FF0000/);
  assert.equal(styled.style.bold, true);
  assert.equal(reloaded.sheets[0].cells["0,1"].style?.background, undefined);

  // Saving a second time keeps the source colors intact as well.
  const bytes2 = await loaded.save(reloaded);
  const loaded2 = await XlsxDocument.load(bytes2.slice(0));
  const styled2 = loaded2.getWorkbookData().sheets[0].cells["0,0"];
  assert.match(String(styled2.style.background).toUpperCase(), /FFEE00/);
  assert.match(String(styled2.style.color).toUpperCase(), /FF0000/);
});

test("grid renderer exposes source colors as CSS variables without mutating the workbook", () => {
  const { document } = installFakeDom();
  const container = document.createElement("div");
  document.body.appendChild(container);

  const sheet = spreadsheet.createDefaultSheet("s1", "Sheet1", 2, 2);
  sheet.cells["0,0"] = {
    value: "Styled",
    style: { background: "#112233", color: "#445566", bold: true },
  };
  sheet.merges = [{ startRow: 0, startCol: 0, endRow: 1, endCol: 1 }];
  const workbook = { sheets: [sheet], activeSheetIndex: 0 };
  const before = JSON.stringify(sheet.cells["0,0"].style);

  const delegate = {
    onSelectionChange() {},
    onCellEditFinished() {},
    onColumnResized() {},
    onRowResized() {},
    onUndo() {},
    onRedo() {},
    onCopy() {},
    onPaste() {},
    onClear() {},
    onToggleStyle() {},
  };
  const grid = new SpreadsheetGrid();
  grid.render(container, sheet, delegate, workbook);

  const table = container.querySelector("table");
  assert.ok(table, "grid renders a table");
  assert.equal(table.classList.contains("omni-table"), true);
  assert.equal(table.classList.contains("sheet-table"), true);

  const styledTd = table.querySelector('td[data-row="0"][data-col="0"]');
  assert.ok(styledTd);
  assert.equal(styledTd.dataset.hasFill, "1");
  assert.equal(styledTd.dataset.hasColor, "1");
  assert.equal(styledTd.style.getPropertyValue("--omni-cell-fill"), "#112233");
  assert.equal(styledTd.style.getPropertyValue("--omni-cell-color"), "#445566");
  // No inline background/color declarations that would fight the skin layer.
  assert.equal(styledTd.style.getPropertyValue("background"), "");
  assert.equal(styledTd.style.getPropertyValue("color"), "");
  // Non-color text styles stay inline as before.
  assert.equal(styledTd.style.getPropertyValue("font-weight"), "bold");

  // Merges are applied and covered cells removed.
  assert.equal(styledTd.colSpan, 2);
  assert.equal(styledTd.rowSpan, 2);
  assert.equal(table.querySelectorAll("td.sheet-cell").length, 1, "cells covered by the merge are removed");

  // The workbook style object is never modified by rendering.
  assert.equal(JSON.stringify(sheet.cells["0,0"].style), before);
  assert.equal(sheet.cells["0,0"].style.background, "#112233");
  grid.destroy();
});

test("digit sheet names parse as sheet refs and TODAY returns a serial number", async () => {
  const parser = await loadSource("vendor/office-suite/src/domain/spreadsheet/formula/parser.ts");
  const ast = parser.parseFormula("=Q1!A1");
  assert.equal(ast.kind, "ref");
  assert.equal(ast.sheet, "Q1");
  assert.equal(ast.row, 0);
  assert.equal(ast.col, 0);

  const sheet = spreadsheet.createDefaultSheet("s", "S", 5, 5);
  const today = spreadsheet.evaluateExpressionStandalone("=TODAY()", sheet);
  assert.equal(typeof today, "number");
  assert.equal(spreadsheet.evaluateExpressionStandalone("=TODAY()+7", sheet), today + 7);
});

test("large ranges keep their size: COUNTIF blanks and INDEX beyond the populated area", () => {
  const sheet = spreadsheet.createDefaultSheet("s", "S", 5, 5);
  sheet.cells["0,0"] = { value: 1 };
  const evalExpr = (formula) => spreadsheet.evaluateExpressionStandalone(formula, sheet, { sheets: [sheet], activeSheetIndex: 0 });

  // Only A1 is populated; all other cells in the range are blank.
  assert.equal(evalExpr('=COUNTIF(A1:A20000,"")'), 19999);
  assert.equal(evalExpr('=COUNTIF(A1:A20001,"")'), 20000);
  assert.equal(evalExpr('=COUNTIF(A1:A10,"")'), 9);
  assert.equal(evalExpr('=COUNTIF(A1:A20000,">0")'), 1);
  assert.equal(evalExpr('=COUNTIFS(A1:A20000,"",B1:B20000,"")'), 19999);

  // Whole-column references keep the full range instead of clipping to used cells.
  const empty = evalExpr("=INDEX(A:A,30000)");
  assert.notEqual(empty, "#REF!");
  assert.equal(empty === undefined || empty === null || empty === "" || empty === 0, true, `INDEX blank cell value: ${String(empty)}`);
  assert.equal(evalExpr("=INDEX(A:A,1)"), 1);
  assert.equal(evalExpr('=SUM(A:A)'), 1);

  // SUMIF over a sparse large range sums matching populated cells only.
  assert.equal(evalExpr('=SUMIF(A1:A20000,">0",A1:A20000)'), 1);
});

test("sparse million-row grid renders a bounded window and cancels an interrupted resize", () => {
  const { document } = installFakeDom();
  const container = document.createElement("div");
  const sheet = spreadsheet.createDefaultSheet("a", "Sheet", 1048576, 16384);
  sheet.cells["1048575,16383"] = { value: "last" };
  sheet.rowHeights[300] = 60;
  sheet.colWidths[10] = 128;
  const grid = new SpreadsheetGrid();
  const listeners = new Map();
  document.addEventListener = (name, fn) => listeners.set(name, fn);
  document.removeEventListener = (name, fn) => { if (listeners.get(name) === fn) listeners.delete(name); };
  grid.render(container, sheet, {});
  assert.ok(container.querySelectorAll("td").length < 2000);
  grid.selectCell(1048575, 16383, sheet);
  assert.equal(container.querySelector('td[data-row="1048575"][data-col="16383"]').textContent, "last");
  assert.ok(container.querySelectorAll("td").length < 2000);
  container.querySelector(".sheet-col-resizer").onmousedown({ preventDefault() {}, stopPropagation() {}, clientX: 100 });
  assert.equal(listeners.size, 2);
  listeners.get("mousemove")({ clientX: 120 });
  grid.destroy();
  assert.equal(listeners.size, 0);
  assert.equal(container.onscroll, null);
  assert.deepEqual(sheet.colWidths, { 10: 128 });
});
