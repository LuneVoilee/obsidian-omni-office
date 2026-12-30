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

const tmp = mkdtempSync(path.join(tmpdir(), "omni-office-formula-"));
const outfile = path.join(tmp, "formula.cjs");
esbuild.buildSync({
  stdin: {
    contents: `
      export {
        installFormulaEngineFix,
        registerWorkbook,
      } from "./src/core/formula-engine-fix";
      export {
        evaluateWorkbookFormulas,
        evaluateSheetWithWorkbook,
        evaluateCellKey,
        evaluateFormulaExpression,
        formatDisplayValue,
      } from "./src/core/formula/evaluator";
      export { parseFormula } from "./src/core/formula/parser";
      export { evaluateSheetFormulas } from "./vendor/office-suite/src/domain/spreadsheet/formula/formula-engine";
    `,
    resolveDir: root,
    loader: "ts",
  },
  bundle: true,
  platform: "node",
  format: "cjs",
  target: "node20",
  alias: { obsidian: path.join(root, "tests/obsidian-stub.cjs") },
  logLevel: "error",
  outfile,
});
process.on("exit", () => rmSync(tmp, { recursive: true, force: true }));

const F = require(outfile);

function makeSheet(name, cells = {}) {
  return {
    id: name,
    name,
    cells,
    rowCount: 40,
    colCount: 26,
    colWidths: {},
    rowHeights: {},
  };
}

function formulaCell(formula, extra = {}) {
  return { formula, ...extra };
}

function makeWorkbook(sheets) {
  return { sheets, activeSheetIndex: 0 };
}

test("cross-sheet COUNTIF/COUNTIFS resolves sheet names, absolute ranges and criteria refs", () => {
  const data = makeSheet("史实公司表", {
    "0,0": { value: "苹果" },
    "1,0": { value: "香蕉" },
    "2,0": { value: "苹果" },
    "0,1": { value: 1 },
    "1,1": { value: 2 },
    "2,1": { value: 1 },
    "0,2": { value: "A" },
    "1,2": { value: "B" },
    "2,2": { value: "C" },
  });
  const summary = makeSheet("汇总", {
    "0,0": { value: "苹果" },
    "0,1": formulaCell("=COUNTIF(史实公司表!$A$1:$A$3, A1)"),
    "1,1": formulaCell('=COUNTIF(史实公司表!$A$1:$A$3, "苹果")'),
    "2,1": formulaCell('=COUNTIFS(史实公司表!$A$1:$A$3, "苹果", 史实公司表!$B$1:$B$3, "<>2")'),
    "3,1": formulaCell('=COUNTIFS(史实公司表!$A$1:$A$3, "香蕉", 史实公司表!$C$1:$C$3, "B")'),
    "4,1": formulaCell("=SUMIF(史实公司表!$A$1:$A$3, A1, 史实公司表!$B$1:$B$3)"),
    "5,1": formulaCell('=AVERAGEIF(史实公司表!$C$1:$C$3, "A", 史实公司表!$B$1:$B$3)'),
  });
  const wb = makeWorkbook([summary, data]);
  F.evaluateWorkbookFormulas(wb);

  assert.equal(summary.cells["0,1"].value, 2);
  assert.equal(summary.cells["1,1"].value, 2);
  assert.equal(summary.cells["2,1"].value, 2);
  assert.equal(summary.cells["3,1"].value, 1);
  assert.equal(summary.cells["4,1"].value, 2); // 1 + 1
  assert.equal(summary.cells["5,1"].value, 1);
});

test("cross-sheet refs recurse through formula cells and support quoted sheet names", () => {
  const data = makeSheet("Data Sheet", {
    "0,0": { value: 3 },
    "3,1": formulaCell("=A1*10"),
  });
  const out = makeSheet("Out", {
    "0,0": formulaCell("='Data Sheet'!B4 + 1"),
    "1,0": formulaCell("='Data Sheet'!A1 & \"-ok\""),
  });
  const wb = makeWorkbook([data, out]);
  F.evaluateWorkbookFormulas(wb);

  assert.equal(data.cells["3,1"].value, 30);
  assert.equal(out.cells["0,0"].value, 31);
  assert.equal(out.cells["1,0"].value, "3-ok");
});

test("VLOOKUP + IFERROR covers the historical-config table patterns", () => {
  const companies = makeSheet("史实公司表", {
    "0,0": { value: "Micro" },
    "0,1": { value: "微处理器公司" },
    "1,0": { value: "Soft" },
    "1,1": { value: "软件公司" },
  });
  const games = makeSheet("史实游戏表", {
    "0,0": { value: "Micro" },
    "0,1": formulaCell('=IFERROR(VLOOKUP(A1, 史实公司表!$A$1:$B$2, 2, FALSE), "⚠未知公司")'),
    "1,0": { value: "Ghost" },
    "1,1": formulaCell('=IFERROR(VLOOKUP(A2, 史实公司表!$A$1:$B$2, 2, FALSE), "⚠未知公司")'),
    "2,1": formulaCell('=VLOOKUP("Soft", 史实公司表!$A$1:$B$2, 2, FALSE)'),
    "3,1": formulaCell('=IFERROR(VLOOKUP("Nope", 史实公司表!$A$1:$B$2, 2, FALSE), "⚠未知公司")'),
  });
  const wb = makeWorkbook([companies, games]);
  F.evaluateWorkbookFormulas(wb);

  assert.equal(games.cells["0,1"].value, "微处理器公司");
  assert.equal(games.cells["1,1"].value, "⚠未知公司");
  assert.equal(games.cells["2,1"].value, "软件公司");
  assert.equal(games.cells["3,1"].value, "⚠未知公司");
});

test("date serial functions, TEXT/VALUE and text helpers", () => {
  const sheet = makeSheet("S", {
    "3,1": { value: 18994, style: { numberFormat: "date" } },
    "0,3": formulaCell("=YEAR(B4)"),
    "1,3": formulaCell("=MONTH(B4)"),
    "2,3": formulaCell("=DAY(B4)"),
    "3,3": formulaCell('=TEXT(MONTH(B4), "00")'),
    "4,3": formulaCell('=YEAR(B4) & "-" & TEXT(MONTH(B4), "00")'),
    "5,3": formulaCell('=VALUE(RIGHT("1976-1983", 4))'),
    "6,3": formulaCell('=VALUE(LEFT("1976-1983", 4))'),
    "7,3": formulaCell('=LEN("A、B、C") - LEN(SUBSTITUTE("A、B、C", "、", "")) + 1'),
    "8,3": formulaCell('=SUBSTITUTE("A、B、C", "、", "")'),
  });
  F.evaluateSheetWithWorkbook(sheet, makeWorkbook([sheet]));

  assert.equal(sheet.cells["0,3"].value, 1952);
  assert.equal(sheet.cells["1,3"].value, 1);
  assert.equal(sheet.cells["2,3"].value, 1);
  assert.equal(sheet.cells["3,3"].value, "01");
  assert.equal(sheet.cells["4,3"].value, "1952-01");
  assert.equal(sheet.cells["5,3"].value, 1983);
  assert.equal(sheet.cells["6,3"].value, 1976);
  assert.equal(sheet.cells["7,3"].value, 3);
  assert.equal(sheet.cells["8,3"].value, "ABC");
  assert.equal(F.formatDisplayValue(18994, "date"), "1952-01-01");
});

test("boolean arithmetic, string criteria, wildcards and nested COUNTIF", () => {
  const sheet = makeSheet("S", {
    "4,4": { value: 1 },
    "4,5": { value: null },
    "4,6": { value: 1 },
    "5,4": { value: null },
    "5,5": { value: 1 },
    "5,6": { value: null },
    "0,0": formulaCell('=IF(COUNTIF(E5:I9, 1)=0, "", ((COUNTIF(E5:E9,1)>0)+(COUNTIF(F5:F9,1)>0)) & "×" & ((COUNTIF(E5:I5,1)>0)+(COUNTIF(E6:I6,1)>0)))'),
    "1,0": formulaCell("=COUNTIF(E5:I9, 1)"),
    "2,0": formulaCell('=COUNTIF(E5:I9, "<>")'),
    "3,0": formulaCell("=IF(1=0, 1/0, 42)"),
  });
  F.evaluateSheetWithWorkbook(sheet, makeWorkbook([sheet]));

  assert.equal(sheet.cells["1,0"].value, 3);
  assert.equal(sheet.cells["0,0"].value, "2×2");
  assert.equal(sheet.cells["2,0"].value, 3);
  assert.equal(sheet.cells["3,0"].value, 42);
});

test("formula errors are propagated as Excel error strings", () => {
  const sheet = makeSheet("S", {
    "0,0": formulaCell("=UNKNOWNFN(1)"),
    "1,0": formulaCell("=1/0"),
    "2,0": formulaCell("=Nope!A1"),
    "5,0": formulaCell("=A7"),
    "6,0": formulaCell("=A6"),
  });
  F.evaluateSheetWithWorkbook(sheet, makeWorkbook([sheet]));

  assert.equal(sheet.cells["0,0"].value, "#NAME?");
  assert.equal(sheet.cells["1,0"].value, "#DIV/0!");
  assert.equal(sheet.cells["2,0"].value, "#REF!");
  assert.equal(sheet.cells["5,0"].value, "#CIRCULAR!");
  assert.equal(sheet.cells["6,0"].value, "#CIRCULAR!");
});

test("installFormulaEngineFix reroutes Office Suite's evaluateSheetFormulas through the new engine", () => {
  F.installFormulaEngineFix();
  const data = makeSheet("史实公司表", {
    "0,0": { value: "A" },
    "1,0": { value: "B" },
    "2,0": { value: "A" },
  });
  const out = makeSheet("汇总", {
    "0,0": formulaCell("=COUNTIF(史实公司表!$A$1:$A$3, \"A\")"),
  });
  const wb = makeWorkbook([out, data]);
  F.registerWorkbook(wb);
  F.evaluateSheetFormulas(out);
  assert.equal(out.cells["0,0"].value, 2);

  // Edits go through the patched FormulaEngine singleton as well.
  out.cells["1,0"] = formulaCell("=数据!A1");
  data.name = "数据";
  F.evaluateSheetFormulas(out);
  assert.equal(out.cells["1,0"].value, "A");
});

test("parser accepts nested calls, unary signs and sheet-qualified ranges", () => {
  const ast = F.parseFormula("=ROUND(SUM(史实公司表!$F$4:$F$45) / MAX(1, 3 - -2), 2)");
  assert.equal(ast.kind, "function");
  assert.equal(ast.name, "ROUND");
  assert.equal(ast.args.length, 2);
  const div = ast.args[0];
  assert.equal(div.kind, "binary");
  assert.equal(div.op, "/");
  assert.equal(div.left.kind, "function");
  assert.equal(div.left.args[0].kind, "range");
  assert.equal(div.left.args[0].sheet, "史实公司表");
  assert.equal(div.left.args[0].startRow, 3);
  assert.equal(div.left.args[0].startCol, 5);

  const quoted = F.parseFormula("='My Sheet'!A1:B2");
  assert.equal(quoted.kind, "range");
  assert.equal(quoted.sheet, "My Sheet");
  assert.equal(quoted.startRow, 0);
  assert.equal(quoted.endCol, 1);
  assert.equal(F.evaluateFormulaExpression("=1+2*3", makeSheet("X")), 7);
});
