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

const tmp = mkdtempSync(path.join(tmpdir(), "omni-office-grid-"));
const outfile = path.join(tmp, "sheet-grid-fix.cjs");
esbuild.buildSync({
  stdin: {
    contents: `
      export { computeGridMergeLayout, computeGridTableWidth } from "./src/core/sheet-grid-fix";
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

const { computeGridMergeLayout, computeGridTableWidth } = require(outfile);

test("explicit table width sums the row header and every column", () => {
  // Shape of the 第一世代史实模式配置表 sheet that collapsed to one column:
  // column widths 12/15.06/17.06/36/40/36/14 chars and 19 default 85px columns.
  const colWidths = { 0: 102, 1: 128, 2: 145, 3: 306, 4: 340, 5: 306, 6: 119 };
  assert.equal(computeGridTableWidth({ colCount: 26, colWidths }), 3106);
});

test("missing or zero column widths fall back to the grid default", () => {
  assert.equal(computeGridTableWidth({ colCount: 3, colWidths: {} }), 45 + 85 * 3);
  assert.equal(computeGridTableWidth({ colCount: 1, colWidths: { 0: 200 } }), 45 + 200);
});

test("merged bands become master spans and hide covered cells", () => {
  const layout = computeGridMergeLayout(
    [
      { startRow: 0, startCol: 0, endRow: 0, endCol: 6 },
      { startRow: 1, startCol: 0, endRow: 1, endCol: 6 },
      { startRow: 2, startCol: 0, endRow: 4, endCol: 2 },
    ],
    10,
    8
  );
  assert.deepEqual(layout.spans.get("0,0"), { colSpan: 7, rowSpan: 1 });
  assert.deepEqual(layout.spans.get("2,0"), { colSpan: 3, rowSpan: 3 });
  assert.equal(layout.covered.has("0,0"), false);
  assert.equal(layout.covered.has("0,6"), true);
  assert.equal(layout.covered.has("4,2"), true);
  assert.equal(layout.covered.has("3,3"), false);
  assert.equal(layout.covered.size, 6 + 6 + 8);
});

test("merges are clamped to the rendered grid and out-of-range ones are dropped", () => {
  const layout = computeGridMergeLayout(
    [
      { startRow: -2, startCol: -1, endRow: 0, endCol: 1 },
      { startRow: 5, startCol: 0, endRow: 99, endCol: 99 },
      { startRow: 40, startCol: 0, endRow: 41, endCol: 2 },
      { startRow: "x", startCol: 0, endRow: 1, endCol: 1 },
    ],
    6,
    4
  );
  assert.deepEqual(layout.spans.get("0,0"), { colSpan: 2, rowSpan: 1 });
  assert.deepEqual(layout.spans.get("5,0"), { colSpan: 4, rowSpan: 1 });
  assert.equal(layout.spans.has("40,0"), false);
  assert.equal(layout.spans.size, 2);
});

test("an overlapping master cell is never removed as covered", () => {
  const layout = computeGridMergeLayout(
    [
      { startRow: 0, startCol: 0, endRow: 0, endCol: 3 },
      { startRow: 0, startCol: 2, endRow: 0, endCol: 4 },
    ],
    2,
    6
  );
  assert.equal(layout.covered.has("0,2"), false);
  assert.equal(layout.covered.has("0,4"), true);
});
