import test from "node:test";
import assert from "node:assert/strict";
import { createRequire } from "node:module";
import { installBrowserGlobals } from "./setup-globals.cjs";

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

const { loadSource } = await import("./bundle.mjs");
const fragment = await loadSource("src/embed/fragment.ts");
const format = await loadSource("src/embed/format.ts");
const lifecycle = await loadSource("src/embed/lifecycle.ts");
const sheetRenderer = await loadSource("src/embed/renderers/sheet.ts");
const pptxRenderer = await loadSource("src/embed/renderers/pptx.ts");
const pdfRenderer = await loadSource("src/embed/renderers/pdf.ts");

test("fragment grammar: page forms, docx headings, sheet ranges", () => {
  const { parseFragment } = fragment;
  assert.equal(parseFragment("", "pdf"), null);
  assert.equal(parseFragment("   ", "docx"), null);

  // Page syntax is shared by docx / pptx / pdf.
  assert.deepEqual(parseFragment("3", "pdf"), { type: "pages", start: 3, end: 3, raw: "3" });
  assert.deepEqual(parseFragment("page=2~5", "pptx"), {
    type: "pages",
    start: 2,
    end: 5,
    raw: "page=2~5",
  });
  assert.equal(parseFragment("5~", "pdf").end, fragment.OPEN_END);
  assert.equal(parseFragment("page=8~3", "docx").start, 3);
  assert.equal(parseFragment("page=8~3", "docx").end, 8);
  // Unambiguous page typos never silently become a heading.
  assert.equal(parseFragment("page=0", "docx"), null);
  assert.equal(parseFragment("page=abc", "docx"), null);

  // PPTX Markdown export emits `#slide=N`; only PPTX accepts the slide prefix.
  assert.deepEqual(parseFragment("slide=4", "pptx"), { type: "pages", start: 4, end: 4, raw: "slide=4" });
  assert.deepEqual(parseFragment("SLIDE=2~6", "pptx"), {
    type: "pages",
    start: 2,
    end: 6,
    raw: "SLIDE=2~6",
  });
  assert.equal(parseFragment("slide=4~", "pptx").end, fragment.OPEN_END);
  assert.equal(parseFragment("slide=0", "pptx"), null);
  assert.equal(parseFragment("slide=abc", "pptx"), null);
  assert.equal(parseFragment("slide=4", "pdf"), null);
  assert.equal(parseFragment("slide=4", "docx").type, "heading", "non-pptx slide= is heading text");

  // Non-page text is a heading fragment for docx only.
  assert.deepEqual(parseFragment("结论", "docx"), { type: "heading", text: "结论", raw: "结论" });
  assert.equal(parseFragment("conclusion", "pdf"), null);
  assert.equal(parseFragment("2", "sheet").type, "sheet");

  // Sheet fragments.
  const withSheet = parseFragment("汇总表!A1:C3", "sheet");
  assert.equal(withSheet.type, "sheetRange");
  assert.equal(withSheet.sheet, "汇总表");
  assert.deepEqual(withSheet.range, { sc: 1, sr: 1, ec: 3, er: 3 });
  assert.equal(withSheet.isRowForm, false);

  const rowForm = parseFragment("5:20", "sheet");
  assert.equal(rowForm.type, "sheetRange");
  assert.equal(rowForm.isRowForm, true);
  assert.equal(rowForm.range.ec, 0);
  assert.equal(rowForm.range.sr, 5);

  // "!" split uses the LAST bang so sheet names may contain punctuation.
  const bang = parseFragment("Q1!Plan!B2:D4", "sheet");
  assert.equal(bang.sheet, "Q1!Plan");
  assert.deepEqual(bang.range, { sc: 2, sr: 2, ec: 4, er: 4 });

  // Reversed ranges normalize.
  const reversed = parseFragment("A5:B2", "sheet");
  assert.deepEqual(reversed.range, { sc: 1, sr: 2, ec: 2, er: 5 });

  assert.deepEqual(parseFragment("Data", "sheet"), { type: "sheet", name: "Data", raw: "Data" });
});

test("splitLinkFragment splits at the first # and decodes URI components", () => {
  const { splitLinkFragment } = fragment;
  assert.equal(splitLinkFragment("no-fragment.docx"), null);
  assert.deepEqual(splitLinkFragment("docs/my%20report.docx#page=2"), {
    path: "docs/my report.docx",
    fragmentRaw: "page=2",
  });
  assert.deepEqual(splitLinkFragment("deck.pptx#3~4"), { path: "deck.pptx", fragmentRaw: "3~4" });
});

test("size syntax: px alias forms and safe CSS declarations", () => {
  const { parseEmbedSize } = format;
  assert.equal(parseEmbedSize(""), null);
  assert.equal(parseEmbedSize(null), null);
  assert.deepEqual(parseEmbedSize("300"), { width: "300px" });
  assert.deepEqual(parseEmbedSize("300x200"), { width: "300px", height: "200px" });
  assert.deepEqual(parseEmbedSize("x200"), { height: "200px" });
  assert.deepEqual(parseEmbedSize("width:50%;max-height:240px"), {
    width: "50%",
    maxHeight: "240px",
  });
  assert.equal(parseEmbedSize("width:300"), null, "unitless CSS sizes are rejected");
  assert.equal(parseEmbedSize("width:url(evil)"), null);
  assert.equal(parseEmbedSize("foo:bar"), null);
});

test("fragment badges describe every fragment kind", () => {
  const { fragmentBadge } = format;
  assert.equal(fragmentBadge("pdf", undefined), null);
  assert.ok(fragmentBadge("pdf", { type: "pages", start: 2, end: 2, raw: "2" }).includes("2"));
  assert.ok(
    fragmentBadge("pdf", { type: "pages", start: 2, end: 6, raw: "2~6" }).includes("6"),
  );
  assert.ok(
    fragmentBadge("pptx", { type: "pages", start: 1, end: 3, raw: "1~3" }).includes("3"),
  );
  assert.ok(
    fragmentBadge("docx", { type: "heading", text: "Chapter One", raw: "Chapter One" }).includes(
      "Chapter One",
    ),
  );
  assert.ok(fragmentBadge("sheet", { type: "sheet", name: "Data", raw: "Data" }).includes("Data"));
  assert.ok(
    fragmentBadge("sheet", {
      type: "sheetRange",
      sheet: "S",
      range: { sc: 1, sr: 1, ec: 3, er: 4 },
      isRowForm: false,
      raw: "S!A1:C4",
    }).includes("A1:C4"),
  );
  assert.ok(
    fragmentBadge("sheet", {
      type: "sheetRange",
      range: { sc: 1, sr: 3, er: 7 },
      isRowForm: true,
      raw: "3:7",
    }).includes("3"),
  );
});

test("renderer range helpers clamp fragments to document bounds", () => {
  const slide = pptxRenderer.computeSlideRange;
  assert.deepEqual(slide(10, undefined), { start: 1, end: 10, fromFragment: false });
  assert.deepEqual(slide(10, { type: "pages", start: 3, end: 4, raw: "3~4" }), {
    start: 3,
    end: 4,
    fromFragment: true,
  });
  assert.deepEqual(slide(10, { type: "pages", start: 8, end: fragment.OPEN_END, raw: "8~" }), {
    start: 8,
    end: 10,
    fromFragment: true,
  });
  assert.deepEqual(slide(10, { type: "pages", start: 99, end: 120, raw: "99~120" }), {
    start: 10,
    end: 10,
    fromFragment: true,
  });

  const pdf = pdfRenderer.computePdfPageRange;
  assert.deepEqual(pdf(12, undefined), { start: 1, end: 12, fromFragment: false });
  assert.deepEqual(pdf(12, { type: "pages", start: 4, end: 4, raw: "4" }), {
    start: 4,
    end: 4,
    fromFragment: true,
  });
  assert.deepEqual(pdf(12, { type: "pages", start: 4, end: fragment.OPEN_END, raw: "4~" }), {
    start: 4,
    end: 12,
    fromFragment: true,
  });
});

test("sheet embed window: fragment clipping, row caps and merge clipping", () => {
  const { computeSheetWindow, computeWindowMerges, effectiveSheetSize, isEmptySheet } =
    sheetRenderer;
  const sheet = { rowCount: 50, colCount: 10 };

  const capped = computeSheetWindow(sheet, undefined, 5, 4);
  assert.deepEqual(capped, { r0: 0, c0: 0, r1: 4, c1: 3, truncated: true, empty: false });

  const exact = computeSheetWindow({ rowCount: 10, colCount: 5 }, undefined, 10, 5);
  assert.equal(exact.truncated, false);
  assert.equal(exact.empty, false);

  const ranged = computeSheetWindow(
    sheet,
    {
      type: "sheetRange",
      sheet: "S",
      range: { sc: 2, sr: 3, ec: 4, er: 9 },
      isRowForm: false,
      raw: "S!B3:D9",
    },
    100,
    30,
  );
  assert.deepEqual(ranged, { r0: 2, c0: 1, r1: 8, c1: 3, truncated: false, empty: false });

  // Read-only embeds tighten editor padding (40x26) to the occupied cells.
  const small = computeSheetWindow(
    { rowCount: 40, colCount: 26, cells: { "0,0": { value: "a" }, "2,3": { value: "b" } } },
    undefined,
    100,
    30,
  );
  assert.deepEqual(small, { r0: 0, c0: 0, r1: 2, c1: 3, truncated: false, empty: false });

  // A zero-sized sheet must not be reported as truncated, and a sheet whose
  // source carries no cells/merges is flagged empty so the renderer can say so.
  const empty = computeSheetWindow({ rowCount: 0, colCount: 0 }, undefined, 100, 30);
  assert.equal(empty.truncated, false);
  assert.equal(empty.empty, true);
  assert.deepEqual(empty, { r0: 0, c0: 0, r1: 0, c1: 0, truncated: false, empty: true });

  // A fragment whose start lies past the used range is clamped back inside it
  // instead of producing r0 > r1 (an unexplained blank table).
  const farRow = computeSheetWindow(
    sheet,
    {
      type: "sheetRange",
      sheet: "S",
      range: { sc: 5, sr: 999, ec: 6, er: 1000 },
      isRowForm: false,
      raw: "S!E999:F1000",
    },
    100,
    30,
  );
  assert.deepEqual(farRow, { r0: 49, c0: 4, r1: 49, c1: 5, truncated: false, empty: false });

  const farRows = computeSheetWindow(
    { rowCount: 10, colCount: 3 },
    { type: "sheetRange", sheet: "S", range: { sc: 1, sr: 200, ec: 0, er: 300 }, isRowForm: true, raw: "200:300" },
    100,
    30,
  );
  assert.deepEqual(farRows, { r0: 9, c0: 0, r1: 9, c1: 2, truncated: false, empty: false });

  // A range on a blank sheet collapses to the single placeholder cell.
  const blankRanged = computeSheetWindow(
    { rowCount: 40, colCount: 26, cells: {} },
    {
      type: "sheetRange",
      sheet: "S",
      range: { sc: 1, sr: 1, ec: 5, er: 5 },
      isRowForm: false,
      raw: "S!A1:E5",
    },
    100,
    30,
  );
  assert.deepEqual(blankRanged, { r0: 0, c0: 0, r1: 0, c1: 0, truncated: false, empty: true });

  assert.deepEqual(effectiveSheetSize({ rowCount: 40, colCount: 26, cells: { "2,3": { value: "b" } } }), {
    rows: 3,
    cols: 4,
  });
  assert.deepEqual(effectiveSheetSize({ rowCount: 0, colCount: 0, merges: [{ startRow: 0, startCol: 0, endRow: 1, endCol: 1 }] }), {
    rows: 2,
    cols: 2,
  });
  assert.equal(isEmptySheet({ rowCount: 40, colCount: 26 }), false, "dimensions-only sources are not empty");
  assert.equal(isEmptySheet({ rowCount: 40, colCount: 26, cells: {} }), true);
  assert.equal(isEmptySheet({ rowCount: 0, colCount: 0 }), true);
  assert.equal(isEmptySheet({ rowCount: 40, colCount: 26, merges: [{ startRow: 0, startCol: 0, endRow: 1, endCol: 1 }] }), false);

  const merges = [
    { startRow: 0, startCol: 0, endRow: 1, endCol: 1 },
    { startRow: 4, startCol: 4, endRow: 6, endCol: 5 }, // master outside the window
  ];
  const layout = computeWindowMerges(merges, 0, 0, 2, 2);
  assert.deepEqual(layout.spans.get("0,0"), { rowSpan: 2, colSpan: 2 });
  assert.equal(layout.covered.has("0,1"), true);
  assert.equal(layout.covered.has("1,1"), true);
  assert.equal(layout.spans.has("4,4"), false, "merges with masters outside the window are dropped");
});

test("TaskQueue bounds concurrency and cancels pending work", async () => {
  const { TaskQueue } = lifecycle;
  const queue = new TaskQueue(2);
  const started = [];
  const resolvers = [];
  const makeTask = (id) => () =>
    new Promise((resolve) => {
      started.push(id);
      resolvers.push(resolve);
    });

  const p1 = queue.run(makeTask("a"));
  const p2 = queue.run(makeTask("b"));
  const p3 = queue.run(makeTask("c"));
  await Promise.resolve();
  assert.deepEqual(started, ["a", "b"]);
  assert.equal(queue.activeCount, 2);
  assert.equal(queue.pendingCount, 1);

  resolvers[0]("done-a");
  await Promise.resolve();
  await Promise.resolve();
  assert.equal(await p1, "done-a");
  assert.deepEqual(started, ["a", "b", "c"]);
  assert.equal(queue.pendingCount, 0);

  resolvers[1]("done-b");
  resolvers[2]("done-c");
  assert.equal(await p2, "done-b");
  assert.equal(await p3, "done-c");

  // Pending tasks reject on dispose; running tasks settle normally.
  const p4 = queue.run(makeTask("d"));
  const p5 = queue.run(makeTask("e"));
  const p6 = queue.run(makeTask("f"));
  await Promise.resolve();
  let cancelled = false;
  p6.catch((err) => {
    cancelled = err instanceof Error;
  });
  queue.dispose();
  await Promise.resolve();
  assert.equal(cancelled, true);
  resolvers[3]("done-d");
  resolvers[4]("done-e");
  assert.equal(await p4, "done-d");
  assert.equal(await p5, "done-e");
  await assert.rejects(() => queue.run(async () => 1), /disposed/);
});

test("RenderGate invalidates stale tokens and TakeoverBudget trips after 2 takeovers", () => {
  const { RenderGate, TakeoverBudget } = lifecycle;
  const gate = new RenderGate();
  const first = gate.next();
  assert.equal(gate.isStale(first), false);
  assert.equal(gate.current(), first);
  gate.invalidate();
  assert.equal(gate.isStale(first), true);
  const second = gate.next();
  assert.equal(gate.isStale(second), false);
  assert.equal(gate.isStale(first), true);

  const budget = new TakeoverBudget(2);
  const node = {};
  assert.equal(budget.allow(node), true);
  assert.equal(budget.allow(node), true);
  assert.equal(budget.allow(node), false);
  assert.equal(budget.count(node), 2);
  assert.equal(budget.remaining(node), 0);
  budget.reset(node);
  assert.equal(budget.allow(node), true);
});


test("sheet previews filter blank axes before caps and keep sparse source coordinates", () => {
  const { previewGrid } = sheetRenderer;
  const sheet = {
    cells: {
      "0,0": { value: "  " }, "1,1": { style: { background: "red" } },
      "2,3": { value: "Title" }, "2,8": { value: false },
      "4,8": { value: 0 }, "9,5": { formula: "=1+1" },
      "999999,300": { formatted: "Later" }, "1000000,400": { value: "" },
    },
    merges: [{ startRow: 2, startCol: 3, endRow: 4, endCol: 5 }],
  };
  const grid = previewGrid(sheet, undefined, 3, 3);
  assert.deepEqual(grid.rows, [2,4,9]);
  assert.deepEqual(grid.cols, [3,5,8]);
  assert.deepEqual(grid.total, { rows: 4, cols: 4 });
  assert.equal(grid.truncated, true);
  assert.deepEqual(grid.layout.spans.get("0,0"), { rowSpan: 2, colSpan: 2 });
  assert.ok(grid.layout.covered.has("1,1"));
  const range = previewGrid(sheet, {type:"sheetRange",range:{sr:3,er:5,sc:9,ec:9}}, 10, 10);
  assert.deepEqual(range.rows, [2,4]);
  assert.deepEqual(range.cols, [8]);
  assert.equal(range.layout.spans.size, 0);
  assert.equal(range.truncated, false);
  const blank = previewGrid(sheet, {type:"sheetRange",range:{sr:1,er:2,sc:1,ec:2}}, 10, 10);
  assert.deepEqual(blank.rows, []);
  assert.deepEqual(blank.cols, []);
});
