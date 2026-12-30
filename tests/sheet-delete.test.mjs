import test from "node:test";
import assert from "node:assert/strict";
import Module from "node:module";
import { DOMParser } from "@xmldom/xmldom";
import stub from "./obsidian-stub.cjs";
import { loadSource } from "./bundle.mjs";

const load = Module._load;
Module._load = function (id, ...args) {
  return id === "obsidian" ? stub : load.call(this, id, ...args);
};
const { metadataObstruction, needsPaneMigration, showSheetDeleteDialog } = await loadSource("src/core/sheet-delete.ts")
  .finally(() => { Module._load = load; });

test("whole sheet deletion never moves pane anchors, local grid shifts still require migration", () => {
  for (const state of ["frozen", "split"]) {
    const doc = new DOMParser().parseFromString(
      `<worksheet><sheetViews><sheetView><pane state="${state}" ySplit="1" topLeftCell="A2"/></sheetView></sheetViews></worksheet>`,
      "application/xml",
    );
    assert.equal(needsPaneMigration(doc, false, "sheet"), false);
    assert.equal(needsPaneMigration(doc, true, "sheet"), false);
    for (const axis of ["row", "col"]) {
      assert.equal(needsPaneMigration(doc, false, axis), false);
      assert.equal(needsPaneMigration(doc, true, axis), true);
    }
  }
});

test("sheet deletion checks actual extension and hyperlink references, not unrelated metadata", () => {
  const parse = body => new DOMParser().parseFromString(
    `<worksheet xmlns:x="urn:test">${body}</worksheet>`, "application/xml",
  );
  const doc = parse(`<sheetProtection/><ignoredErrors/><rowBreaks/><colBreaks/><sortState/>
    <extLst><ext><x:f>Other!A1</x:f><x:f>Sheet10!B2</x:f></ext></extLst>
    <hyperlinks><hyperlink location="'Tax Table'!C3"/></hyperlinks>`);
  assert.equal(metadataObstruction(doc, false, "sheet", "Sheet1"), undefined);
  assert.equal(metadataObstruction(doc, false, "sheet", "sheet10"), "extLst");
  assert.equal(metadataObstruction(doc, false, "sheet", "Tax Table"), "hyperlinks");
  assert.equal(metadataObstruction(doc, true, "sheet", "Data"), "sheetProtection");
  assert.equal(metadataObstruction(doc, true, "row", "Data"), "extLst");
  assert.equal(metadataObstruction(parse("<extLst/>"), true, "sheet", "Sheet10"), undefined);
});

test("only the destructive action gets the sheet delete style and invokes removal", (t) => {
  let buttons, removed = 0;
  t.mock.method(stub.Modal.prototype, "open", function () {
    buttons = this.contentEl.children.at(-1).children;
  });
  const show = () => showSheetDeleteDialog({}, {
    title: "Delete Sheet10?", description: "Remove all data", cancel: "Cancel", confirm: "Delete sheet",
  }, () => removed++);
  show();
  assert.equal(buttons[0].dataset.omniAction, undefined);
  buttons[0].onclick();
  assert.equal(removed, 0);
  show();
  assert.equal(buttons[1].dataset.omniAction, "delete-sheet");
  buttons[1].onclick();
  assert.equal(removed, 1);
});
