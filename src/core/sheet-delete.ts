import { Modal, type App } from "obsidian";

const gridMetadata = [
  "extLst", "sheetProtection", "customSheetViews", "protectedRanges", "ignoredErrors",
  "rowBreaks", "colBreaks", "sortState", "hyperlinks",
];

// A grid shift moves local coordinates. Whole-sheet deletion leaves the other
// worksheets in place, but references in opaque XML cannot be rewritten.
export function metadataObstruction(doc: Document, local: boolean, axis: "row" | "col" | "sheet", name: string) {
  if (axis !== "sheet") {
    if (!local) return;
    if (needsPaneMigration(doc, local, axis)) return "pane";
    return gridMetadata.find(tag => doc.getElementsByTagName(tag).length > 0);
  }
  if (local) return doc.getElementsByTagName("sheetProtection").length ? "sheetProtection" : undefined;

  const target = name.toLowerCase();
  const pointsToTarget = (value: string) => {
    if (/\bINDIRECT\s*\(/i.test(value)) return true;
    if (!value.includes("!")) return false;
    for (const match of value.matchAll(/(?:'((?:[^']|'')+)'|([\p{L}\p{N}_.:]+))!/gu)) {
      const ref = match[1]?.replace(/''/g, "'") ?? match[2];
      if (ref.toLowerCase() === target || ref.includes(":")) return true;
    }
    return false;
  };
  for (const tag of ["extLst", "hyperlinks", "customSheetViews", "sortState"]) {
    for (const root of Array.from(doc.getElementsByTagNameNS("*", tag))) {
      for (const el of [root, ...Array.from(root.getElementsByTagName("*"))]) {
        if (Array.from(el.childNodes).some(node => pointsToTarget(node.nodeValue ?? ""))) return tag;
        if (Array.from(el.attributes).some(attr => pointsToTarget(attr.value))) return tag;
      }
    }
  }
}

// Pane anchors are sheet-local. Deleting a sheet leaves all surviving anchors intact.
export function needsPaneMigration(doc: Document, local: boolean, axis: "row" | "col" | "sheet") {
  return local && axis !== "sheet" && doc.getElementsByTagName("pane").length > 0;
}

export function showSheetDeleteDialog(
  app: App,
  labels: { title: string; description: string; cancel: string; confirm: string },
  remove: () => void,
) {
  const modal = new Modal(app);
  modal.titleEl.setText(labels.title);
  modal.contentEl.createEl("p", { text: labels.description });
  const buttons = modal.contentEl.createDiv({ cls: "modal-button-container" });
  buttons.createEl("button", { text: labels.cancel }).onclick = () => modal.close();
  const confirm = buttons.createEl("button", { text: labels.confirm, cls: "mod-warning" });
  confirm.dataset.omniAction = "delete-sheet";
  confirm.onclick = () => {
    modal.close();
    remove();
  };
  modal.open();
}
