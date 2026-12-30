import { Modal, type App } from "obsidian";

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
