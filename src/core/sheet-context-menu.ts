import { Menu, Modal, type App } from "obsidian";
import type { SpreadsheetGridDelegate } from "../../vendor/office-suite/src/presentation/spreadsheet/spreadsheet-grid";
import type { SpreadsheetToolbarDelegate } from "../../vendor/office-suite/src/presentation/spreadsheet/spreadsheet-toolbar";
import type { SheetData } from "../../vendor/office-suite/src/domain/spreadsheet";
import { getCurrentLanguage, t } from "../i18n";
import { showFunctionPicker } from "../formula/picker";
import type { DataTools } from "./sheet-data-ui";
import { headerIndex, type SelectionGrid } from "./sheet-selection";

const tr = (zh: string, en: string) => getCurrentLanguage() === "zh" ? zh : en;
type Delegate = SpreadsheetGridDelegate & SpreadsheetToolbarDelegate & { currentSheet: SheetData; readOnly: boolean };
type Add = (label: string, icon: string, run: () => void | Promise<void>) => void;

export function contextMenu(event: MouseEvent, valid: () => boolean, build: (add: Add, separate: () => void) => void) {
  event.preventDefault();
  event.stopPropagation();
  const menu = new Menu();
  build((label, icon, run) => {
    menu.addItem(item => item.setTitle(label).setIcon(icon).onClick(() => { if (valid()) return run(); }));
  }, () => menu.addSeparator());
  menu.showAtMouseEvent(event);
}

function resize(app: App, title: string, value: number, min: number, apply: (size: number) => void) {
  const modal = new Modal(app);
  modal.titleEl.setText(`${title} (px)`);
  const form = modal.contentEl.createEl("form");
  const input = form.createEl("input", { type: "number", value: String(value),
    attr: { min: String(min), required: "", "aria-label": title } });
  form.createEl("button", { type: "submit", cls: "mod-cta", text: tr("确定", "OK") });
  form.createEl("button", { type: "button", text: tr("取消", "Cancel") }).onclick = () => modal.close();
  form.onsubmit = event => {
    event.preventDefault();
    const size = input.valueAsNumber;
    modal.close();
    if (size !== value) apply(size);
  };
  modal.open();
  input.focus();
  input.select();
}

const between = (n: number, a: number, b: number) => n >= Math.min(a,b) && n <= Math.max(a,b);

export function bindSheetMenu(container: HTMLElement, app: App, grid: SelectionGrid, d: Delegate, data: DataTools) {
  container.oncontextmenu = event => {
    const target = event.target as HTMLElement;
    if (d.readOnly || grid.isEditing || target.closest("input,textarea,button,[contenteditable=true]")) return;
    const hit = target.closest<HTMLElement>("td.sheet-cell,.sheet-row-header,.sheet-col-header,.sheet-corner-header");
    if (!hit) return;
    const sheet = d.currentSheet;
    const axis = hit.matches(".sheet-row-header") ? "row" : hit.matches(".sheet-col-header") ? "col" : undefined;
    const corner = hit.matches(".sheet-corner-header");
    const old = grid.selectionRange;
    const inRows = (r: number) => between(r, old.startRow, old.endRow);
    const inCols = (c: number) => between(c, old.startCol, old.endCol);
    container.focus({ preventScroll: true });
    if (corner) grid.selectAll(sheet);
    else if (axis) {
      const index = headerIndex(hit, axis);
      if (!(index >= 0 && index < (axis === "row" ? sheet.rowCount : sheet.colCount))) return;
      const selected = axis === "row" ? inRows(index) && inCols(0) && inCols(sheet.colCount - 1)
        : inCols(index) && inRows(0) && inRows(sheet.rowCount - 1);
      if (!selected) grid.selectHeader(sheet, axis, index);
    } else {
      const row = Number(hit.dataset.row), col = Number(hit.dataset.col);
      if (!inRows(row) || !inCols(col)) grid.selectCell(row, col, sheet);
    }
    const notify = () => d.onSelectionChange(grid.activeCell, grid.selectionRange);
    notify();
    const range = grid.selectionRange;
    const singleRow = range.startRow === range.endRow, singleCol = range.startCol === range.endCol;
    const { row, col } = grid.activeCell;
    const valid = () => container.isConnected && !d.readOnly && d.currentSheet === sheet && grid.selectionRange === range;
    contextMenu(event, valid, (add, separate) => {
      add(tr("复制", "Copy"), "copy", () => d.onCopy());
      add(tr("粘贴", "Paste"), "clipboard-paste", () => d.onPaste());
      add(tr("清空单元格", "Clear cells"), "eraser", () => d.onClear());
      if (!axis && !corner && singleRow && singleCol) {
        add(tr("编辑单元格", "Edit cell"), "pencil", () => {
          const td = container.querySelector<HTMLTableCellElement>(`td[data-row="${row}"][data-col="${col}"]`);
          if (td) grid.startInCellEdit(row, col, td, sheet, d);
        });
        add(t("sheetFunctions"), "function-square", () => { showFunctionPicker(app, name => { if (valid()) d.onInsertFunction(name); }); });
      }
      // The engine shifts one axis at a time. Never silently change only one of several selected rows or columns.
      if (!corner && axis !== "col" && singleRow) {
        separate();
        add(t("sheetRowAdd"), "rows-3", () => d.onInsertRow());
        add(t("sheetRowRemove"), "trash-2", () => d.onDeleteRow());
      }
      if (!corner && axis !== "row" && singleCol) {
        if (axis || !singleRow) separate();
        add(t("sheetColAdd"), "columns-3", () => d.onInsertColumn());
        add(t("sheetColRemove"), "trash-2", () => d.onDeleteColumn());
      }
      if (axis && (axis === "row" ? singleRow : singleCol)) {
        const rows = axis === "row";
        const label = rows ? tr("行高", "Row height") : tr("列宽", "Column width");
        add(label, rows ? "move-vertical" : "move-horizontal", () => {
          resize(app, label, rows ? sheet.rowHeights[row] || 24 : sheet.colWidths[col] || 85, rows ? 18 : 30, size => {
            if (!valid()) return;
            if (rows) d.onRowResized(row, size);
            else d.onColumnResized(col, size);
          });
        });
      }
      if (!corner && axis !== "row") {
        separate();
        data.addSortItems(add);
        const filtering = grid.filters.has(sheet);
        add(filtering ? tr("关闭筛选", "Turn off filter") : tr("筛选", "Filter"), "filter", () => data.toggleFilter());
      }
      separate();
      add(t("sheetUndo"), "undo-2", () => d.onUndo());
      add(t("sheetRedo"), "redo-2", () => d.onRedo());
      if (!corner) add(tr("全选工作表", "Select entire sheet"), "grid-3x3", () => { grid.selectAll(sheet); notify(); });
    });
  };
}
