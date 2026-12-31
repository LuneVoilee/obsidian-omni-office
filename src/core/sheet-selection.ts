import { colToIndex } from "./sheet-columns";
import { GridAxis } from "../../vendor/office-suite/src/presentation/spreadsheet/grid-axis";
import { bindResizePreview } from "./sheet-resize";
import { SheetZoom } from "./sheet-zoom";
import { SpreadsheetGrid, type SpreadsheetGridDelegate } from "../../vendor/office-suite/src/presentation/spreadsheet/spreadsheet-grid";
import type { SheetData } from "../../vendor/office-suite/src/domain/spreadsheet";

type Axis = "row" | "col";

/** Headers in a virtual window carry absolute sheet labels. */
export function headerIndex(header: Element, axis: Axis) {
  const label = header.textContent?.trim() ?? "";
  return (axis === "row" ? Number(label) : colToIndex(label)) - 1;
}

export function dataEdge(sheet: SheetData, row: number, col: number, axis: Axis, step: number) {
  const start = axis === "row" ? row : col;
  const limit = step < 0 ? 0 : (axis === "row" ? sheet.rowCount : sheet.colCount) - 1;
  const filled = (i: number) => {
    const cell = sheet.cells[axis === "row" ? `${i},${col}` : `${row},${i}`];
    return !!cell?.formula || (cell?.value != null && cell.value !== "");
  };
  if (step > 0 ? start >= limit : start <= limit) return start;
  let i = start + step;
  if (filled(start) && filled(i)) {
    while (i !== limit && filled(i + step)) i += step;
  } else {
    while (i !== limit && !filled(i)) i += step;
  }
  return i;
}

export class SelectionGrid extends SpreadsheetGrid {
  readonly zoom = new SheetZoom();

  private stopResize?: () => void;

  override render(...args: Parameters<SpreadsheetGrid["render"]>) {
    this.stopResize?.();
    this.zoom.attach(args[0], args[1]);
    super.render(...args);
    if (!this.readOnly) this.stopResize = bindResizePreview(args[0], args[1], args[2], headerIndex);
  }

  override applyCellStylesToDOM(td: HTMLTableCellElement, cell?: SheetData["cells"][string]) {
    super.applyCellStylesToDOM(td, cell);
    if (!td.dataset.hasBorder) return;
    const row = td.parentElement as HTMLTableRowElement;
    const above = (row.previousElementSibling as HTMLTableRowElement | null)?.cells[td.cellIndex]
      ?? this.tableEl?.tHead?.rows[0]?.cells[td.cellIndex];
    const before = td.previousElementSibling as HTMLElement | null;
    const separate = this.tableEl?.parentElement?.classList.contains("sheet-virtual-canvas");
    for (const side of ["top", "left", "bottom", "right"]) {
      const prop = `--omni-cell-border-${side}`;
      const source = td.style.getPropertyValue(prop);
      if (!source) continue;
      const line = source.replace(/#000000$/i, "var(--omni-frame-ink, #000000)");
      td.style.setProperty(prop, line);
      if (side !== "top" && side !== "left") continue;
      const neighbor = side === "top" ? above : before;
      if (!neighbor) continue;
      const opposite = `--omni-cell-border-${side === "top" ? "bottom" : "right"}`;
      const other = neighbor.style.getPropertyValue(opposite);
      // Separate borders double a shared stroke. In collapsed tables the earlier
      // cell's default gridline otherwise wins a tie against a thin source line.
      if (separate && other === line) td.setCssProps({ [prop]: "none" });
      else if (!separate && !other) neighbor.style.setProperty(opposite, line);
    }
  }

  override destroy() {
    this.stopResize?.();
    this.stopResize = undefined;
    this.zoom.dispose();
    super.destroy();
  }

  private dragAxis?: Axis;

  navigate(sheet: SheetData, key: string, ctrl: boolean, extend: boolean, height: number) {
    let { row, col } = this.activeCell;
    if (key === "Home") {
      col = 0;
      if (ctrl) row = 0;
    } else if (key === "End") {
      row = col = 0;
      for (const id in sheet.cells) {
        const [r, c] = id.split(",").map(Number);
        row = Math.max(row, r);
        col = Math.max(col, c);
      }
      for (const merge of sheet.merges ?? []) {
        row = Math.max(row, merge.endRow);
        col = Math.max(col, merge.endCol);
      }
    } else {
      const rows = new GridAxis(sheet.rowCount, 24, sheet.rowHeights);
      const step = key === "PageDown" ? 1 : -1;
      const next = rows.at(rows.offset(row) + step * Math.max(1, height - 24));
      row = next === row ? row + step : next;
    }
    this.selectCell(row, col, sheet, extend);
  }

  override selectCell(row: number, col: number, sheet: SheetData, extend = false) {
    super.selectCell(row, col, sheet, extend);
    if (sheet.rowCount * sheet.colCount <= 5000) {
      this.tableEl?.querySelector("td.sheet-cell-active")?.scrollIntoView?.({ block: "nearest", inline: "nearest" });
    }
  }

  move(sheet: SheetData, key: string, jump: boolean, extend: boolean) {
    const axis = key === "ArrowUp" || key === "ArrowDown" ? "row" : "col";
    const step = key === "ArrowUp" || key === "ArrowLeft" ? -1 : 1;
    const { endRow, endCol } = this.selectionRange;
    const point = extend ? { row: endRow, col: endCol } : { ...this.activeCell };
    point[axis] = jump ? dataEdge(sheet, point.row, point.col, axis, step) : point[axis] + step;
    this.selectCell(point.row, point.col, sheet, extend);
  }

  selectHeader(sheet: SheetData, axis: Axis, index: number, extend = false) {
    const row = axis === "row";
    const { startRow, startCol } = this.selectionRange;
    this.activeCell = { row: row ? index : 0, col: row ? 0 : index };
    this.selectionRange = {
      startRow: row ? (extend ? startRow : index) : 0,
      startCol: row ? 0 : (extend ? startCol : index),
      endRow: row ? index : sheet.rowCount - 1,
      endCol: row ? sheet.colCount - 1 : index,
    };
    this.updateSelectionHighlights();
  }

  bindHeaders(container: HTMLElement, sheet: () => SheetData, delegate: SpreadsheetGridDelegate) {
    const select = (event: MouseEvent, drag: boolean) => {
      const target = event.target as HTMLElement;
      if (!drag) this.dragAxis = undefined;
      if (this.isEditing || target.closest(".sheet-row-resizer,.sheet-col-resizer")) return;
      const header = target.closest(".sheet-row-header,.sheet-col-header");
      if (!header) return;
      const axis = header.classList.contains("sheet-row-header") ? "row" : "col";
      if (drag && axis !== this.dragAxis) return;
      event.preventDefault();
      container.focus({ preventScroll: true });
      this.dragAxis = axis;
      this.isSelecting = true;
      this.selectHeader(sheet(), axis, headerIndex(header, axis), drag || event.shiftKey);
      delegate.onSelectionChange(this.activeCell, this.selectionRange);
    };
    container.onmousedown = event => { if (event.button === 0) select(event, false); };
    container.onmouseover = event => { if (this.isSelecting && this.dragAxis) select(event, true); };
  }

  override expandSelectionTo(row: number, col: number) {
    if (this.dragAxis === "row") col = this.selectionRange.endCol;
    if (this.dragAxis === "col") row = this.selectionRange.endRow;
    super.expandSelectionTo(row, col);
  }

  override updateSelectionHighlights() {
    super.updateSelectionHighlights();
    const table = this.tableEl;
    if (!table) return;
    const { startRow, startCol, endRow, endCol } = this.selectionRange;
    const top = Math.min(startRow, endRow), bottom = Math.max(startRow, endRow);
    const left = Math.min(startCol, endCol), right = Math.max(startCol, endCol);
    for (const header of Array.from(table.querySelectorAll(".sheet-row-header,.sheet-col-header"))) {
      const row = header.classList.contains("sheet-row-header");
      const i = headerIndex(header, row ? "row" : "col");
      header.classList.toggle("omni-selected-header", row ? i >= top && i <= bottom : i >= left && i <= right);
    }
    for (const td of Array.from(table.querySelectorAll<HTMLTableCellElement>("td.sheet-cell-selected,td[data-omni-border]"))) {
      const r = Number(td.dataset.row), c = Number(td.dataset.col);
      const edges: string[] = [];
      if (td.classList.contains("sheet-cell-selected")) {
        if (r === top) edges.push("top");
        if (r + td.rowSpan - 1 >= bottom) edges.push("bottom");
        if (c === left) edges.push("left");
        if (c + td.colSpan - 1 >= right) edges.push("right");
      }
      if (!edges.length) delete td.dataset.omniBorder;
      else if (td.dataset.omniBorder !== edges.join(" ")) td.dataset.omniBorder = edges.join(" ");
    }
  }
}
