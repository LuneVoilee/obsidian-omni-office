import { refreshArea, VisibleRows, type Filter } from "./sheet-data";
import { colToIndex } from "./sheet-columns";
import { ROW_HEADER_WIDTH } from "../../vendor/office-suite/src/presentation/spreadsheet/grid-layout";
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

  readonly filters = new WeakMap<SheetData, Filter>();
  onFormat?: (format?: string) => void;
  onFilter?: (filter?: Filter) => void;
  decorate?: (td: HTMLTableCellElement, filter: Filter) => void;
  private original?: SheetData;
  private visibleRows?: VisibleRows;
  get hiddenRows() { return this.visibleRows?.hidden; }
  rowHeaderWidth = ROW_HEADER_WIDTH;
  columnHeaderHeight = 24;
  private painted?: HTMLTableElement;
  private stopResize?: () => void;

  override render(...args: Parameters<SpreadsheetGrid["render"]>) {
    this.stopResize?.();
    this.zoom.attach(args[0], args[1]);
    const [container, sheet, delegate, book] = args;
    this.original = sheet;
    let filter = this.filters.get(sheet);
    if (filter && (filter.rows !== sheet.rowCount || filter.cols !== sheet.colCount)) {
      this.filters.delete(sheet);
      filter = undefined;
    }
    if (filter) refreshArea(sheet, filter);
    this.onFilter?.(filter);
    const rows = this.visibleRows = filter?.rules.size ? new VisibleRows(sheet, filter) : undefined;
    if (!rows?.hidden.size) super.render(...args);
    else {
      // Project the engine's viewport only. Restore absolute coordinates before
      // it handles selection, editing, formula references or row resizing.
      const rowHeights: SheetData["rowHeights"] = {};
      for (const [r,h] of Object.entries(sheet.rowHeights)) if (!rows.hidden.has(+r)) rowHeights[rows.index(+r)] = h;
      const cells = new Proxy(sheet.cells, { get(target, key) {
        if (typeof key !== "string") return undefined;
        const comma = key.indexOf(",");
        return target[comma < 0 ? key : rows.source(Number(key.slice(0,comma))) + key.slice(comma)];
      } });
      const merges = sheet.merges?.filter(m => !rows.hidden.has(m.startRow)).map(m => ({ ...m,
        startRow: rows.index(m.startRow), endRow: rows.index(m.endRow + 1) - 1 }));
      const top = container.scrollTop, left = container.scrollLeft;
      if (rows.hidden.has(this.activeCell.row)) this.selectHeaderCell(filter!.top, this.activeCell.col);
      super.render(container, { ...sheet, cells, merges, rowHeights, rowCount: sheet.rowCount - rows.hidden.size }, delegate, book);
      const reveal = this["reveal"];
      if (reveal) this["reveal"] = (r,c) => reveal(rows.index(r),c);
      container.scrollTop = top;
      container.scrollLeft = left;
    }
    // Substitute the live header dimensions in the engine's fixed scroll extent.
    const canvas = container.querySelector<HTMLElement>(":scope > .sheet-virtual-canvas");
    if (canvas) canvas.setCssStyles({
      width: `calc(${canvas.style.width} - ${ROW_HEADER_WIDTH}px + var(--omni-row-header-width))`,
      height: `calc(${canvas.style.height} - 24px + var(--omni-column-header-height))`,
    });
    if (!this.readOnly) this.stopResize = bindResizePreview(args[0], args[1], args[2], headerIndex);
  }

  selectHeaderCell(row: number, col: number) {
    this.activeCell = { row, col };
    this.selectionRange = { startRow: row, endRow: row, startCol: col, endCol: col };
  }

  override startInCellEdit(...args: Parameters<SpreadsheetGrid["startInCellEdit"]>) {
    args[3] = this.original ?? args[3];
    super.startInCellEdit(...args);
  }

  override refreshValues(sheet: SheetData, dirty: Set<string>) {
    const filter = this.filters.get(sheet);
    if (filter && refreshArea(sheet, filter)) {
      this.refreshFilter?.();
      return;
    }
    if (filter?.rules.size) {
      for (const key of dirty) {
        const [r,c] = key.split(",").map(Number);
        if (r > filter.top && r <= filter.bottom && filter.rules.has(c)) {
          this.refreshFilter?.();
          return;
        }
      }
    }
    super.refreshValues(sheet,dirty);
  }

  refreshFilter?: () => void;

  override selectAll(sheet: SheetData) { super.selectAll(this.original ?? sheet); }

  override renderCellContent(...args: Parameters<SpreadsheetGrid["renderCellContent"]>) {
    super.renderCellContent(...args);
    const filter = this.original && this.filters.get(this.original);
    const td = args[0];
    if (filter && Number(td.dataset.row) === filter.top && Number(td.dataset.col) >= filter.left && Number(td.dataset.col) <= filter.right) {
      this.decorate?.(td, filter);
    }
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
    this.original = this.visibleRows = this.painted = undefined;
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
      const next = rows.at(rows.offset(row) + step * Math.max(1, height - this.columnHeaderHeight));
      row = next === row ? row + step : next;
    }
    this.selectCell(row, col, sheet, extend);
  }

  override selectCell(row: number, col: number, sheet: SheetData, extend = false) {
    sheet = this.original ?? sheet;
    const rows = this.visibleRows;
    if (rows?.hidden.has(row)) {
      const previous = extend ? this.selectionRange.endRow : this.activeCell.row;
      row = rows.source(rows.index(row) - Number(row < previous));
      if (row >= sheet.rowCount) row = previous;
    }
    super.selectCell(row, col, sheet, extend);
    if (sheet.rowCount * sheet.colCount <= 5000 || this.rowHeaderWidth > ROW_HEADER_WIDTH || this.columnHeaderHeight > 24) {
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
    if (this.tableEl && this.tableEl !== this.painted) {
      this.painted = this.tableEl;
      // Each newly painted window includes the engine's row gutter in its inline width.
      this.tableEl.setCssStyles({
        width: `calc(${this.tableEl.style.width} - ${ROW_HEADER_WIDTH}px + var(--omni-row-header-width))`,
      });
      const rows = this.visibleRows;
      if (rows?.hidden.size) for (const tr of Array.from(this.tableEl.tBodies[0].rows)) {
        const header = tr.cells[0];
        const r = rows.source(Number(header.textContent) - 1);
        if (header.firstChild) header.firstChild.nodeValue = String(r + 1);
        for (const td of Array.from(tr.cells).slice(1)) td.dataset.row = String(r);
      }
    }
    super.updateSelectionHighlights();
    const { row, col } = this.activeCell;
    this.onFormat?.(this.original?.cells[`${row},${col}`]?.style?.numberFormat);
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
