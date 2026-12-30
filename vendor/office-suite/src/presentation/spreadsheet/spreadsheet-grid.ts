import { GridAxis } from "./grid-axis";
import {
  SheetData,
  WorkbookData,
  CellCoord,
  CellRange,
  CellData,
  cellEditText,
  cellKey,
  coordToA1,
  evaluateSheetFormulas,
} from "../../domain/spreadsheet";
import { applySheetGridLayout } from "./grid-layout";

export interface SpreadsheetGridDelegate {
  canEdit?(row:number,col:number):boolean;
  startFormula?(text:string):boolean;
  valid?(text:string):boolean;
  invalid?():false;
  onSelectionChange(activeCoord: CellCoord, range: CellRange): void;
  onCellEditFinished(row: number, col: number, rawValue: string): void;
  onColumnResized(colIdx: number, newWidth: number): void;
  onRowResized(rowIdx: number, newHeight: number): void;
  onUndo(): void;
  onRedo(): void;
  onCopy(): void;
  onPaste(): void | Promise<void>;
  onClear(): void;
  onToggleStyle(prop: "bold" | "italic" | "underline"): void;
}

export class SpreadsheetGrid {
  private container: HTMLElement | null = null;
  public tableEl: HTMLTableElement | null = null;

  public activeCell: CellCoord = { row: 0, col: 0 };
  public selectionRange: CellRange = { startRow: 0, startCol: 0, endRow: 0, endCol: 0 };
  public isSelecting = false;
  public isEditing = false;
  /** Read-only grids allow selection/copy but never mutate the workbook. */
  public readOnly = false;

  /** Managed global mouseup listener (bound once, removed in destroy()). */
  private readonly onWindowMouseUp = (): void => {
    this.isSelecting = false;
  };
  private selectionWindow?: Window;
  private cancelDrag?: () => void;
  private reveal?: (row: number, col: number) => void;
  private resize?: ResizeObserver;
  private finishEdit?: () => void;
  private sheet?: SheetData;


  render(
    container: HTMLElement,
    sheet: SheetData,
    delegate: SpreadsheetGridDelegate,
    workbook?: WorkbookData
  ): void {
    const same = this.sheet === sheet;
    if (this.sheet && !same && this.sheet.id !== sheet.id) {
      this.activeCell = { row: 0, col: 0 };
      this.selectionRange = { startRow: 0, startCol: 0, endRow: 0, endCol: 0 };
    }
    const top = same ? container.scrollTop || 0 : 0;
    const left = same ? container.scrollLeft || 0 : 0;
    this.unbind();
    this.sheet = sheet;
    this.container = container;
    container.empty();
    if(workbook?.csvSource) evaluateSheetFormulas(sheet, workbook);
    this.bindWindowMouseUp();
    this.bindKeyboardEvents(container, sheet, delegate);
    const rows = new GridAxis(sheet.rowCount, 24, sheet.rowHeights);
    const cols = new GridAxis(sheet.colCount, 85, sheet.colWidths);
    if (sheet.rowCount * sheet.colCount <= 5000) {
      this.paint(container, sheet, delegate, 0, 0, rows.count, cols.count, 0, 0);
      container.scrollTop = top;
      container.scrollLeft = left;
      return;
    }
    const canvas = container.createDiv({ cls: "sheet-virtual-canvas" });
    canvas.setCssStyles({ position: "relative", width: `${45 + cols.offset(cols.count)}px`, height: `${24 + rows.offset(rows.count)}px` });
    container.scrollTop = top;
    container.scrollLeft = left;
    let r0 = -1, c0 = -1, r1 = -1, c1 = -1;
    const update = () => {
      if (this.container !== container || this.sheet !== sheet) return;
      const y = container.scrollTop || 0, x = container.scrollLeft || 0;
      const first = rows.at(y), start = cols.at(x);
      const last = rows.at(y + (container.clientHeight || 720));
      const end = cols.at(x + (container.clientWidth || 1200));
      if (first >= r0 && start >= c0 && last < r1 && end < c1) return;
      if (this.finishEdit) { this.finishEdit(); return; }
      this.cancelDrag?.();
      r0 = Math.max(0, first - 8);
      c0 = Math.max(0, start - 4);
      r1 = Math.min(rows.count, last + 10);
      c1 = Math.min(cols.count, end + 6);
      canvas.empty();
      this.paint(canvas, sheet, delegate, r0, c0, r1, c1, rows.offset(r0), cols.offset(c0));
    };
    this.reveal = (r, c) => {
      const y = rows.offset(r), x = cols.offset(c);
      if (y < container.scrollTop || rows.offset(r + 1) + 24 > container.scrollTop + (container.clientHeight || 720)) container.scrollTop = y;
      if (x < container.scrollLeft || cols.offset(c + 1) + 45 > container.scrollLeft + (container.clientWidth || 1200)) container.scrollLeft = x;
      update();
    };
    container.onscroll = update;
    if (typeof ResizeObserver !== "undefined") {
      this.resize = new ResizeObserver(update);
      this.resize.observe(container);
    }
    update();
  }

  private paint(container: HTMLElement, sheet: SheetData, delegate: SpreadsheetGridDelegate,
                r0: number, c0: number, r1: number, c1: number, top: number, left: number): void {
    const table = container.createEl("table", { cls: "sheet-table omni-table" });
    this.tableEl = table;
    if (this.reveal) table.setCssStyles({ position: "absolute", top: `${top}px`, left: `${left}px` });

    // Header Row (A, B, C...)
    const thead = table.createEl("thead");
    const headerRow = thead.createEl("tr");

    // Top-left corner cell
    const cornerTh = headerRow.createEl("th", { cls: "sheet-corner-header" });
    cornerTh.onclick = () => {
      this.selectAll(sheet);
      delegate.onSelectionChange(this.activeCell, this.selectionRange);
    };

    for (let c = c0; c < c1; c++) {
      const th = headerRow.createEl("th", { cls: "sheet-col-header" });
      th.setText(coordToA1(0, c).replace(/\d+/, ""));
      const width = sheet.colWidths[c] || 85;
      th.style.width = `${width}px`;

      // Col resize handle
      if (!this.readOnly) {
        const resizer = th.createDiv({ cls: "sheet-col-resizer" });
        this.bindResizer(resizer, c, true, sheet, delegate);
      }
    }

    // Body Rows
    const tbody = table.createEl("tbody");
    for (let r = r0; r < r1; r++) {
      const tr = tbody.createEl("tr");
      const rowHeight = sheet.rowHeights[r] || 24;
      tr.style.height = `${rowHeight}px`;

      // Row Number Header (1, 2, 3...)
      const rowTh = tr.createEl("th", { cls: "sheet-row-header" });
      rowTh.setText(String(r + 1));
      if (!this.readOnly) {
        const rowResizer = rowTh.createDiv({ cls: "sheet-row-resizer" });
        this.bindResizer(rowResizer, r, false, sheet, delegate);
      }

      for (let c = c0; c < c1; c++) {
        const td = tr.createEl("td", { cls: "sheet-cell" });
        td.dataset.row = String(r);
        td.dataset.col = String(c);

        const width = sheet.colWidths[c] || 85;
        td.style.width = `${width}px`;

        this.applyCellStylesToDOM(td, sheet.cells[cellKey(r, c)]);
        this.renderCellContent(td, sheet.cells[cellKey(r, c)]);
        if(sheet.cells[cellKey(r,c)]?.cached)td.addClass("omni-cached");
      }
    }
    const target = (event: MouseEvent) => (event.target as HTMLElement).closest<HTMLTableCellElement>("td.sheet-cell");
    table.onmousedown = event => {
      const td = target(event);
      if (!td || event.button !== 0 || this.isEditing) return;
      this.isSelecting = true;
      this.selectCell(Number(td.dataset.row), Number(td.dataset.col), sheet, event.shiftKey);
      delegate.onSelectionChange(this.activeCell, this.selectionRange);
    };
    table.onmouseover = event => {
      if (!this.isSelecting) return;
      const td = target(event);
      if (!td) return;
      this.expandSelectionTo(Number(td.dataset.row), Number(td.dataset.col));
      delegate.onSelectionChange(this.activeCell, this.selectionRange);
    };
    table.ondblclick = event => {
      const td = target(event);
      if (td && !this.isEditing) this.startInCellEdit(Number(td.dataset.row), Number(td.dataset.col), td, sheet, delegate);
    };
    const colWidths: Record<number, number> = {};
    for (let c = c0; c < c1; c++) colWidths[c - c0] = sheet.colWidths[c];
    const merges = sheet.merges?.filter(m => m.startRow >= r0 && m.startCol >= c0 && m.startRow < r1 && m.startCol < c1)
      .map(m => ({ startRow: m.startRow - r0, endRow: m.endRow - r0, startCol: m.startCol - c0, endCol: m.endCol - c0 }));
    applySheetGridLayout(table, { ...sheet, rowCount: r1 - r0, colCount: c1 - c0, colWidths, merges }, r0, c0);
    if (this.reveal) {
      // A wrapped or oversized value must not push subsequent rows below their scroll offsets.
      table.querySelectorAll<HTMLTableCellElement>("td.sheet-cell").forEach(td => {
        if (!td.textContent) return;
        const r = Number(td.dataset.row);
        let height = 0;
        for (let i = 0; i < (td.rowSpan || 1); i++) height += sheet.rowHeights[r + i] || 24;
        td.style.setProperty("--omni-visible-cell-height", `${height}px`);
      });
    }
    this.updateSelectionHighlights();
  }

  commitEdit(): void { this.finishEdit?.(); }

  private unbind(): void {
    this.cancelDrag?.();
    this.resize?.disconnect();
    this.resize = undefined;
    this.reveal = undefined;
    this.finishEdit = undefined;
    this.isEditing = false;
    if (this.container) this.container.onscroll = this.container.onkeydown = null;
  }

  private bindWindowMouseUp(): void {
    const win = this.container?.ownerDocument?.defaultView ?? window;
    if (this.selectionWindow === win) return;
    this.releaseSelectionWindow();
    this.selectionWindow = win;
    win.addEventListener("mouseup", this.onWindowMouseUp);
    win.addEventListener("blur", this.onWindowMouseUp);
  }

  private releaseSelectionWindow(): void {
    this.selectionWindow?.removeEventListener("mouseup", this.onWindowMouseUp);
    this.selectionWindow?.removeEventListener("blur", this.onWindowMouseUp);
    this.selectionWindow = undefined;
    this.isSelecting = false;
  }

  /** Release global listeners and DOM references when the owning view closes. */
  destroy(): void {
    this.unbind();
    this.releaseSelectionWindow();
    this.sheet = undefined;
    this.activeCell = { row: 0, col: 0 };
    this.selectionRange = { startRow: 0, startCol: 0, endRow: 0, endCol: 0 };
    this.container = null;
    this.tableEl = null;
    this.isSelecting = false;
    this.isEditing = false;
  }

  renderCellContent(td: HTMLTableCellElement, cell?: CellData): void {
    if (!cell) {
      td.setText("");
      return;
    }
    if(cell.value===""&&cell.formula){td.setText("");return;}
    if (this.reveal) {
      td.empty();
      const content = td.createSpan({ cls: "sheet-virtual-value" });
      content.setText(String(cell.formatted || cell.value || (cell.value === 0 || cell.value === false ? cell.value : cell.formula ?? "")));
      return;
    }
    if (cell.formatted !== undefined && cell.formatted !== null && cell.formatted !== "") {
      td.setText(String(cell.formatted));
    } else if (cell.value !== undefined && cell.value !== null && cell.value !== "") {
      td.setText(String(cell.value));
    } else if (cell.formula) {
      td.setText(String(cell.formula));
    } else {
      td.setText("");
    }
  }

  applyCellStylesToDOM(td: HTMLTableCellElement, cell?: CellData): void {
    if (!cell || !cell.style) return;
    const s = cell.style;
    const styles: Partial<CSSStyleDeclaration> = {};
    if (s.bold) styles.fontWeight = "bold";
    if (s.italic) styles.fontStyle = "italic";
    if (s.underline && s.strike) styles.textDecoration = "underline line-through";
    else if (s.underline) styles.textDecoration = "underline";
    else if (s.strike) styles.textDecoration = "line-through";
    if (s.align) styles.textAlign = s.align;
    if (s.fontSize) styles.fontSize = `${s.fontSize}pt`;
    if (s.fontFamily) styles.fontFamily = s.fontFamily;
    if (s.wrap) {
      styles.whiteSpace = "pre-wrap";
      styles.overflowWrap = "break-word";
    }
    if (s.verticalAlign) styles.verticalAlign = s.verticalAlign;
    td.setCssStyles(styles);

    // Source borders are exposed as CSS custom properties instead of inline
    // border declarations so table skins (horizontal / minimal) can hide them
    // without needing !important.
    let hasBorder = false;
    for (const [side, value] of [
      ["top", s.borderTop],
      ["bottom", s.borderBottom],
      ["left", s.borderLeft],
      ["right", s.borderRight],
    ] as const) {
      const prop = `--omni-cell-border-${side}`;
      if (value) {
        td.style.setProperty(prop, value);
        hasBorder = true;
      } else {
        td.style.removeProperty(prop);
      }
    }
    if (hasBorder) td.dataset.hasBorder = "1";
    else delete td.dataset.hasBorder;

    // Source fill / font color are exposed as CSS custom properties instead of
    // inline declarations, so the skin + table-style layer can override them
    // (data-omni-cell-override="theme") without touching workbook data.
    if (s.color) {
      td.style.setProperty("--omni-cell-color", s.color);
      td.dataset.hasColor = "1";
    } else {
      td.style.removeProperty("--omni-cell-color");
      delete td.dataset.hasColor;
    }
    if (s.background) {
      td.style.setProperty("--omni-cell-fill", s.background);
      td.dataset.hasFill = "1";
    } else {
      td.style.removeProperty("--omni-cell-fill");
      delete td.dataset.hasFill;
    }
  }

  refreshValues(sheet:SheetData,dirty:Set<string>):void {
    if(!this.tableEl)return;
    for(const td of Array.from(this.tableEl.querySelectorAll<HTMLTableCellElement>('td.sheet-cell'))){
      const key=cellKey(Number(td.dataset.row),Number(td.dataset.col));
      if(!dirty.has(key))continue;
      this.renderCellContent(td,sheet.cells[key]);
      td.classList.toggle('omni-cached',!!sheet.cells[key]?.cached);
    }
  }

  updateCellDOM(r: number, c: number, sheet: SheetData): void {
    if (!this.tableEl) return;
    const td = this.tableEl.querySelector(`td[data-row="${r}"][data-col="${c}"]`) as HTMLTableCellElement;
    if (td) {
      const cell = sheet.cells[cellKey(r, c)];
      this.renderCellContent(td, cell);
      this.applyCellStylesToDOM(td, cell);
    }
  }

  selectCell(row: number, col: number, sheet: SheetData, extend = false): void {
    row = Math.max(0, Math.min(sheet.rowCount - 1, row));
    col = Math.max(0, Math.min(sheet.colCount - 1, col));

    this.reveal?.(row, col);
    this.activeCell = { row, col };
    if (!extend) {
      this.selectionRange = { startRow: row, startCol: col, endRow: row, endCol: col };
    } else {
      this.selectionRange.endRow = row;
      this.selectionRange.endCol = col;
    }

    this.updateSelectionHighlights();
  }

  expandSelectionTo(row: number, col: number): void {
    this.selectionRange.endRow = row;
    this.selectionRange.endCol = col;
    this.updateSelectionHighlights();
  }

  selectAll(sheet: SheetData): void {
    this.selectionRange = {
      startRow: 0,
      startCol: 0,
      endRow: sheet.rowCount - 1,
      endCol: sheet.colCount - 1,
    };
    this.updateSelectionHighlights();
  }

  updateSelectionHighlights(): void {
    if (!this.tableEl) return;
    const minR = Math.min(this.selectionRange.startRow, this.selectionRange.endRow);
    const maxR = Math.max(this.selectionRange.startRow, this.selectionRange.endRow);
    const minC = Math.min(this.selectionRange.startCol, this.selectionRange.endCol);
    const maxC = Math.max(this.selectionRange.startCol, this.selectionRange.endCol);

    const cells = this.tableEl.querySelectorAll(".sheet-cell");
    cells.forEach((cell) => {
      const r = parseInt((cell as HTMLElement).dataset.row || "0", 10);
      const c = parseInt((cell as HTMLElement).dataset.col || "0", 10);

      const inRange = r >= minR && r <= maxR && c >= minC && c <= maxC;
      const isActive = r === this.activeCell.row && c === this.activeCell.col;

      cell.classList.toggle("sheet-cell-selected", inRange);
      cell.classList.toggle("sheet-cell-active", isActive);
    });
  }

  startInCellEdit(
    row: number,
    col: number,
    td: HTMLTableCellElement,
    sheet: SheetData,
    delegate: SpreadsheetGridDelegate,
    initialChar?: string
  ): void {
    if(delegate.canEdit?.(row,col)===false||this.readOnly)return;
    if((initialChar==='='||(!initialChar&&sheet.cells[cellKey(row,col)]?.formula))&&delegate.startFormula?.(initialChar??sheet.cells[cellKey(row,col)].formula!))return;
    this.isEditing = true;
    const key = cellKey(row, col);
    const cell = sheet.cells[key];
    const initialText = cellEditText(cell);

    td.empty();
    const input = td.createEl("input", { type: "text", cls: "sheet-cell-editor", value: initialChar ?? initialText });
    // A single-line HTML input normalizes embedded line breaks.
    const unchanged = initialChar === undefined ? input.value : initialText;
    input.focus();
    if (initialChar === undefined) {
      input.select();
    } else {
      input.setSelectionRange(initialText.length, initialText.length);
    }

    const finishEdit = () => {
      if (!this.isEditing) return;
      this.isEditing = false;
      this.finishEdit = undefined;
      if (input.value === unchanged) {
        this.renderCellContent(td, cell);
        return;
      }
      delegate.onCellEditFinished(row, col, input.value);
    };

    this.finishEdit = finishEdit;
    input.onblur = finishEdit;
    input.oninput = (event) => {
      if (!this.isEditing || (event as InputEvent).isComposing || !input.value.startsWith("=")) return;
      if (cell?.style?.numberFormat === "@" || cell?.style?.numberFormat === "text") return;
      // Transfer the draft before focus changes, without committing an incomplete formula.
      input.onblur = null;
      if (!delegate.startFormula?.(input.value)) { input.onblur = finishEdit; return; }
      this.isEditing = false;
      this.finishEdit = undefined;
      this.renderCellContent(td, cell);
    };
    input.onkeydown = (e) => {
      e.stopPropagation();
      if(e.isComposing||e.keyCode===229)return;
      if((e.key==='Enter'||e.key==='Tab')&&delegate.valid?.(input.value)===false){e.preventDefault();delegate.invalid?.();return;}
      if (e.key === "Enter") {
        finishEdit();
        this.selectCell(row + 1, col, sheet);
        delegate.onSelectionChange(this.activeCell, this.selectionRange);
      } else if (e.key === "Escape") {
        this.isEditing = false;
        this.finishEdit = undefined;
        this.renderCellContent(td, cell);
        this.container?.focus();
      } else if (e.key === "Tab") {
        e.preventDefault();
        finishEdit();
        this.selectCell(row, col + 1, sheet);
        delegate.onSelectionChange(this.activeCell, this.selectionRange);
      }
    };
  }

  private bindKeyboardEvents(
    container: HTMLElement,
    sheet: SheetData,
    delegate: SpreadsheetGridDelegate
  ): void {
    container.tabIndex = 0;
    container.onkeydown = (e) => {
      if (this.isEditing) return;

      if (e.key === "ArrowUp") {
        e.preventDefault();
        this.selectCell(this.activeCell.row - 1, this.activeCell.col, sheet, e.shiftKey);
        delegate.onSelectionChange(this.activeCell, this.selectionRange);
      } else if (e.key === "ArrowDown") {
        e.preventDefault();
        this.selectCell(this.activeCell.row + 1, this.activeCell.col, sheet, e.shiftKey);
        delegate.onSelectionChange(this.activeCell, this.selectionRange);
      } else if (e.key === "ArrowLeft") {
        e.preventDefault();
        this.selectCell(this.activeCell.row, this.activeCell.col - 1, sheet, e.shiftKey);
        delegate.onSelectionChange(this.activeCell, this.selectionRange);
      } else if (e.key === "ArrowRight") {
        e.preventDefault();
        this.selectCell(this.activeCell.row, this.activeCell.col + 1, sheet, e.shiftKey);
        delegate.onSelectionChange(this.activeCell, this.selectionRange);
      } else if (e.key === "Tab") {
        e.preventDefault();
        this.selectCell(this.activeCell.row, e.shiftKey ? this.activeCell.col - 1 : this.activeCell.col + 1, sheet);
        delegate.onSelectionChange(this.activeCell, this.selectionRange);
      } else if (e.key === "Enter") {
        e.preventDefault();
        this.selectCell(
          e.shiftKey ? this.activeCell.row - 1 : this.activeCell.row + 1,
          this.activeCell.col,
          sheet
        );
        delegate.onSelectionChange(this.activeCell, this.selectionRange);
      } else if (e.key === "Delete" || e.key === "Backspace") {
        delegate.onClear();
      } else if (e.ctrlKey || e.metaKey) {
        if (e.key === "z" || e.key === "Z") {
          e.preventDefault();
          if (e.shiftKey) delegate.onRedo();
          else delegate.onUndo();
        } else if (e.key === "y" || e.key === "Y") {
          e.preventDefault();
          delegate.onRedo();
        } else if (e.key === "c" || e.key === "C") {
          delegate.onCopy();
        } else if (e.key === "v" || e.key === "V") {
          void delegate.onPaste();
        } else if (e.key === "b" || e.key === "B") {
          e.preventDefault();
          delegate.onToggleStyle("bold");
        } else if (e.key === "i" || e.key === "I") {
          e.preventDefault();
          delegate.onToggleStyle("italic");
        } else if (e.key === "u" || e.key === "U") {
          e.preventDefault();
          delegate.onToggleStyle("underline");
        }
      } else if (e.key === "F2") {
        e.preventDefault();
        const td = this.tableEl?.querySelector(
          `td[data-row="${this.activeCell.row}"][data-col="${this.activeCell.col}"]`
        ) as HTMLTableCellElement;
        if (td) {
          this.startInCellEdit(this.activeCell.row, this.activeCell.col, td, sheet, delegate);
        }
      } else if (e.key.length === 1 && !e.ctrlKey && !e.metaKey && !e.altKey) {
        // Alphanumeric typing -> start edit with initial char
        e.preventDefault();
        const td = this.tableEl?.querySelector(
          `td[data-row="${this.activeCell.row}"][data-col="${this.activeCell.col}"]`
        ) as HTMLTableCellElement;
        if (td) {
          this.startInCellEdit(this.activeCell.row, this.activeCell.col, td, sheet, delegate, e.key);
        }
      }
    };
  }

  private bindResizer(handle: HTMLElement, index: number, column: boolean, sheet: SheetData, delegate: SpreadsheetGridDelegate): void {
    handle.onmousedown = event => {
      event.preventDefault();
      event.stopPropagation();
      this.cancelDrag?.();
      const document = handle.ownerDocument;
      const win = document.defaultView ?? window;
      const initial = column ? sheet.colWidths[index] || 85 : sheet.rowHeights[index] || 24;
      let size = initial;
      const move = (e: MouseEvent) => {
        const delta = column ? e.clientX - event.clientX : e.clientY - event.clientY;
        size = Math.max(column ? 30 : 18, initial + delta);
        handle.style.transform = `${column ? "translateX" : "translateY"}(${size - initial}px)`;
      };
      const cancel = () => {
        document.removeEventListener("mousemove", move);
        document.removeEventListener("mouseup", finish);
        win.removeEventListener("blur", cancel);
        handle.style.transform = "";
        this.cancelDrag = undefined;
      };
      const finish = () => {
        cancel();
        if (size === initial || this.sheet !== sheet) return;
        if (column) delegate.onColumnResized(index, size);
        else delegate.onRowResized(index, size);
      };
      this.cancelDrag = cancel;
      document.addEventListener("mousemove", move);
      document.addEventListener("mouseup", finish);
      win.addEventListener("blur", cancel);
    };
  }
}
