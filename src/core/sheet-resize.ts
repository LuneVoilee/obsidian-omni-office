import type { SheetData } from "../../vendor/office-suite/src/domain/spreadsheet";
import type { SpreadsheetGridDelegate } from "../../vendor/office-suite/src/presentation/spreadsheet/spreadsheet-grid";

/** Preview in the rendered window only. The delegate owns history, layout and persistence. */
export function bindResizePreview(grid: HTMLElement, sheet: SheetData, delegate: SpreadsheetGridDelegate,
  indexOf: (header: Element, axis: "col" | "row") => number) {
  let cancelDrag: (() => void) | undefined;
  const start = (event: MouseEvent) => {
    const handle = (event.target as Element).closest(".sheet-col-resizer,.sheet-row-resizer");
    const header = handle?.closest("th"), table = header?.closest("table");
    if (!handle || !header || !table) return;
    event.stopPropagation(); // Replace the engine's handle-only drag.
    if (event.button !== 0) return;
    event.preventDefault();
    cancelDrag?.();
    const column = handle.classList.contains("sheet-col-resizer");
    const index = indexOf(header, column ? "col" : "row");
    const initial = column ? sheet.colWidths[index] || 85 : sheet.rowHeights[index] || 24;
    const row = header.parentElement!;
    const tableWidth = table.style.width;
    const scale = grid.getBoundingClientRect().width / grid.offsetWidth;
    // Cell padding and text can raise the rendered row above its stored height.
    const baseline = column ? initial : header.getBoundingClientRect().height / scale;
    const guide = grid.createDiv({ cls: column ? "omni-col-guide" : "omni-row-guide" });
    const doc = grid.ownerDocument;
    const controller = new AbortController();
    const options = { signal: controller.signal, capture: true };
    let size = initial;
    const preview = (value: number) => {
      if (column) {
        header.setCssStyles({ width: `${value}px` });
        table.setCssStyles({ width: value === initial ? tableWidth : `calc(${tableWidth} + ${value - initial}px)` });
      } else {
        row.setCssStyles({ height: `${value}px` });
      }
    };
    const position = () => {
      const bounds = grid.getBoundingClientRect(), rect = header.getBoundingClientRect();
      guide.setCssStyles(column ? {
        left: `${grid.scrollLeft + (rect.left - bounds.left) / scale - grid.clientLeft}px`,
        top: `${grid.scrollTop}px`, width: `${rect.width / scale}px`, height: `${grid.clientHeight}px`,
      } : {
        top: `${grid.scrollTop + (rect.top - bounds.top) / scale - grid.clientTop}px`,
        left: `${grid.scrollLeft}px`, height: `${rect.height / scale}px`, width: `${grid.clientWidth}px`,
      });
    };
    const cancel = () => {
      controller.abort();
      guide.remove();
      preview(initial);
      cancelDrag = undefined;
    };
    cancelDrag = cancel;
    position();
    grid.addEventListener("scroll", cancel, options);
    doc.defaultView?.addEventListener("blur", cancel, options);
    doc.addEventListener("keydown", e => {
      if (e.key !== "Escape") return;
      e.preventDefault();
      e.stopPropagation();
      cancel();
    }, options);
    doc.addEventListener("mousemove", e => {
      const delta = column ? e.clientX - event.clientX : e.clientY - event.clientY;
      size = delta === 0 ? initial : Math.max(column ? 30 : 18, Math.round(baseline + delta / scale));
      preview(size);
      position();
    }, options);
    doc.addEventListener("mouseup", () => {
      cancel();
      if (size === initial || !grid.contains(header)) return;
      if (column) delegate.onColumnResized(index, size);
      else delegate.onRowResized(index, size);
    }, options);
  };
  grid.addEventListener("mousedown", start, true);
  return () => {
    cancelDrag?.();
    grid.removeEventListener("mousedown", start, true);
  };
}
