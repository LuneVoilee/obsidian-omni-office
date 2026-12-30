import type { MergeRange, SheetData } from "../../domain/spreadsheet";

/** Matches `.sheet-corner-header` / `.sheet-row-header` width in styles.css. */
export const ROW_HEADER_WIDTH = 45;
/** Default width the grid applies when a sheet has no entry for a column. */
export const DEFAULT_COLUMN_WIDTH = 85;

export interface GridSpan {
  colSpan: number;
  rowSpan: number;
}

export interface GridMergeLayout {
  /** Master cell key (`"row,col"`) -> span to render. */
  spans: Map<string, GridSpan>;
  /** Covered (non-master) cell keys that must not render their own <td>. */
  covered: Set<string>;
}

function cellKey(row: number, col: number): string {
  return `${row},${col}`;
}

/**
 * Clamp merges into the rendered grid and split them into master spans and
 * covered cells (overlapping masters are protected so a malformed workbook
 * cannot delete a real cell).
 */
export function computeGridMergeLayout(
  merges: MergeRange[] | undefined,
  rowCount: number,
  colCount: number
): GridMergeLayout {
  const spans = new Map<string, GridSpan>();
  const covered = new Set<string>();
  if (!merges || merges.length === 0 || rowCount <= 0 || colCount <= 0) return { spans, covered };

  const rects: MergeRange[] = [];
  const masters = new Set<string>();
  for (const raw of merges) {
    const startRow = Math.trunc(Number(raw.startRow));
    const startCol = Math.trunc(Number(raw.startCol));
    const endRow = Math.trunc(Number(raw.endRow));
    const endCol = Math.trunc(Number(raw.endCol));
    if (![startRow, startCol, endRow, endCol].every(Number.isFinite)) continue;
    if (startRow >= rowCount || startCol >= colCount) continue;
    const rect: MergeRange = {
      startRow: Math.max(0, startRow),
      startCol: Math.max(0, startCol),
      endRow: Math.min(rowCount - 1, Math.max(startRow, endRow)),
      endCol: Math.min(colCount - 1, Math.max(startCol, endCol)),
    };
    rects.push(rect);
    masters.add(cellKey(rect.startRow, rect.startCol));
  }

  for (const rect of rects) {
    const key = cellKey(rect.startRow, rect.startCol);
    spans.set(key, {
      colSpan: rect.endCol - rect.startCol + 1,
      rowSpan: rect.endRow - rect.startRow + 1,
    });
    for (let r = rect.startRow; r <= rect.endRow; r++) {
      for (let c = rect.startCol; c <= rect.endCol; c++) {
        const k = cellKey(r, c);
        if (k === key || masters.has(k)) continue;
        covered.add(k);
      }
    }
  }
  return { spans, covered };
}

/**
 * Sum of the fixed-layout columns: sticky row-header column plus every
 * spreadsheet column (declared width or the grid default). Writing this as the
 * table's explicit width makes `table-layout: fixed` honour the declared
 * widths instead of sizing columns from nowrap content.
 */
export function computeGridTableWidth(sheet: Pick<SheetData, "colCount" | "colWidths">): number {
  let total = ROW_HEADER_WIDTH;
  for (let c = 0; c < sheet.colCount; c++) {
    total += sheet.colWidths[c] || DEFAULT_COLUMN_WIDTH;
  }
  return total;
}

/** Apply the fixed table width and the workbook's merged-cell layout to a rendered grid. */
export function applySheetGridLayout(table: HTMLTableElement, sheet: SheetData, row = 0, col = 0): void {
  table.setCssStyles({ width: `${computeGridTableWidth(sheet)}px` });

  const layout = computeGridMergeLayout(sheet.merges, sheet.rowCount, sheet.colCount);
  if (layout.spans.size === 0 && layout.covered.size === 0) return;

  const cells = new Map<string, HTMLTableCellElement>();
  table.querySelectorAll<HTMLTableCellElement>("td.sheet-cell[data-row][data-col]").forEach((td) => {
    cells.set(cellKey(Number(td.dataset.row) - row, Number(td.dataset.col) - col), td);
  });
  for (const [key, span] of layout.spans) {
    const td = cells.get(key);
    if (!td) continue;
    if (span.colSpan > 1) td.colSpan = span.colSpan;
    if (span.rowSpan > 1) td.rowSpan = span.rowSpan;
  }
  for (const key of layout.covered) {
    cells.get(key)?.remove();
  }
}
