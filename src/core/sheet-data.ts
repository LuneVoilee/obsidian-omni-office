import type { CellData, CellRange, SheetData } from "../../vendor/office-suite/src/domain/spreadsheet";
import { translated } from "../formula/ooxml";

export interface Area { top: number; bottom: number; left: number; right: number }
export interface Level { col: number; desc: boolean }
export interface Rule { values?: Set<string>; op?: string; term?: string }
export interface Filter extends Area {
  base: Area; growDown: boolean; growLeft: boolean; growRight: boolean;
  rules: Map<number, Rule>; order?: Level; rows: number; cols: number;
}
export const display = (cell?: CellData) => cell?.formatted || String(cell?.value ?? "");
export const collator = new Intl.Collator("zh-CN", { numeric: true, sensitivity: "base" });
export function compare(a: string, b: string) {
  if (a.trim() && b.trim() && Number.isFinite(+a) && Number.isFinite(+b)) return +a - +b;
  return collator.compare(a, b);
}

function filled(sheet: SheetData, r: number, c: number) {
  const cell = sheet.cells[`${r},${c}`];
  return !!cell?.formula || (cell?.value != null && cell.value !== "");
}

function occupied(sheet: SheetData, area: Area) {
  const row = (r: number) => {
    for (let c = area.left; c <= area.right; c++) if (filled(sheet, r,c)) return true;
    return false;
  };
  const col = (c: number) => {
    for (let r = area.top; r <= area.bottom; r++) if (filled(sheet, r,c)) return true;
    return false;
  };
  return { row, col };
}

function expand(sheet: SheetData, area: Area, edges: Pick<Filter, "growDown" | "growLeft" | "growRight">, growUp = false) {
  const { row, col } = occupied(sheet, area);
  let changed;
  do {
    const { top, bottom, left, right } = area;
    while (edges.growLeft && area.left > 0 && col(area.left - 1)) area.left--;
    while (edges.growRight && area.right + 1 < sheet.colCount && col(area.right + 1)) area.right++;
    while (growUp && area.top > 0 && row(area.top - 1)) area.top--;
    while (edges.growDown && area.bottom + 1 < sheet.rowCount && row(area.bottom + 1)) area.bottom++;
    changed = top !== area.top || bottom !== area.bottom || left !== area.left || right !== area.right;
  } while (changed);
}

export function createFilter(sheet: SheetData, area: Area): Filter {
  const { row, col } = occupied(sheet, area);
  // Preserve boundaries where the user deliberately excluded existing data.
  return { ...area, base: { ...area }, rows: sheet.rowCount, cols: sheet.colCount, rules: new Map(),
    growDown: !row(area.bottom + 1), growLeft: !col(area.left - 1), growRight: !col(area.right + 1) };
}

export function refreshArea(sheet: SheetData, filter: Filter) {
  // Start from the original selection so undoing an append restores the range.
  const area = { ...filter.base };
  expand(sheet, area, filter);
  if (area.bottom === filter.bottom && area.left === filter.left && area.right === filter.right) return false;
  for (const c of filter.rules.keys()) if (c < area.left || c > area.right) filter.rules.delete(c);
  if (filter.order && (filter.order.col < area.left || filter.order.col > area.right)) delete filter.order;
  Object.assign(filter, area);
  return true;
}

// Grow from the current selection only through adjacent occupied rows/columns.
export function region(sheet: SheetData, selection: CellRange) {
  const { startRow, endRow, startCol, endCol } = selection;
  const area = { top: Math.min(startRow, endRow), bottom: Math.max(startRow, endRow),
    left: Math.min(startCol, endCol), right: Math.max(startCol, endCol) };
  const fullRows = area.left === 0 && area.right === sheet.colCount - 1;
  const fullCols = area.top === 0 && area.bottom === sheet.rowCount - 1;
  if (fullRows || fullCols) {
    let top = Infinity, bottom = -1, left = Infinity, right = -1;
    for (const key in sheet.cells) {
      const [r,c] = key.split(",").map(Number);
      if (r < area.top || r > area.bottom || c < area.left || c > area.right || !filled(sheet, r,c)) continue;
      top = Math.min(top,r); bottom = Math.max(bottom,r); left = Math.min(left,c); right = Math.max(right,c);
    }
    if (bottom < 0) return;
    Object.assign(area, { top, bottom, left, right });
  }
  const original = { ...area };
  const single = area.top === area.bottom && area.left === area.right;
  if (single && !filled(sheet, area.top, area.left)) return;
  const horizontal = area.left === area.right;
  expand(sheet, area, { growLeft: horizontal, growRight: horizontal, growDown: area.top === area.bottom }, single);
  if (area.bottom <= area.top) return;
  const narrow = !single && (original.left !== area.left || original.right !== area.right) ? original : undefined;
  return { area, narrow };
}

export function passes(sheet: SheetData, filter: Filter, r: number, except?: number) {
  for (const [c, rule] of filter.rules) {
    if (c === except) continue;
    const cell = sheet.cells[`${r},${c}`], text = display(cell);
    if (rule.values && !rule.values.has(text)) return false;
    if (!rule.op) continue;
    const term = rule.term ?? "", value = text.toLocaleLowerCase(), search = term.toLocaleLowerCase();
    const raw = String(cell?.value ?? "");
    const numeric = term.trim() !== "" && Number.isFinite(Number(term));
    if (numeric && ["gt","lt","ge","le"].includes(rule.op) && (!raw.trim() || !Number.isFinite(Number(raw)))) return false;
    const diff = compare(raw, term);
    switch (rule.op) {
      case "contains": if (!value.includes(search)) return false; break;
      case "excludes": if (value.includes(search)) return false; break;
      case "starts": if (!value.startsWith(search)) return false; break;
      case "ends": if (!value.endsWith(search)) return false; break;
      case "eq": if (value !== search) return false; break;
      case "ne": if (value === search) return false; break;
      case "gt": if (!text || diff <= 0) return false; break;
      case "lt": if (!text || diff >= 0) return false; break;
      case "ge": if (!text || diff < 0) return false; break;
      case "le": if (!text || diff > 0) return false; break;
    }
  }
  return true;
}

export function sortedCells(sheet: SheetData, area: Area, levels: Level[], header: boolean) {
  const first = area.top + Number(header);
  const rows = Array.from({ length: area.bottom - first + 1 }, (_, i) => first + i);
  rows.sort((a,b) => {
    for (const { col, desc } of levels) {
      const x = String(sheet.cells[`${a},${col}`]?.value ?? ""), y = String(sheet.cells[`${b},${col}`]?.value ?? "");
      if (!x !== !y) return x ? -1 : 1;
      const diff = compare(x,y);
      if (diff) return desc ? -diff : diff;
    }
    return 0;
  });
  const changes = new Map<string, CellData | undefined>();
  rows.forEach((source, i) => {
    const dest = first + i;
    if (source === dest) return;
    for (let c = area.left; c <= area.right; c++) {
      const key = `${dest},${c}`, cell = sheet.cells[`${source},${c}`];
      if (!cell && !sheet.cells[key]) continue;
      if (!cell?.formula) changes.set(key, cell);
      else {
        const moved = { ...cell, formula: translated(cell.formula, dest - source, 0) };
        delete moved.shared;
        delete moved.excelCache;
        changes.set(key, moved);
      }
    }
  });
  return changes;
}

/** Only the viewport uses packed row numbers. Keep edits and history in source coordinates. */
export class VisibleRows {
  private visible: number[] = [];
  readonly hidden = new Set<number>();
  constructor(sheet: SheetData, private filter: Filter) {
    for (let r = filter.top + 1; r <= filter.bottom; r++) {
      if (passes(sheet, filter, r)) this.visible.push(r);
      else this.hidden.add(r);
    }
  }
  source(i: number) {
    if (i <= this.filter.top) return i;
    return this.visible[i - this.filter.top - 1] ?? i + this.hidden.size;
  }
  index(r: number) {
    if (r <= this.filter.top) return r;
    if (r > this.filter.bottom) return r - this.hidden.size;
    let lo = 0, hi = this.visible.length;
    while (lo < hi) {
      const mid = (lo + hi) >>> 1;
      if (this.visible[mid] < r) lo = mid + 1;
      else hi = mid;
    }
    return this.filter.top + 1 + lo;
  }
}
