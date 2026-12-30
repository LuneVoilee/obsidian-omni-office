import type { Shift } from "./structure";
import {
  AlwaysSparse,
  HyperFormula,
  DetailedCellError,
  type SimpleCellAddress,
  type RawCellContent,
} from "hyperformula";
import type {
  WorkbookData,
  SheetData,
} from "../../vendor/office-suite/src/domain/spreadsheet/models/workbook";
import type { CellData, CellValue } from "../../vendor/office-suite/src/domain/spreadsheet/models/cell";
import { formatDisplayValue } from "../../vendor/office-suite/src/domain/spreadsheet/formula/workbook-evaluator";
import { functions, normalize, quoted, fixDates } from "./compat";

export const lifecycle = { created: 0, destroyed: 0 };
const scalar = (v: CellValue, error?: boolean): RawCellContent =>
  typeof v === "string" && !error ? "'" + v : (v ?? null);
const rows = 1048576,
  cols = 16384;
function formulaText(text: string) {
  // HF clips an entire column to the populated height. Use its actual Excel
  // dimension for INDEX so a valid blank row remains addressable and stays live.
  const expr = normalize(text.startsWith("=") ? text : "=" + text);
  return expr.replace(
    /"(?:[^"]|"")*"|'(?:[^']|'')*'|\bINDEX\(\s*(\$?[A-Z]{1,3}):(\$?[A-Z]{1,3})(?=\s*,)/gi,
    (full: string, a?: string, b?: string) => (a && b ? `INDEX(${a}1:${b}${rows}` : full),
  );
}
function bounds(text: string, size: { r: number; c: number }) {
  for (const m of text.replace(quoted, "").matchAll(/\b([a-z]{1,3})\$?([1-9]\d*)\b(?!\s*\()/gi)) {
    size.r = Math.max(size.r, +m[2]);
    size.c = Math.max(
      size.c,
      Array.from(m[1].toUpperCase()).reduce((n, c) => 26 * n + c.charCodeAt(0) - 64, 0),
    );
  }
}
function opaque(text: string) {
  const code = text.replace(quoted, (s) =>
    s[0] === '"' ? "" : s.includes("[") || s.includes(":") ? "[" : "'S'",
  );
  return (
    /\[|\]|(?:'S'|[\w.]+):(?:'S'|[\w.]+)!|\d#|@/.test(code) ||
    Array.from(code.matchAll(/([\p{L}_][\p{L}\d_.]*)\s*\(/gu)).some((m) => !functions.has(m[1].toUpperCase()))
  );
}
function ref(sheet: number, key: string) {
  const [row, col] = key.split(",").map(Number);
  return { row, col, sheet };
}
export class FormulaSession {
  private hf?: HyperFormula;
  private visibleChanges?: Set<string>;
  private keys = new Set<string>();
  private ids: number[] = [];
  private byName = new Map<string, boolean>();
  private size = { r: 0, c: 0 };
  constructor(private book: WorkbookData) {}
  destroy() {
    const h = this.hf;
    this.hf = undefined;
    this.keys.clear();
    this.ids = [];
    this.byName.clear();
    if (h) {
      h.destroy();
      lifecycle.destroyed++;
    }
  }
  private invalidName(text: string, index: number) {
    if (!this.byName.size) return false;
    const tokens = text.replace(quoted, "").match(/[\p{L}_\\][\p{L}\d_.\\]*/gu) ?? [];
    return tokens.some(
      (token) =>
        this.byName.get(`${index}:${token.toUpperCase()}`) ?? this.byName.get(`-1:${token.toUpperCase()}`),
    );
  }
  private indexNames() {
    this.byName.clear();
    for (const n of this.book.definedNames ?? [])
      this.byName.set(`${n.localSheetId ?? -1}:${n.name.toUpperCase()}`, !!n.unsupported);
  }
  private register(h: HyperFormula) {
    const names = this.book.definedNames ?? [];
    for (const n of names) {
      const expr = formulaText(n.expression),
        scope = n.localSheetId === undefined ? undefined : this.ids[n.localSheetId];
      n.unsupported = true;
      if (/^_xlnm\./i.test(n.name) || opaque(expr) || (n.localSheetId !== undefined && scope === undefined))
        continue;
      try {
        if (h.validateFormula(expr)) {
          h.addNamedExpression(n.name, expr, scope);
          n.unsupported = false;
        }
      } catch {
        /* retain unsupported definitions in workbook.xml */
      }
    }
    for (let i = 0; i < names.length; i++) {
      this.indexNames();
      let changed = false;
      for (const n of names)
        if (!n.unsupported && this.invalidName(n.expression, n.localSheetId ?? -1)) {
          n.unsupported = true;
          changed = true;
        }
      if (!changed) break;
    }
    this.indexNames();
  }
  private input(cell: CellData | undefined, index: number): RawCellContent {
    if (!cell) return null;
    if (!cell.formula) return scalar(cell.value, cell.error);
    cell.cached = false;
    const expr = formulaText(cell.formula);
    if (cell.array || opaque(expr) || this.invalidName(expr, index)) {
      const cache = cell.excelCache;
      if (cache && cache.formula === cell.formula) {
        cell.cached = true;
        return scalar(cache.value, cache.error);
      }
      return "#NAME?";
    }
    return expr;
  }
  private write(a: SimpleCellAddress) {
    const h = this.hf!,
      cell = this.book.sheets[this.ids.indexOf(a.sheet)]?.cells[`${a.row},${a.col}`];
    if (!cell?.formula) return;
    if (this.ids[this.book.activeSheetIndex] === a.sheet) this.visibleChanges?.add(`${a.row},${a.col}`);
    const val = h.getCellValue(a),
      error = val instanceof DetailedCellError;
    const cache = cell.excelCache;
    const spill = h.isCellPartOfArray(a) && !error && this.spills(a);
    if (
      !cell.cached &&
      cache?.formula === cell.formula &&
      ((error && ["NAME", "ERROR", "SPILL"].includes(val.type)) || spill)
    ) {
      cell.cached = true;
      const changes = h.setCellContents(a, scalar(cache.value, cache.error));
      for (const c of changes) if ("address" in c) this.write(c.address);
    }
    if (!cell.cached && spill) {
      const changes = h.setCellContents(a, "#SPILL!");
      for (const c of changes) if ("address" in c) this.write(c.address);
      cell.value = cell.formatted = "#SPILL!";
      cell.error = true;
      return;
    }
    cell.error = cell.cached ? cache?.error : error;
    cell.value = cell.cached ? cache?.value : error ? val.value : (val ?? 0);
    cell.formatted =
      cell.cached && !cell.style?.numberFormat && typeof cell.value === "number"
        ? String(cell.value)
        : formatDisplayValue(cell.value, cell.style?.numberFormat, this.book.date1904);
  }
  private spills(a: SimpleCellAddress) {
    return [
      { ...a, row: a.row + 1 },
      { ...a, col: a.col + 1 },
    ].some((b) => this.hf!.isCellPartOfArray(b) && !this.hf!.doesCellHaveFormula(b));
  }
  rebuild(expression?: string) {
    this.destroy();
    if (this.book.csvSource !== undefined) return;
    const size = { r: 40, c: 26 },
      list: SimpleCellAddress[] = [];
    this.book.sheets.forEach((s, i) => {
      size.r = Math.max(size.r, s.rowCount);
      size.c = Math.max(size.c, s.colCount);
      for (const k in s.cells) {
        const f = s.cells[k].formula;
        if (f) {
          this.keys.add(`${i}:${k}`);
          bounds(formulaText(f), size);
        }
      }
    });
    if (!this.keys.size && !expression) return;
    for (const s of this.book.sheets)
      for (const k in s.cells) {
        const a = ref(0, k);
        size.r = Math.max(size.r, a.row + 1);
        size.c = Math.max(size.c, a.col + 1);
      }
    if (expression) bounds(expression, size);
    for (const n of this.book.definedNames ?? []) bounds(n.expression, size);
    this.size = { r: Math.min(rows, size.r + 1024), c: Math.min(cols, size.c + 32) };
    const epoch = !!this.book.date1904;
    const h = (this.hf = HyperFormula.buildEmpty({
      licenseKey: "gpl-v3",
      language: "enGB",
      leapYear1900: !epoch,
      nullDate: epoch ? { year: 1904, month: 1, day: 1 } : { year: 1899, month: 12, day: 31 },
      maxRows: this.size.r,
      maxColumns: this.size.c,
      chooseAddressMappingPolicy: new AlwaysSparse(),
      undoLimit: 0,
      smartRounding: false,
      useWildcards: true,
      useRegularExpressions: false,
    }));
    lifecycle.created++;
    try {
      fixDates(h, epoch);
      this.ids = this.book.sheets.map((s) => {
        h.addSheet(s.name);
        return h.getSheetId(s.name)!;
      });
      this.register(h);
      h.batch(() =>
        this.book.sheets.forEach((s, i) => {
          for (const k in s.cells) {
            const cell = s.cells[k],
              a = ref(this.ids[i], k);
            if (cell.formula) list.push(a);
            const v = this.input(cell, i);
            if (v !== null) h.setCellContents(a, v);
          }
        }),
      );
      for (const a of list) this.write(a);
    } catch (e) {
      this.destroy();
      throw e;
    }
  }
  addSheet(sheet: SheetData) {
    if (!this.hf) return;
    const h = this.hf;
    try {
      const changes = h.batch(() => {
        h.addSheet(sheet.name);
        this.ids.push(h.getSheetId(sheet.name)!);
      });
      for (const c of changes) if ("address" in c) this.write(c.address);
    } catch {
      this.rebuild();
    }
  }
  shift(op: Shift, index: number) {
    const h = this.hf;
    if (!h) return;
    const id = this.ids[index];
    try {
      const changes =
        op.axis === "sheet"
          ? h.removeSheet(id)
          : op.axis === "row"
            ? op.delta === 1
              ? h.addRows(id, [op.at, 1])
              : h.removeRows(id, [op.at, 1])
            : op.delta === 1
              ? h.addColumns(id, [op.at, 1])
              : h.removeColumns(id, [op.at, 1]);
      if (op.axis === "sheet") this.ids.splice(index, 1);
      this.indexNames();
      this.keys.clear();
      this.book.sheets.forEach((s, i) => {
        for (const k in s.cells) if (s.cells[k].formula) this.keys.add(`${i}:${k}`);
      });
      if (!this.keys.size) {
        this.destroy();
        return;
      }
      for (const c of changes) if ("address" in c) this.write(c.address);
    } catch {
      this.rebuild();
    }
  }
  sync(sheet: SheetData, keys: string[]) {
    const changed = (this.visibleChanges = new Set(keys));
    try {
      this.update(sheet, keys);
      return changed;
    } finally {
      this.visibleChanges = undefined;
    }
  }
  private update(sheet: SheetData, keys: string[]) {
    const i = this.book.sheets.indexOf(sheet),
      h = this.hf;
    if (!h) {
      if (keys.some((k) => sheet.cells[k]?.formula)) this.rebuild();
      return;
    }
    const size = { r: 0, c: 0 };
    for (const k of keys) {
      const a = ref(i, k),
        f = sheet.cells[k]?.formula;
      size.r = Math.max(size.r, a.row + 1);
      size.c = Math.max(size.c, a.col + 1);
      if (f) {
        this.keys.add(`${i}:${k}`);
        bounds(formulaText(f), size);
      } else this.keys.delete(`${i}:${k}`);
    }
    if (!this.keys.size) {
      this.destroy();
      return;
    }
    if (size.r > this.size.r || size.c > this.size.c) {
      this.rebuild();
      return;
    }
    const updates = h.batch(() => {
      for (const k of keys) h.setCellContents(ref(this.ids[i], k), this.input(sheet.cells[k], i));
    });
    for (const change of updates) if ("address" in change) this.write(change.address);
    for (const k of keys) if (sheet.cells[k]?.formula) this.write(ref(this.ids[i], k));
  }
  valid(text: string) {
    return opaque(normalize(text)) || (this.hf?.validateFormula(normalize(text)) ?? true);
  }
  evaluate(expr: string, sheet: SheetData): CellValue {
    try {
      const f = formulaText(expr);
      this.rebuild(f);
      const result = this.hf!.calculateFormula(f, this.ids[this.book.sheets.indexOf(sheet)]);
      return result instanceof DetailedCellError ? result.value : Array.isArray(result) ? "#SPILL!" : result;
    } catch {
      return "#ERROR!";
    } finally {
      this.destroy();
    }
  }
}
export function calculate(book: WorkbookData) {
  const engine = new FormulaSession(book);
  try {
    engine.rebuild();
  } finally {
    engine.destroy();
  }
}
