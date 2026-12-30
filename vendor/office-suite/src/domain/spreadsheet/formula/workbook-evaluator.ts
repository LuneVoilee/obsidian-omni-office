import { formatCellValue } from "../models/cell";
import type { CellData, CellValue } from "../models/cell";
import type { SheetData, WorkbookData } from "../models/workbook";
import { parseFormula, type BinaryOperator, type FormulaNode } from "./parser";

/**
 * Workbook-aware Excel formula evaluator.
 *
 * Every entry point receives the owning workbook explicitly — no global
 * WeakMap or workspace leaf scanning — so read-only embeds (which have no
 * WorkspaceLeaf) resolve cross-sheet references such as `=Sheet2!A1` and
 * `SUM(Sheet2!A1:A10)` exactly like the editor.
 *
 * Supports sheet-qualified references, absolute refs, nested calls, criteria
 * functions (COUNTIF/COUNTIFS/SUMIF/…), lookups (VLOOKUP/HLOOKUP/MATCH/INDEX),
 * dates on Excel serials, TEXT/VALUE and the usual error propagation semantics.
 */

const MS_PER_DAY = 86400000;
const astCache = new Map<string, FormulaNode>();

export class FormulaError {
  readonly code: string;
  constructor(code: string) {
    this.code = code;
  }
  toString(): string {
    return this.code;
  }
}

export type ScalarValue = string | number | boolean | null | undefined;
export type Value = ScalarValue | FormulaError;
export type EvalResult = Value | RangeValue;

export interface RangeValue {
  readonly isRange: true;
  sheet: SheetData;
  startRow: number;
  startCol: number;
  endRow: number;
  endCol: number;
}

interface EvalState {
  workbook?: WorkbookData;
  sheetsByName: Map<string, SheetData>;
  sheetIds: WeakMap<SheetData, number>;
  nextSheetId: number;
  caches: Map<SheetData, Map<string, Value>>;
  visiting: Set<string>;
  usedBounds: WeakMap<SheetData, { maxRow: number; maxCol: number } | null>;
}

interface EvalContext {
  // Scoped to this formula, including nested calls but not referenced cells.
  unsupported?: boolean;
  state: EvalState;
  sheet: SheetData;
}

type FormulaFunction = (args: FormulaNode[], ctx: EvalContext) => Value;

const FUNCTIONS = new Map<string, FormulaFunction>();

export function isFormulaError(value: unknown): value is FormulaError {
  return value instanceof FormulaError;
}

export function isRangeValue(value: unknown): value is RangeValue {
  return typeof value === "object" && value !== null && (value as { isRange?: unknown }).isRange === true;
}

function err(code: string): FormulaError {
  return new FormulaError(code);
}

function sheetId(sheet: SheetData, state: EvalState): number {
  let id = state.sheetIds.get(sheet);
  if (id === undefined) {
    id = state.nextSheetId++;
    state.sheetIds.set(sheet, id);
  }
  return id;
}

function normalizeName(name: string): string {
  return name.trim().toLowerCase();
}

function createState(workbook: WorkbookData | undefined, currentSheet: SheetData): EvalState {
  const state: EvalState = {
    workbook,
    sheetsByName: new Map(),
    sheetIds: new WeakMap(),
    nextSheetId: 1,
    caches: new Map(),
    visiting: new Set(),
    usedBounds: new WeakMap(),
  };
  const sheets = workbook ? workbook.sheets : [currentSheet];
  for (const sheet of sheets) {
    state.sheetsByName.set(normalizeName(sheet.name), sheet);
  }
  if (!state.sheetsByName.has(normalizeName(currentSheet.name))) {
    state.sheetsByName.set(normalizeName(currentSheet.name), currentSheet);
  }
  return state;
}

function resolveSheet(name: string | undefined, ctx: EvalContext): SheetData | FormulaError {
  if (!name) return ctx.sheet;
  const found = ctx.state.sheetsByName.get(normalizeName(name));
  if (found) return found;
  if (normalizeName(ctx.sheet.name) === normalizeName(name)) return ctx.sheet;
  return err("#REF!");
}

function getAst(formula: string): FormulaNode {
  const cached = astCache.get(formula);
  if (cached) return cached;
  const parsed = parseFormula(formula);
  if (astCache.size > 4000) astCache.clear();
  astCache.set(formula, parsed);
  return parsed;
}

function getCellValue(sheet: SheetData, row: number, col: number, state: EvalState): Value {
  if (row < 0 || col < 0) return err("#REF!");
  const key = `${row},${col}`;
  let cache = state.caches.get(sheet);
  if (!cache) {
    cache = new Map();
    state.caches.set(sheet, cache);
  }
  if (cache.has(key)) return cache.get(key);

  const cell = sheet.cells[key];
  if (!cell) {
    cache.set(key, null);
    return null;
  }

  if (!cell.formula || !cell.formula.startsWith("=")) {
    const raw = cell.value;
    cache.set(key, raw === undefined ? null : raw);
    return raw === undefined ? null : raw;
  }

  const visitKey = `${sheetId(sheet, state)}:${key}`;
  if (state.visiting.has(visitKey)) return err("#CIRCULAR!");

  state.visiting.add(visitKey);
  let result: Value;
  try {
    const ast = getAst(cell.formula);
    const ctx: EvalContext = { state, sheet };
    const evaluated = evaluateNode(ast, ctx);
    const imported = cell.excelCache;
    if (ctx.unsupported && imported?.formula === cell.formula) {
      const value = imported.error ? err(String(imported.value)) : imported.value;
      cache.set(key, value);
      cell.value = imported.value;
      cell.formatted = typeof imported.value === "number" && !cell.style?.numberFormat
        ? String(imported.value) : formatDisplayValue(value, cell.style?.numberFormat, state.workbook?.date1904);
      return value;
    }
    let scalar = scalarize(evaluated, state);
    if (scalar === undefined || scalar === null) scalar = 0;
    result = scalar;
  } catch (error) {
    result = error instanceof FormulaError ? error : err("#ERROR!");
  } finally {
    state.visiting.delete(visitKey);
  }

  cache.set(key, result);
  persistCellResult(cell, result, state.workbook?.date1904 === true);
  return result;
}

function persistCellResult(cell: CellData, result: Value, date1904 = false): void {
  if (result instanceof FormulaError) {
    cell.value = result.code;
    cell.formatted = result.code;
    return;
  }
  cell.value = result;
  cell.formatted = formatDisplayValue(result, cell.style?.numberFormat, date1904);
}

export function formatDisplayValue(value: Value, numberFormat?: string, date1904 = false): string {
  if (value instanceof FormulaError) return value.code;
  if (value === null || value === undefined) return "";
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  if (typeof value === "number") {
    if (!Number.isFinite(value)) return "#NUM!";
    if (numberFormat === "currency") {
      return `$${value.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
    }
    if (numberFormat === "percent") {
      return `${(value * 100).toFixed(2)}%`;
    }
    if (numberFormat === "date") {
      return serialToDateString(value, date1904);
    }
    return formatCellValue(value, numberFormat);
  }
  return String(value);
}

function scalarize(result: EvalResult, state: EvalState): Value {
  if (isRangeValue(result)) {
    return getCellValue(result.sheet, result.startRow, result.startCol, state);
  }
  return result;
}

function evalScalar(node: FormulaNode, ctx: EvalContext): Value {
  return scalarize(evaluateNode(node, ctx), ctx.state);
}

function evaluateNode(node: FormulaNode, ctx: EvalContext): EvalResult {
  switch (node.kind) {
    case "number":
    case "string":
    case "boolean":
      return node.value;
    case "error":
      return err(node.code);
    case "blank":
      return undefined;
    case "name":
      ctx.unsupported = true;
      return err("#NAME?");
    case "ref": {
      const target = resolveSheet(node.sheet, ctx);
      if (target instanceof FormulaError) return target;
      return getCellValue(target, node.row, node.col, ctx.state);
    }
    case "range": {
      const target = resolveSheet(node.sheet, ctx);
      if (target instanceof FormulaError) return target;
      // Preserve the exact range dimensions: clipping to populated bounds
      // changes blank-counting (COUNTIF) and INDEX/whole-column semantics.
      return {
        isRange: true,
        sheet: target,
        startRow: Math.min(node.startRow, node.endRow),
        startCol: Math.min(node.startCol, node.endCol),
        endRow: Math.max(node.startRow, node.endRow),
        endCol: Math.max(node.startCol, node.endCol),
      };
    }
    case "unary":
      return evalUnary(node.op, node.operand, ctx);
    case "binary":
      return evalBinary(node.op, node.left, node.right, ctx);
    case "function":
      return evaluateFunction(node.name, node.args, ctx);
  }
}

function evalUnary(op: string, operandNode: FormulaNode, ctx: EvalContext): Value {
  const operand = toNumber(evalScalar(operandNode, ctx));
  if (isFormulaError(operand)) return operand;
  if (op === "+") return operand;
  if (op === "-") return -operand;
  if (op === "%") return operand / 100;
  return err("#ERROR!");
}

function evalBinary(op: BinaryOperator, leftNode: FormulaNode, rightNode: FormulaNode, ctx: EvalContext): Value {
  const leftRaw = evalScalar(leftNode, ctx);
  if (isFormulaError(leftRaw)) return leftRaw;
  const rightRaw = evalScalar(rightNode, ctx);
  if (isFormulaError(rightRaw)) return rightRaw;

  if (op === "&") {
    const left = toText(leftRaw);
    if (isFormulaError(left)) return left;
    const right = toText(rightRaw);
    if (isFormulaError(right)) return right;
    return `${left}${right}`;
  }

  if (op === "=" || op === "<>" || op === "<" || op === ">" || op === "<=" || op === ">=") {
    const comparison = compareValues(leftRaw, rightRaw);
    if (isFormulaError(comparison)) return comparison;
    switch (op) {
      case "=":
        return comparison === 0;
      case "<>":
        return comparison !== 0;
      case "<":
        return comparison < 0;
      case ">":
        return comparison > 0;
      case "<=":
        return comparison <= 0;
      case ">=":
        return comparison >= 0;
    }
  }

  const left = toNumber(leftRaw);
  if (isFormulaError(left)) return left;
  const right = toNumber(rightRaw);
  if (isFormulaError(right)) return right;

  switch (op) {
    case "+":
      return left + right;
    case "-":
      return left - right;
    case "*":
      return left * right;
    case "/":
      return right === 0 ? err("#DIV/0!") : left / right;
    case "^":
      return Math.pow(left, right);
    default:
      return err("#ERROR!");
  }
}

function toNumber(value: Value): number | FormulaError {
  if (isFormulaError(value)) return value;
  if (value === null || value === undefined) return 0;
  if (typeof value === "number") return value;
  if (typeof value === "boolean") return value ? 1 : 0;
  const trimmed = value.trim();
  if (trimmed === "") return 0;
  const num = Number(trimmed);
  return Number.isNaN(num) ? err("#VALUE!") : num;
}

function toText(value: Value): string | FormulaError {
  if (isFormulaError(value)) return value;
  if (value === null || value === undefined) return "";
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  if (typeof value === "number") return numberToText(value);
  return value;
}

function numberToText(value: number): string {
  if (!Number.isFinite(value)) return "#NUM!";
  if (Object.is(value, -0)) return "0";
  return String(value);
}

function toBool(value: Value): boolean | FormulaError {
  if (isFormulaError(value)) return value;
  if (value === null || value === undefined) return false;
  if (typeof value === "boolean") return value;
  if (typeof value === "number") return value !== 0;
  const upper = value.trim().toUpperCase();
  if (upper === "TRUE") return true;
  if (upper === "FALSE" || upper === "") return false;
  return err("#VALUE!");
}

function isBlankValue(value: Value): boolean {
  return value === null || value === undefined;
}

function compareValues(left: Value, right: Value): number | FormulaError {
  if (isFormulaError(left)) return left;
  if (isFormulaError(right)) return right;

  let a: Value = isBlankValue(left) ? (typeof right === "string" ? "" : 0) : left;
  let b: Value = isBlankValue(right) ? (typeof a === "string" ? "" : 0) : right;
  if (typeof a === "boolean") a = a ? 1 : 0;
  if (typeof b === "boolean") b = b ? 1 : 0;

  if (typeof a === "number" && typeof b === "number") {
    if (a === b) return 0;
    return a < b ? -1 : 1;
  }
  if (typeof a === "string" && typeof b === "string") {
    const la = a.toLowerCase();
    const lb = b.toLowerCase();
    if (la === lb) return 0;
    return la < lb ? -1 : 1;
  }
  // Excel sorts numbers before text.
  return typeof a === "number" ? -1 : 1;
}

function valuesEqual(left: Value, right: Value): boolean {
  const cmp = compareValues(left, right);
  return !isFormulaError(cmp) && cmp === 0;
}

const DENSE_RANGE_LIMIT = 20000;

function getUsedBounds(
  sheet: SheetData,
  state: EvalState
): { maxRow: number; maxCol: number } | null {
  if (state.usedBounds.has(sheet)) return state.usedBounds.get(sheet) ?? null;
  let maxRow = -1;
  let maxCol = -1;
  for (const key in sheet.cells) {
    const comma = key.indexOf(",");
    if (comma <= 0) continue;
    const r = Number(key.slice(0, comma));
    const c = Number(key.slice(comma + 1));
    if (!Number.isFinite(r) || !Number.isFinite(c)) continue;
    if (r > maxRow) maxRow = r;
    if (c > maxCol) maxCol = c;
  }
  const bounds = maxRow >= 0 && maxCol >= 0 ? { maxRow, maxCol } : null;
  state.usedBounds.set(sheet, bounds);
  return bounds;
}

interface RangePos {
  r: number;
  c: number;
  dr?: number;
  dc?: number;
}

/** Populated cell coordinates inside `range` (no blank materialization). */
function populatedRangePositions(range: RangeValue): RangePos[] {
  const out: RangePos[] = [];
  const cells = range.sheet.cells;
  for (const key in cells) {
    const comma = key.indexOf(",");
    if (comma <= 0) continue;
    const r = Number(key.slice(0, comma));
    const c = Number(key.slice(comma + 1));
    if (!Number.isFinite(r) || !Number.isFinite(c)) continue;
    if (r < range.startRow || r > range.endRow) continue;
    if (c < range.startCol || c > range.endCol) continue;
    if (!cells[key]) continue;
    out.push({ r, c });
  }
  return out;
}

function rangeCellCount(range: RangeValue): number {
  return (
    Math.max(0, range.endRow - range.startRow + 1) *
    Math.max(0, range.endCol - range.startCol + 1)
  );
}

/** Collect unique (dr,dc) offsets populated in any of the given ranges. */
function collectPopulatedOffsets(ranges: RangeValue[]): Map<string, RangePos> {
  const offsets = new Map<string, RangePos>();
  for (const range of ranges) {
    const rows = range.endRow - range.startRow + 1;
    const cols = range.endCol - range.startCol + 1;
    for (const pos of populatedRangePositions(range)) {
      const dr = pos.r - range.startRow;
      const dc = pos.c - range.startCol;
      if (dr < 0 || dr >= rows || dc < 0 || dc >= cols) continue;
      const key = `${dr},${dc}`;
      if (!offsets.has(key)) offsets.set(key, { r: 0, c: 0, dr, dc });
    }
  }
  return offsets;
}

function collectRangeValues(range: RangeValue, state: EvalState, skipErrors: boolean): Value[] | FormulaError {
  const values: Value[] = [];
  const rows = range.endRow - range.startRow + 1;
  const cols = range.endCol - range.startCol + 1;
  if (rows * cols > DENSE_RANGE_LIMIT) {
    // Whole-column / whole-row references (A:A, 1:1) cover a million cells.
    // Iterate only populated cells inside the bounds instead of allocating a
    // dense array for every blank cell.
    const keys: Array<{ r: number; c: number }> = [];
    const cells = range.sheet.cells;
    for (const key in cells) {
      const comma = key.indexOf(",");
      if (comma <= 0) continue;
      const r = Number(key.slice(0, comma));
      const c = Number(key.slice(comma + 1));
      if (!Number.isFinite(r) || !Number.isFinite(c)) continue;
      if (r < range.startRow || r > range.endRow) continue;
      if (c < range.startCol || c > range.endCol) continue;
      const cell = cells[key];
      if (!cell) continue;
      if (cell.value === undefined && cell.value === null && !cell.formula) continue;
      keys.push({ r, c });
    }
    keys.sort((a, b) => (a.r - b.r) || (a.c - b.c));
    for (const pos of keys) {
      const value = getCellValue(range.sheet, pos.r, pos.c, state);
      if (isFormulaError(value) && !skipErrors) return value;
      if (!isBlankValue(value)) values.push(value);
    }
    return values;
  }
  for (let r = range.startRow; r <= range.endRow; r++) {
    for (let c = range.startCol; c <= range.endCol; c++) {
      const value = getCellValue(range.sheet, r, c, state);
      if (isFormulaError(value) && !skipErrors) return value;
      values.push(value);
    }
  }
  return values;
}

function collectArgValues(node: FormulaNode, ctx: EvalContext, skipErrors = false): Value[] | FormulaError {
  const result = evaluateNode(node, ctx);
  if (isRangeValue(result)) return collectRangeValues(result, ctx.state, skipErrors);
  if (isFormulaError(result) && !skipErrors) return result;
  return [result];
}

function evalRangeArg(node: FormulaNode, ctx: EvalContext): RangeValue | FormulaError {
  const result = evaluateNode(node, ctx);
  if (isFormulaError(result)) return result;
  if (isRangeValue(result)) return result;
  return err("#VALUE!");
}

function argAt(args: FormulaNode[], index: number): FormulaNode {
  return args[index] ?? { kind: "blank" };
}

function numArg(args: FormulaNode[], index: number, ctx: EvalContext, fallback?: number): number | FormulaError {
  if (args[index] === undefined && fallback !== undefined) return fallback;
  return toNumber(evalScalar(argAt(args, index), ctx));
}

function textArg(args: FormulaNode[], index: number, ctx: EvalContext): string | FormulaError {
  return toText(evalScalar(argAt(args, index), ctx));
}

function boolArg(args: FormulaNode[], index: number, ctx: EvalContext, fallback: boolean): boolean | FormulaError {
  if (args[index] === undefined) return fallback;
  return toBool(evalScalar(argAt(args, index), ctx));
}

// ---------------------------------------------------------------------------
// Criteria matching (COUNTIF / SUMIF / AVERAGEIF family)
// ---------------------------------------------------------------------------

type CriteriaOperator = "=" | "<>" | "<" | ">" | "<=" | ">=";

interface ParsedCriterion {
  op: CriteriaOperator;
  operand: string | number | boolean | null;
  hasWildcard: boolean;
}

function parseCriterion(raw: Value): ParsedCriterion | FormulaError {
  if (isFormulaError(raw)) return raw;
  if (raw === null || raw === undefined) return { op: "=", operand: null, hasWildcard: false };
  if (typeof raw === "number") return { op: "=", operand: raw, hasWildcard: false };
  if (typeof raw === "boolean") return { op: "=", operand: raw, hasWildcard: false };

  let op: CriteriaOperator = "=";
  let rest = raw;
  if (raw.startsWith("<=") || raw.startsWith(">=") || raw.startsWith("<>")) {
    op = raw.slice(0, 2) as CriteriaOperator;
    rest = raw.slice(2);
  } else if (raw.startsWith("=") || raw.startsWith("<") || raw.startsWith(">")) {
    op = raw.slice(0, 1) as CriteriaOperator;
    rest = raw.slice(1);
  }

  const trimmed = rest.trim();
  if (/^[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$/.test(trimmed)) {
    return { op, operand: Number(trimmed), hasWildcard: false };
  }
  const upper = trimmed.toUpperCase();
  if (upper === "TRUE" || upper === "FALSE") {
    return { op, operand: upper === "TRUE", hasWildcard: false };
  }
  return { op, operand: rest, hasWildcard: /[*?~]/.test(rest) };
}

function wildcardToRegExp(pattern: string): RegExp {
  let source = "^";
  for (let i = 0; i < pattern.length; i++) {
    const ch = pattern[i];
    if (ch === "~" && i + 1 < pattern.length) {
      i++;
      source += escapeRegExp(pattern[i]);
    } else if (ch === "*") {
      source += ".*";
    } else if (ch === "?") {
      source += ".";
    } else {
      source += escapeRegExp(ch);
    }
  }
  source += "$";
  return new RegExp(source, "i");
}

function escapeRegExp(text: string): string {
  return text.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

function matchesCriterion(value: Value, criterion: ParsedCriterion): boolean {
  if (isFormulaError(value)) return false;
  const op = criterion.op;

  if (typeof criterion.operand === "number") {
    let num: number;
    if (typeof value === "number") {
      num = value;
    } else if (typeof value === "boolean") {
      num = value ? 1 : 0;
    } else if (typeof value === "string" && value.trim() !== "" && !Number.isNaN(Number(value))) {
      num = Number(value);
    } else {
      return op === "<>";
    }
    switch (op) {
      case "=":
        return num === criterion.operand;
      case "<>":
        return num !== criterion.operand;
      case "<":
        return num < criterion.operand;
      case ">":
        return num > criterion.operand;
      case "<=":
        return num <= criterion.operand;
      case ">=":
        return num >= criterion.operand;
    }
  }

  if (typeof criterion.operand === "boolean") {
    if (isBlankValue(value) || value === "") return op === "<>";
    const boolValue = typeof value === "boolean" ? value : typeof value === "number" ? value !== 0 : null;
    if (boolValue === null) return op === "<>";
    if (op === "=") return boolValue === criterion.operand;
    if (op === "<>") return boolValue !== criterion.operand;
    return false;
  }

  if (criterion.operand === null) {
    const blank = isBlankValue(value) || value === "";
    if (op === "=") return blank;
    if (op === "<>") return !blank;
    return false;
  }

  const operand = criterion.operand;
  let cellText: string;
  if (isBlankValue(value)) cellText = "";
  else if (typeof value === "number") cellText = numberToText(value);
  else if (typeof value === "boolean") cellText = value ? "TRUE" : "FALSE";
  else if (typeof value === "string") cellText = value;
  else cellText = "";
  if (criterion.hasWildcard && (op === "=" || op === "<>")) {
    const matched = wildcardToRegExp(operand).test(cellText);
    return op === "=" ? matched : !matched;
  }
  const left = cellText.toLowerCase();
  const right = operand.toLowerCase();
  switch (op) {
    case "=":
      return left === right;
    case "<>":
      return left !== right;
    case "<":
      return left < right;
    case ">":
      return left > right;
    case "<=":
      return left <= right;
    case ">=":
      return left >= right;
  }
}

function countIf(args: FormulaNode[], ctx: EvalContext): Value {
  const range = evalRangeArg(argAt(args, 0), ctx);
  if (isFormulaError(range)) return range;
  const criterion = parseCriterion(evalScalar(argAt(args, 1), ctx));
  if (isFormulaError(criterion)) return criterion;
  const total = rangeCellCount(range);
  if (total > DENSE_RANGE_LIMIT) {
    let count = 0;
    let populated = 0;
    for (const pos of populatedRangePositions(range)) {
      populated++;
      const value = getCellValue(range.sheet, pos.r, pos.c, ctx.state);
      if (matchesCriterion(value, criterion)) count++;
    }
    if (matchesCriterion(undefined, criterion)) count += total - populated;
    return count;
  }
  let count = 0;
  for (let r = range.startRow; r <= range.endRow; r++) {
    for (let c = range.startCol; c <= range.endCol; c++) {
      const value = getCellValue(range.sheet, r, c, ctx.state);
      if (matchesCriterion(value, criterion)) count++;
    }
  }
  return count;
}

interface CriteriaPair {
  range: RangeValue;
  criterion: ParsedCriterion;
}

function collectCriteriaPairs(args: FormulaNode[], startIndex: number, ctx: EvalContext): CriteriaPair[] | FormulaError {
  const pairs: CriteriaPair[] = [];
  for (let i = startIndex; i + 1 < args.length; i += 2) {
    const range = evalRangeArg(args[i], ctx);
    if (isFormulaError(range)) return range;
    const criterion = parseCriterion(evalScalar(args[i + 1], ctx));
    if (isFormulaError(criterion)) return criterion;
    if (pairs.length > 0) {
      const first = pairs[0].range;
      const rows = range.endRow - range.startRow;
      const cols = range.endCol - range.startCol;
      if (rows !== first.endRow - first.startRow || cols !== first.endCol - first.startCol) {
        return err("#VALUE!");
      }
    }
    pairs.push({ range, criterion });
  }
  return pairs;
}

function countIfs(args: FormulaNode[], ctx: EvalContext): Value {
  const pairs = collectCriteriaPairs(args, 0, ctx);
  if (isFormulaError(pairs)) return pairs;
  if (pairs.length === 0) return err("#VALUE!");
  const first = pairs[0].range;
  const rows = first.endRow - first.startRow + 1;
  const cols = first.endCol - first.startCol + 1;
  const total = rows * cols;
  let count = 0;
  if (total > DENSE_RANGE_LIMIT) {
    const offsets = collectPopulatedOffsets(pairs.map((p) => p.range));
    for (const offset of offsets.values()) {
      const dr = offset.dr ?? 0;
      const dc = offset.dc ?? 0;
      let allMatch = true;
      for (const pair of pairs) {
        const value = getCellValue(pair.range.sheet, pair.range.startRow + dr, pair.range.startCol + dc, ctx.state);
        if (!matchesCriterion(value, pair.criterion)) {
          allMatch = false;
          break;
        }
      }
      if (allMatch) count++;
    }
    if (pairs.every((pair) => matchesCriterion(undefined, pair.criterion))) {
      count += total - offsets.size;
    }
    return count;
  }
  for (let dr = 0; dr < rows; dr++) {
    for (let dc = 0; dc < cols; dc++) {
      let allMatch = true;
      for (const pair of pairs) {
        const value = getCellValue(pair.range.sheet, pair.range.startRow + dr, pair.range.startCol + dc, ctx.state);
        if (!matchesCriterion(value, pair.criterion)) {
          allMatch = false;
          break;
        }
      }
      if (allMatch) count++;
    }
  }
  return count;
}

function sumIf(args: FormulaNode[], ctx: EvalContext): Value {
  const range = evalRangeArg(argAt(args, 0), ctx);
  if (isFormulaError(range)) return range;
  const criterion = parseCriterion(evalScalar(argAt(args, 1), ctx));
  if (isFormulaError(criterion)) return criterion;
  let sumRange = range;
  if (args[2] !== undefined) {
    const resolved = evalRangeArg(args[2], ctx);
    if (isFormulaError(resolved)) return resolved;
    sumRange = resolved;
  }
  let total = 0;
  const rows = range.endRow - range.startRow + 1;
  const cols = range.endCol - range.startCol + 1;
  if (rows * cols > DENSE_RANGE_LIMIT) {
    const offsets = collectPopulatedOffsets([range, sumRange]);
    for (const offset of offsets.values()) {
      const dr = offset.dr ?? 0;
      const dc = offset.dc ?? 0;
      const value = getCellValue(range.sheet, range.startRow + dr, range.startCol + dc, ctx.state);
      if (!matchesCriterion(value, criterion)) continue;
      const target = getCellValue(sumRange.sheet, sumRange.startRow + dr, sumRange.startCol + dc, ctx.state);
      if (isFormulaError(target)) return target;
      if (typeof target === "number") total += target;
    }
    return total;
  }
  for (let dr = 0; dr < rows; dr++) {
    for (let dc = 0; dc < cols; dc++) {
      const value = getCellValue(range.sheet, range.startRow + dr, range.startCol + dc, ctx.state);
      if (!matchesCriterion(value, criterion)) continue;
      const target = getCellValue(sumRange.sheet, sumRange.startRow + dr, sumRange.startCol + dc, ctx.state);
      if (isFormulaError(target)) return target;
      if (typeof target === "number") total += target;
    }
  }
  return total;
}

function sumIfs(args: FormulaNode[], ctx: EvalContext): Value {
  const sumRange = evalRangeArg(argAt(args, 0), ctx);
  if (isFormulaError(sumRange)) return sumRange;
  const pairs = collectCriteriaPairs(args, 1, ctx);
  if (isFormulaError(pairs)) return pairs;
  if (pairs.length === 0) return err("#VALUE!");
  const rows = pairs[0].range.endRow - pairs[0].range.startRow + 1;
  const cols = pairs[0].range.endCol - pairs[0].range.startCol + 1;
  let total = 0;
  if (rows * cols > DENSE_RANGE_LIMIT) {
    const offsets = collectPopulatedOffsets([sumRange, ...pairs.map((p) => p.range)]);
    for (const offset of offsets.values()) {
      const dr = offset.dr ?? 0;
      const dc = offset.dc ?? 0;
      let allMatch = true;
      for (const pair of pairs) {
        const value = getCellValue(pair.range.sheet, pair.range.startRow + dr, pair.range.startCol + dc, ctx.state);
        if (!matchesCriterion(value, pair.criterion)) {
          allMatch = false;
          break;
        }
      }
      if (!allMatch) continue;
      const target = getCellValue(sumRange.sheet, sumRange.startRow + dr, sumRange.startCol + dc, ctx.state);
      if (isFormulaError(target)) return target;
      if (typeof target === "number") total += target;
    }
    return total;
  }
  for (let dr = 0; dr < rows; dr++) {
    for (let dc = 0; dc < cols; dc++) {
      let allMatch = true;
      for (const pair of pairs) {
        const value = getCellValue(pair.range.sheet, pair.range.startRow + dr, pair.range.startCol + dc, ctx.state);
        if (!matchesCriterion(value, pair.criterion)) {
          allMatch = false;
          break;
        }
      }
      if (!allMatch) continue;
      const target = getCellValue(sumRange.sheet, sumRange.startRow + dr, sumRange.startCol + dc, ctx.state);
      if (isFormulaError(target)) return target;
      if (typeof target === "number") total += target;
    }
  }
  return total;
}

function averageIf(args: FormulaNode[], ctx: EvalContext): Value {
  const range = evalRangeArg(argAt(args, 0), ctx);
  if (isFormulaError(range)) return range;
  const criterion = parseCriterion(evalScalar(argAt(args, 1), ctx));
  if (isFormulaError(criterion)) return criterion;
  let averageRange = range;
  if (args[2] !== undefined) {
    const resolved = evalRangeArg(args[2], ctx);
    if (isFormulaError(resolved)) return resolved;
    averageRange = resolved;
  }
  let total = 0;
  let count = 0;
  const rows = range.endRow - range.startRow + 1;
  const cols = range.endCol - range.startCol + 1;
  if (rows * cols > DENSE_RANGE_LIMIT) {
    const offsets = collectPopulatedOffsets([range, averageRange]);
    for (const offset of offsets.values()) {
      const dr = offset.dr ?? 0;
      const dc = offset.dc ?? 0;
      const value = getCellValue(range.sheet, range.startRow + dr, range.startCol + dc, ctx.state);
      if (!matchesCriterion(value, criterion)) continue;
      const target = getCellValue(averageRange.sheet, averageRange.startRow + dr, averageRange.startCol + dc, ctx.state);
      if (isFormulaError(target)) return target;
      if (typeof target === "number") {
        total += target;
        count++;
      }
    }
    return count === 0 ? err("#DIV/0!") : total / count;
  }
  for (let dr = 0; dr < rows; dr++) {
    for (let dc = 0; dc < cols; dc++) {
      const value = getCellValue(range.sheet, range.startRow + dr, range.startCol + dc, ctx.state);
      if (!matchesCriterion(value, criterion)) continue;
      const target = getCellValue(averageRange.sheet, averageRange.startRow + dr, averageRange.startCol + dc, ctx.state);
      if (isFormulaError(target)) return target;
      if (typeof target === "number") {
        total += target;
        count++;
      }
    }
  }
  return count === 0 ? err("#DIV/0!") : total / count;
}

function averageIfs(args: FormulaNode[], ctx: EvalContext): Value {
  const averageRange = evalRangeArg(argAt(args, 0), ctx);
  if (isFormulaError(averageRange)) return averageRange;
  const pairs = collectCriteriaPairs(args, 1, ctx);
  if (isFormulaError(pairs)) return pairs;
  if (pairs.length === 0) return err("#VALUE!");
  const rows = pairs[0].range.endRow - pairs[0].range.startRow + 1;
  const cols = pairs[0].range.endCol - pairs[0].range.startCol + 1;
  let total = 0;
  let count = 0;
  if (rows * cols > DENSE_RANGE_LIMIT) {
    const offsets = collectPopulatedOffsets([averageRange, ...pairs.map((p) => p.range)]);
    for (const offset of offsets.values()) {
      const dr = offset.dr ?? 0;
      const dc = offset.dc ?? 0;
      let allMatch = true;
      for (const pair of pairs) {
        const value = getCellValue(pair.range.sheet, pair.range.startRow + dr, pair.range.startCol + dc, ctx.state);
        if (!matchesCriterion(value, pair.criterion)) {
          allMatch = false;
          break;
        }
      }
      if (!allMatch) continue;
      const target = getCellValue(averageRange.sheet, averageRange.startRow + dr, averageRange.startCol + dc, ctx.state);
      if (isFormulaError(target)) return target;
      if (typeof target === "number") {
        total += target;
        count++;
      }
    }
    return count === 0 ? err("#DIV/0!") : total / count;
  }
  for (let dr = 0; dr < rows; dr++) {
    for (let dc = 0; dc < cols; dc++) {
      let allMatch = true;
      for (const pair of pairs) {
        const value = getCellValue(pair.range.sheet, pair.range.startRow + dr, pair.range.startCol + dc, ctx.state);
        if (!matchesCriterion(value, pair.criterion)) {
          allMatch = false;
          break;
        }
      }
      if (!allMatch) continue;
      const target = getCellValue(averageRange.sheet, averageRange.startRow + dr, averageRange.startCol + dc, ctx.state);
      if (isFormulaError(target)) return target;
      if (typeof target === "number") {
        total += target;
        count++;
      }
    }
  }
  return count === 0 ? err("#DIV/0!") : total / count;
}

// ---------------------------------------------------------------------------
// Date helpers (Excel 1900 serial system)
// ---------------------------------------------------------------------------

interface DateParts {
  year: number;
  month: number;
  day: number;
  hour: number;
  minute: number;
  second: number;
}

function serialToParts(serial: number, date1904 = false): DateParts {
  let whole = Math.floor(serial + 1e-9);
  let fraction = serial - whole;
  if (fraction < 0) fraction += 1;
  let totalSeconds = Math.round(fraction * 86400);
  if (totalSeconds >= 86400) {
    totalSeconds -= 86400;
    whole += 1;
  }
  const date = date1904
    ? new Date(Date.UTC(1904, 0, 1) + whole * MS_PER_DAY)
    : new Date(Date.UTC(1899, 11, whole >= 60 ? 30 : 31) + whole * MS_PER_DAY);
  return {
    year: date.getUTCFullYear(),
    month: date.getUTCMonth() + 1,
    day: date.getUTCDate(),
    hour: Math.floor(totalSeconds / 3600) % 24,
    minute: Math.floor(totalSeconds / 60) % 60,
    second: totalSeconds % 60,
  };
}

function parseDateText(text: string): DateParts | null {
  const trimmed = text.trim();
  const match =
    /^([0-9]{4})[-/.年]([0-9]{1,2})[-/.月]([0-9]{1,2})日?(?:[ T]([0-9]{1,2}):([0-9]{1,2})(?::([0-9]{1,2}))?)?$/.exec(
      trimmed
    );
  if (match) {
    const year = Number(match[1]);
    const month = Number(match[2]);
    const day = Number(match[3]);
    if (month < 1 || month > 12 || day < 1 || day > 31) return null;
    return {
      year,
      month,
      day,
      hour: Number(match[4] ?? 0),
      minute: Number(match[5] ?? 0),
      second: Number(match[6] ?? 0),
    };
  }
  const parsed = Date.parse(trimmed);
  if (Number.isNaN(parsed)) return null;
  const date = new Date(parsed);
  return {
    year: date.getUTCFullYear(),
    month: date.getUTCMonth() + 1,
    day: date.getUTCDate(),
    hour: date.getUTCHours(),
    minute: date.getUTCMinutes(),
    second: date.getUTCSeconds(),
  };
}

function valueToDateParts(value: Value, date1904 = false): DateParts | FormulaError {
  if (isFormulaError(value)) return value;
  if (typeof value === "number") {
    if (!Number.isFinite(value)) return err("#NUM!");
    return serialToParts(value, date1904);
  }
  if (typeof value === "boolean") return serialToParts(value ? 1 : 0, date1904);
  if (typeof value === "string") {
    const parsed = parseDateText(value);
    return parsed ?? err("#VALUE!");
  }
  return err("#VALUE!");
}

function dateToSerial(
  year: number,
  month: number,
  day: number,
  timeFraction = 0,
  date1904 = false
): number {
  const utc = Date.UTC(year, month - 1, day);
  if (date1904) {
    return Math.round((utc - Date.UTC(1904, 0, 1)) / MS_PER_DAY) + timeFraction;
  }
  let serial = Math.round((utc - Date.UTC(1899, 11, 30)) / MS_PER_DAY);
  if (utc < Date.UTC(1900, 2, 1)) serial -= 1;
  return serial + timeFraction;
}

function pad2(value: number): string {
  return String(value).padStart(2, "0");
}

export function serialToDateString(serial: number, date1904 = false): string {
  if (!Number.isFinite(serial)) return String(serial);
  if (!date1904 && Math.floor(serial) === 60) return "1900-02-29";
  const parts = serialToParts(serial, date1904);
  return `${String(parts.year).padStart(4, "0")}-${pad2(parts.month)}-${pad2(parts.day)}`;
}

function isDate1904(ctx: EvalContext): boolean {
  return ctx.state.workbook?.date1904 === true;
}

// ---------------------------------------------------------------------------
// TEXT() formatting helpers
// ---------------------------------------------------------------------------

function formatExcelText(value: Value, format: string, date1904 = false): string | FormulaError {
  if (isFormulaError(value)) return value;
  if (format === "" || format === "@") {
    return toText(value);
  }
  if (typeof value === "string") {
    const parsed = Number(value.trim());
    if (value.trim() === "" || Number.isNaN(parsed)) return value;
  }
  const num = toNumber(value);
  if (isFormulaError(num)) return toText(value);
  if (format.includes(";")) {
    const sections = format.split(";");
    const section = num < 0 && sections[1] !== undefined ? sections[1] : num > 0 ? sections[0] : sections[2] ?? sections[0];
    return formatNumberSection(num, section, date1904);
  }
  return formatNumberSection(num, format, date1904);
}

function formatNumberSection(value: number, section: string, date1904 = false): string {
  let cleaned = section.replace(/\[[^\]]*\]/g, "");
  cleaned = cleaned.replace(/"([^"]*)"/g, "$1").replace(/\\(.)/g, "$1");

  if (/[yYdD]/.test(cleaned) && !/[#0]/.test(cleaned.replace(/[yYmMdDhHsS:/\-. ]/g, ""))) {
    const parts = serialToParts(value, date1904);
    return cleaned
      .replace(/yyyy/gi, String(parts.year).padStart(4, "0"))
      .replace(/yy/gi, pad2(parts.year % 100))
      .replace(/mm/g, pad2(parts.month))
      .replace(/m/g, String(parts.month))
      .replace(/dd/gi, pad2(parts.day))
      .replace(/d/gi, String(parts.day))
      .replace(/hh/gi, pad2(parts.hour))
      .replace(/ss/gi, pad2(parts.second));
  }

  const isPercent = cleaned.includes("%");
  const sectionValue = isPercent ? value * 100 : value;
  const match = /^(.*?)([0#][0#,.]*)(.*)$/.exec(cleaned);
  if (!match) return String(value);

  let prefix = match[1];
  const pattern = match[2];
  let suffix = match[3];
  if (isPercent && !suffix.includes("%")) suffix += "%";
  prefix = prefix.replace(/,/g, "");

  const useGrouping = pattern.includes(",");
  const patternNoCommas = pattern.replace(/,/g, "");
  const [intPattern, fracPatternRaw = ""] = patternNoCommas.split(".");
  const minIntegerDigits = (intPattern.match(/0/g) ?? []).length;
  const fractionDigits = (fracPatternRaw.match(/[0#]/g) ?? []).length;
  const minFractionDigits = (fracPatternRaw.match(/0/g) ?? []).length;

  const negative = sectionValue < 0;
  const fixed = Math.abs(sectionValue).toFixed(fractionDigits);
  const dot = fixed.indexOf(".");
  let intPart = dot >= 0 ? fixed.slice(0, dot) : fixed;
  let fracPart = dot >= 0 ? fixed.slice(dot + 1) : "";
  if (intPart === "0" && minIntegerDigits === 0) intPart = "";
  while (intPart.length < minIntegerDigits) intPart = `0${intPart}`;
  while (fracPart.length > minFractionDigits && fracPart.endsWith("0")) fracPart = fracPart.slice(0, -1);
  if (useGrouping && intPart.length > 3) {
    intPart = intPart.replace(/\B(?=(\d{3})+(?!\d))/g, ",");
  }
  const numberText = fracPart ? `${intPart}.${fracPart}` : intPart || "0";
  return `${negative ? "-" : ""}${prefix}${numberText}${suffix}`;
}

// ---------------------------------------------------------------------------
// Math / statistical functions
// ---------------------------------------------------------------------------

function sum(args: FormulaNode[], ctx: EvalContext): Value {
  let total = 0;
  for (const arg of args) {
    const result = evaluateNode(arg, ctx);
    if (isRangeValue(result)) {
      for (let r = result.startRow; r <= result.endRow; r++) {
        for (let c = result.startCol; c <= result.endCol; c++) {
          const value = getCellValue(result.sheet, r, c, ctx.state);
          if (isFormulaError(value)) return value;
          if (typeof value === "number") total += value;
        }
      }
    } else {
      if (isFormulaError(result)) return result;
      if (result === null || result === undefined || result === "") continue;
      const num = toNumber(result);
      if (isFormulaError(num)) return num;
      total += num;
    }
  }
  return total;
}

function average(args: FormulaNode[], ctx: EvalContext): Value {
  let total = 0;
  let count = 0;
  for (const arg of args) {
    const result = evaluateNode(arg, ctx);
    if (isRangeValue(result)) {
      const values = collectRangeValues(result, ctx.state, false);
      if (isFormulaError(values)) return values;
      for (const value of values) {
        if (typeof value === "number") {
          total += value;
          count++;
        }
      }
    } else {
      if (isFormulaError(result)) return result;
      if (result === null || result === undefined || result === "") continue;
      const num = toNumber(result);
      if (isFormulaError(num)) return num;
      total += num;
      count++;
    }
  }
  return count === 0 ? err("#DIV/0!") : total / count;
}

function count(args: FormulaNode[], ctx: EvalContext): Value {
  let total = 0;
  for (const arg of args) {
    const result = evaluateNode(arg, ctx);
    if (isRangeValue(result)) {
      for (let r = result.startRow; r <= result.endRow; r++) {
        for (let c = result.startCol; c <= result.endCol; c++) {
          const value = getCellValue(result.sheet, r, c, ctx.state);
          if (typeof value === "number") total++;
        }
      }
    } else {
      if (isFormulaError(result)) return result;
      if (typeof result === "number" || typeof result === "boolean") total++;
      else if (typeof result === "string" && result.trim() !== "" && !Number.isNaN(Number(result))) total++;
    }
  }
  return total;
}

function counta(args: FormulaNode[], ctx: EvalContext): Value {
  let total = 0;
  for (const arg of args) {
    const values = collectArgValues(arg, ctx, true);
    if (isFormulaError(values)) return values;
    for (const value of values) {
      if (value === null || value === undefined || value === "") continue;
      total++;
    }
  }
  return total;
}

function matchNumbers(args: FormulaNode[], ctx: EvalContext, pickMax: boolean): Value {
  let found = false;
  let best = pickMax ? -Infinity : Infinity;
  for (const arg of args) {
    const result = evaluateNode(arg, ctx);
    if (isRangeValue(result)) {
      for (let r = result.startRow; r <= result.endRow; r++) {
        for (let c = result.startCol; c <= result.endCol; c++) {
          const value = getCellValue(result.sheet, r, c, ctx.state);
          if (isFormulaError(value)) return value;
          if (typeof value === "number") {
            found = true;
            if (pickMax ? value > best : value < best) best = value;
          }
        }
      }
    } else {
      if (isFormulaError(result)) return result;
      if (result === null || result === undefined || result === "") continue;
      const num = toNumber(result);
      if (isFormulaError(num)) return num;
      found = true;
      if (pickMax ? num > best : num < best) best = num;
    }
  }
  return found ? best : 0;
}

function product(args: FormulaNode[], ctx: EvalContext): Value {
  let result = 1;
  let found = false;
  for (const arg of args) {
    const values = collectArgValues(arg, ctx, false);
    if (isFormulaError(values)) return values;
    for (const value of values) {
      if (typeof value !== "number" && !(typeof value === "string" && value.trim() !== "" && !Number.isNaN(Number(value)))) {
        continue;
      }
      const num = toNumber(value);
      if (isFormulaError(num)) return num;
      result *= num;
      found = true;
    }
  }
  return found ? result : 0;
}

function roundHalfAway(value: number, digits: number): number {
  const factor = Math.pow(10, digits);
  const scaled = value * factor;
  const rounded = Math.round(Math.abs(scaled) + 1e-12) * Math.sign(scaled);
  return rounded / factor;
}

function roundDownMagnitude(value: number, digits: number): number {
  const factor = Math.pow(10, digits);
  const scaled = value * factor;
  const rounded = Math.trunc(Math.abs(scaled) + 1e-12) * Math.sign(scaled);
  return rounded / factor;
}

function round(args: FormulaNode[], ctx: EvalContext): Value {
  const value = numArg(args, 0, ctx);
  if (isFormulaError(value)) return value;
  const digits = numArg(args, 1, ctx, 0);
  if (isFormulaError(digits)) return digits;
  return roundHalfAway(value, Math.trunc(digits));
}

function roundUp(args: FormulaNode[], ctx: EvalContext): Value {
  const value = numArg(args, 0, ctx);
  if (isFormulaError(value)) return value;
  const digits = numArg(args, 1, ctx, 0);
  if (isFormulaError(digits)) return digits;
  const factor = Math.pow(10, Math.trunc(digits));
  const scaled = Math.abs(value) * factor;
  return (Math.ceil(scaled - 1e-12) * Math.sign(value)) / factor;
}

function roundDown(args: FormulaNode[], ctx: EvalContext): Value {
  const value = numArg(args, 0, ctx);
  if (isFormulaError(value)) return value;
  const digits = numArg(args, 1, ctx, 0);
  if (isFormulaError(digits)) return digits;
  return roundDownMagnitude(value, Math.trunc(digits));
}

function trunc(args: FormulaNode[], ctx: EvalContext): Value {
  const value = numArg(args, 0, ctx);
  if (isFormulaError(value)) return value;
  const digits = numArg(args, 1, ctx, 0);
  if (isFormulaError(digits)) return digits;
  return roundDownMagnitude(value, Math.trunc(digits));
}

function intFunc(args: FormulaNode[], ctx: EvalContext): Value {
  const value = numArg(args, 0, ctx);
  if (isFormulaError(value)) return value;
  return Math.floor(value);
}

function modFunc(args: FormulaNode[], ctx: EvalContext): Value {
  const value = numArg(args, 0, ctx);
  if (isFormulaError(value)) return value;
  const divisor = numArg(args, 1, ctx);
  if (isFormulaError(divisor)) return divisor;
  if (divisor === 0) return err("#DIV/0!");
  return value - divisor * Math.floor(value / divisor);
}

function sqrt(args: FormulaNode[], ctx: EvalContext): Value {
  const value = numArg(args, 0, ctx);
  if (isFormulaError(value)) return value;
  if (value < 0) return err("#NUM!");
  return Math.sqrt(value);
}

function abs(args: FormulaNode[], ctx: EvalContext): Value {
  const value = numArg(args, 0, ctx);
  if (isFormulaError(value)) return value;
  return Math.abs(value);
}

function power(args: FormulaNode[], ctx: EvalContext): Value {
  const base = numArg(args, 0, ctx);
  if (isFormulaError(base)) return base;
  const exponent = numArg(args, 1, ctx);
  if (isFormulaError(exponent)) return exponent;
  const result = Math.pow(base, exponent);
  return Number.isFinite(result) ? result : err("#NUM!");
}

function sign(args: FormulaNode[], ctx: EvalContext): Value {
  const value = numArg(args, 0, ctx);
  if (isFormulaError(value)) return value;
  return Math.sign(value);
}

// ---------------------------------------------------------------------------
// Logical functions
// ---------------------------------------------------------------------------

function ifFunc(args: FormulaNode[], ctx: EvalContext): Value {
  const conditionRaw = evalScalar(argAt(args, 0), ctx);
  if (isFormulaError(conditionRaw)) return conditionRaw;
  const condition = toBool(conditionRaw);
  if (isFormulaError(condition)) return condition;
  if (condition) {
    return args[1] !== undefined ? evalScalar(args[1], ctx) : true;
  }
  return args[2] !== undefined ? evalScalar(args[2], ctx) : false;
}

function ifError(args: FormulaNode[], ctx: EvalContext): Value {
  try {
    const result = evalScalar(argAt(args, 0), ctx);
    if (!isFormulaError(result)) return result;
  } catch {
    // Fall through to the fallback expression.
  }
  return args[1] !== undefined ? evalScalar(args[1], ctx) : 0;
}

function ifNa(args: FormulaNode[], ctx: EvalContext): Value {
  try {
    const result = evalScalar(argAt(args, 0), ctx);
    if (!(result instanceof FormulaError && result.code === "#N/A")) return result;
  } catch {
    // Fall through to the fallback expression.
  }
  return args[1] !== undefined ? evalScalar(args[1], ctx) : 0;
}

function andFunc(args: FormulaNode[], ctx: EvalContext): Value {
  let sawValue = false;
  for (const arg of args) {
    const result = evaluateNode(arg, ctx);
    if (isRangeValue(result)) {
      for (let r = result.startRow; r <= result.endRow; r++) {
        for (let c = result.startCol; c <= result.endCol; c++) {
          const value = getCellValue(result.sheet, r, c, ctx.state);
          if (isFormulaError(value)) return value;
          if (isBlankValue(value) || value === "") continue;
          const bool = toBool(value);
          if (isFormulaError(bool)) return bool;
          sawValue = true;
          if (!bool) return false;
        }
      }
    } else {
      if (isFormulaError(result)) return result;
      const bool = toBool(result);
      if (isFormulaError(bool)) return bool;
      sawValue = true;
      if (!bool) return false;
    }
  }
  return sawValue ? true : err("#VALUE!");
}

function orFunc(args: FormulaNode[], ctx: EvalContext): Value {
  let sawValue = false;
  for (const arg of args) {
    const result = evaluateNode(arg, ctx);
    if (isRangeValue(result)) {
      for (let r = result.startRow; r <= result.endRow; r++) {
        for (let c = result.startCol; c <= result.endCol; c++) {
          const value = getCellValue(result.sheet, r, c, ctx.state);
          if (isFormulaError(value)) return value;
          if (isBlankValue(value) || value === "") continue;
          const bool = toBool(value);
          if (isFormulaError(bool)) return bool;
          sawValue = true;
          if (bool) return true;
        }
      }
    } else {
      if (isFormulaError(result)) return result;
      const bool = toBool(result);
      if (isFormulaError(bool)) return bool;
      sawValue = true;
      if (bool) return true;
    }
  }
  return sawValue ? false : err("#VALUE!");
}

function notFunc(args: FormulaNode[], ctx: EvalContext): Value {
  const bool = toBool(evalScalar(argAt(args, 0), ctx));
  if (isFormulaError(bool)) return bool;
  return !bool;
}

// ---------------------------------------------------------------------------
// Text functions
// ---------------------------------------------------------------------------

function capitalizeProper(text: string): string {
  return text.replace(/\b\w/g, (ch) => ch.toUpperCase());
}

function substitute(args: FormulaNode[], ctx: EvalContext): Value {
  const text = textArg(args, 0, ctx);
  if (isFormulaError(text)) return text;
  const oldText = textArg(args, 1, ctx);
  if (isFormulaError(oldText)) return oldText;
  const newText = textArg(args, 2, ctx);
  if (isFormulaError(newText)) return newText;
  if (oldText === "") return text;
  if (args[3] === undefined) return text.split(oldText).join(newText);
  const instance = numArg(args, 3, ctx);
  if (isFormulaError(instance)) return instance;
  const target = Math.trunc(instance);
  if (target < 1) return err("#VALUE!");
  let count = 0;
  let index = 0;
  let result = "";
  while (index <= text.length) {
    const found = text.indexOf(oldText, index);
    if (found < 0) {
      result += text.slice(index);
      break;
    }
    count++;
    if (count === target) {
      result += text.slice(index, found) + newText + text.slice(found + oldText.length);
      break;
    }
    result += text.slice(index, found + oldText.length);
    index = found + oldText.length;
  }
  return result;
}

function replaceFunc(args: FormulaNode[], ctx: EvalContext): Value {
  const text = textArg(args, 0, ctx);
  if (isFormulaError(text)) return text;
  const start = numArg(args, 1, ctx);
  if (isFormulaError(start)) return start;
  const count = numArg(args, 2, ctx);
  if (isFormulaError(count)) return count;
  const newText = textArg(args, 3, ctx);
  if (isFormulaError(newText)) return newText;
  const startIndex = Math.trunc(start) - 1;
  if (startIndex < 0 || count < 0) return err("#VALUE!");
  const chars = Array.from(text);
  return chars.slice(0, startIndex).join("") + newText + chars.slice(startIndex + Math.trunc(count)).join("");
}

function findFunc(args: FormulaNode[], ctx: EvalContext, caseSensitive: boolean): Value {
  const needle = textArg(args, 0, ctx);
  if (isFormulaError(needle)) return needle;
  const haystack = textArg(args, 1, ctx);
  if (isFormulaError(haystack)) return haystack;
  const startRaw = numArg(args, 2, ctx, 1);
  if (isFormulaError(startRaw)) return startRaw;
  const start = Math.trunc(startRaw);
  if (start < 1) return err("#VALUE!");
  const hay = caseSensitive ? haystack : haystack.toLowerCase();
  const target = caseSensitive ? needle : needle.toLowerCase();
  const found = hay.indexOf(target, start - 1);
  return found < 0 ? err("#VALUE!") : found + 1;
}

function valueFunc(args: FormulaNode[], ctx: EvalContext): Value {
  const raw = evalScalar(argAt(args, 0), ctx);
  if (isFormulaError(raw)) return raw;
  if (typeof raw === "number") return raw;
  if (typeof raw === "boolean") return raw ? 1 : 0;
  if (raw === null || raw === undefined) return 0;
  let text = raw.trim();
  if (text === "") return err("#VALUE!");
  let negative = false;
  if (text.startsWith("(") && text.endsWith(")")) {
    negative = true;
    text = text.slice(1, -1).trim();
  }
  let percent = false;
  if (text.endsWith("%")) {
    percent = true;
    text = text.slice(0, -1).trim();
  }
  text = text.replace(/[¥$€£,，\s]/g, "");
  if (text === "" || Number.isNaN(Number(text))) return err("#VALUE!");
  let value = Number(text);
  if (percent) value /= 100;
  return negative ? -value : value;
}

function textFunc(args: FormulaNode[], ctx: EvalContext): Value {
  const value = evalScalar(argAt(args, 0), ctx);
  if (isFormulaError(value)) return value;
  const format = textArg(args, 1, ctx);
  if (isFormulaError(format)) return format;
  return formatExcelText(value, format, isDate1904(ctx));
}

function concatFunc(args: FormulaNode[], ctx: EvalContext): Value {
  let result = "";
  for (const arg of args) {
    const values = collectArgValues(arg, ctx, false);
    if (isFormulaError(values)) return values;
    for (const value of values) {
      const text = toText(value);
      if (isFormulaError(text)) return text;
      result += text;
    }
  }
  return result;
}

function textJoin(args: FormulaNode[], ctx: EvalContext): Value {
  const delimiter = textArg(args, 0, ctx);
  if (isFormulaError(delimiter)) return delimiter;
  const ignoreEmpty = boolArg(args, 1, ctx, false);
  if (isFormulaError(ignoreEmpty)) return ignoreEmpty;
  const items: string[] = [];
  for (let i = 2; i < args.length; i++) {
    const values = collectArgValues(args[i], ctx, false);
    if (isFormulaError(values)) return values;
    for (const value of values) {
      const text = toText(value);
      if (isFormulaError(text)) return text;
      if (ignoreEmpty && text === "") continue;
      items.push(text);
    }
  }
  return items.join(delimiter);
}

function leftFunc(args: FormulaNode[], ctx: EvalContext): Value {
  const text = textArg(args, 0, ctx);
  if (isFormulaError(text)) return text;
  const count = numArg(args, 1, ctx, 1);
  if (isFormulaError(count)) return count;
  if (count < 0) return err("#VALUE!");
  return Array.from(text).slice(0, Math.trunc(count)).join("");
}

function rightFunc(args: FormulaNode[], ctx: EvalContext): Value {
  const text = textArg(args, 0, ctx);
  if (isFormulaError(text)) return text;
  const count = numArg(args, 1, ctx, 1);
  if (isFormulaError(count)) return count;
  if (count < 0) return err("#VALUE!");
  const chars = Array.from(text);
  return chars.slice(Math.max(0, chars.length - Math.trunc(count))).join("");
}

function midFunc(args: FormulaNode[], ctx: EvalContext): Value {
  const text = textArg(args, 0, ctx);
  if (isFormulaError(text)) return text;
  const start = numArg(args, 1, ctx);
  if (isFormulaError(start)) return start;
  const count = numArg(args, 2, ctx);
  if (isFormulaError(count)) return count;
  if (start < 1 || count < 0) return err("#VALUE!");
  const chars = Array.from(text);
  return chars.slice(Math.trunc(start) - 1, Math.trunc(start) - 1 + Math.trunc(count)).join("");
}

function lenFunc(args: FormulaNode[], ctx: EvalContext): Value {
  const text = textArg(args, 0, ctx);
  if (isFormulaError(text)) return text;
  return Array.from(text).length;
}

function trimFunc(args: FormulaNode[], ctx: EvalContext): Value {
  const text = textArg(args, 0, ctx);
  if (isFormulaError(text)) return text;
  return text.trim().replace(/\s+/g, " ");
}

// ---------------------------------------------------------------------------
// Lookup functions
// ---------------------------------------------------------------------------

function vlookup(args: FormulaNode[], ctx: EvalContext): Value {
  const lookup = evalScalar(argAt(args, 0), ctx);
  if (isFormulaError(lookup)) return lookup;
  const table = evalRangeArg(argAt(args, 1), ctx);
  if (isFormulaError(table)) return table;
  const columnRaw = numArg(args, 2, ctx);
  if (isFormulaError(columnRaw)) return columnRaw;
  const column = Math.trunc(columnRaw);
  const width = table.endCol - table.startCol + 1;
  if (column < 1) return err("#VALUE!");
  if (column > width) return err("#REF!");
  const approximate = boolArg(args, 3, ctx, true);
  if (isFormulaError(approximate)) return approximate;

  let matchRow = -1;
  for (let r = table.startRow; r <= table.endRow; r++) {
    const key = getCellValue(table.sheet, r, table.startCol, ctx.state);
    if (isFormulaError(key)) return key;
    if (!approximate) {
      if (valuesEqual(key, lookup)) {
        matchRow = r;
        break;
      }
    } else {
      const cmp = compareValues(key, lookup);
      if (isFormulaError(cmp)) return cmp;
      if (cmp <= 0) matchRow = r;
      else break;
    }
  }
  if (matchRow < 0) return err("#N/A");
  return getCellValue(table.sheet, matchRow, table.startCol + column - 1, ctx.state);
}

function hlookup(args: FormulaNode[], ctx: EvalContext): Value {
  const lookup = evalScalar(argAt(args, 0), ctx);
  if (isFormulaError(lookup)) return lookup;
  const table = evalRangeArg(argAt(args, 1), ctx);
  if (isFormulaError(table)) return table;
  const rowRaw = numArg(args, 2, ctx);
  if (isFormulaError(rowRaw)) return rowRaw;
  const rowIndex = Math.trunc(rowRaw);
  const height = table.endRow - table.startRow + 1;
  if (rowIndex < 1) return err("#VALUE!");
  if (rowIndex > height) return err("#REF!");
  const approximate = boolArg(args, 3, ctx, true);
  if (isFormulaError(approximate)) return approximate;

  let matchCol = -1;
  for (let c = table.startCol; c <= table.endCol; c++) {
    const key = getCellValue(table.sheet, table.startRow, c, ctx.state);
    if (isFormulaError(key)) return key;
    if (!approximate) {
      if (valuesEqual(key, lookup)) {
        matchCol = c;
        break;
      }
    } else {
      const cmp = compareValues(key, lookup);
      if (isFormulaError(cmp)) return cmp;
      if (cmp <= 0) matchCol = c;
      else break;
    }
  }
  if (matchCol < 0) return err("#N/A");
  return getCellValue(table.sheet, table.startRow + rowIndex - 1, matchCol, ctx.state);
}

function matchFunc(args: FormulaNode[], ctx: EvalContext): Value {
  const lookup = evalScalar(argAt(args, 0), ctx);
  if (isFormulaError(lookup)) return lookup;
  const range = evalRangeArg(argAt(args, 1), ctx);
  if (isFormulaError(range)) return range;
  const matchTypeRaw = numArg(args, 2, ctx, 1);
  if (isFormulaError(matchTypeRaw)) return matchTypeRaw;
  const matchType = Math.trunc(matchTypeRaw);
  const rows = range.endRow - range.startRow + 1;
  const cols = range.endCol - range.startCol + 1;
  if (rows > 1 && cols > 1) return err("#N/A");

  const length = Math.max(rows, cols);
  const readAt = (index: number): Value =>
    rows > 1
      ? getCellValue(range.sheet, range.startRow + index, range.startCol, ctx.state)
      : getCellValue(range.sheet, range.startRow, range.startCol + index, ctx.state);

  if (matchType === 0) {
    for (let i = 0; i < length; i++) {
      const value = readAt(i);
      if (isFormulaError(value)) return value;
      if (valuesEqual(value, lookup)) return i + 1;
    }
    return err("#N/A");
  }

  let best = -1;
  for (let i = 0; i < length; i++) {
    const value = readAt(i);
    if (isFormulaError(value)) return value;
    if (isBlankValue(value) || value === "") continue;
    const cmp = compareValues(value, lookup);
    if (isFormulaError(cmp)) return cmp;
    if (matchType > 0) {
      if (cmp <= 0) best = i;
      else break;
    } else {
      if (cmp >= 0) best = i;
      else break;
    }
  }
  return best < 0 ? err("#N/A") : best + 1;
}

function indexFunc(args: FormulaNode[], ctx: EvalContext): Value {
  const range = evalRangeArg(argAt(args, 0), ctx);
  if (isFormulaError(range)) return range;
  const rowRaw = numArg(args, 1, ctx, 0);
  if (isFormulaError(rowRaw)) return rowRaw;
  const row = Math.trunc(rowRaw);
  const colRaw = numArg(args, 2, ctx, 0);
  if (isFormulaError(colRaw)) return colRaw;
  let col = Math.trunc(colRaw);
  if (row < 0 || col < 0) return err("#VALUE!");

  const height = range.endRow - range.startRow + 1;
  const width = range.endCol - range.startCol + 1;
  if (row > height || col > width) return err("#REF!");
  if (row === 0 && col === 0) return err("#VALUE!");
  if (row === 0) {
    // A whole column slice is not a scalar in Excel 365 dynamic arrays; return
    // the first value so legacy consumers still get a sensible result.
    return getCellValue(range.sheet, range.startRow, range.startCol + col - 1, ctx.state);
  }
  if (col === 0) {
    if (width === 1) col = 1;
    else return getCellValue(range.sheet, range.startRow + row - 1, range.startCol, ctx.state);
  }
  return getCellValue(range.sheet, range.startRow + row - 1, range.startCol + col - 1, ctx.state);
}

// ---------------------------------------------------------------------------
// Date functions
// ---------------------------------------------------------------------------

function yearFunc(args: FormulaNode[], ctx: EvalContext): Value {
  const parts = valueToDateParts(evalScalar(argAt(args, 0), ctx), isDate1904(ctx));
  return isFormulaError(parts) ? parts : parts.year;
}

function monthFunc(args: FormulaNode[], ctx: EvalContext): Value {
  const parts = valueToDateParts(evalScalar(argAt(args, 0), ctx), isDate1904(ctx));
  return isFormulaError(parts) ? parts : parts.month;
}

function dayFunc(args: FormulaNode[], ctx: EvalContext): Value {
  const parts = valueToDateParts(evalScalar(argAt(args, 0), ctx), isDate1904(ctx));
  return isFormulaError(parts) ? parts : parts.day;
}

function hourFunc(args: FormulaNode[], ctx: EvalContext): Value {
  const parts = valueToDateParts(evalScalar(argAt(args, 0), ctx), isDate1904(ctx));
  return isFormulaError(parts) ? parts : parts.hour;
}

function minuteFunc(args: FormulaNode[], ctx: EvalContext): Value {
  const parts = valueToDateParts(evalScalar(argAt(args, 0), ctx), isDate1904(ctx));
  return isFormulaError(parts) ? parts : parts.minute;
}

function secondFunc(args: FormulaNode[], ctx: EvalContext): Value {
  const parts = valueToDateParts(evalScalar(argAt(args, 0), ctx), isDate1904(ctx));
  return isFormulaError(parts) ? parts : parts.second;
}

function dateFunc(args: FormulaNode[], ctx: EvalContext): Value {
  const year = numArg(args, 0, ctx);
  if (isFormulaError(year)) return year;
  const month = numArg(args, 1, ctx);
  if (isFormulaError(month)) return month;
  const day = numArg(args, 2, ctx);
  if (isFormulaError(day)) return day;
  let y = Math.trunc(year);
  if (y >= 0 && y < 1900) y += 1900;
  return dateToSerial(y, Math.trunc(month), Math.trunc(day), 0, isDate1904(ctx));
}

function dateValueFunc(args: FormulaNode[], ctx: EvalContext): Value {
  const raw = evalScalar(argAt(args, 0), ctx);
  const parts = valueToDateParts(raw, isDate1904(ctx));
  if (isFormulaError(parts)) return parts;
  return dateToSerial(parts.year, parts.month, parts.day, 0, isDate1904(ctx));
}

function daysFunc(args: FormulaNode[], ctx: EvalContext): Value {
  const end = numArg(args, 0, ctx);
  if (isFormulaError(end)) return end;
  const start = numArg(args, 1, ctx);
  if (isFormulaError(start)) return start;
  return Math.trunc(end) - Math.trunc(start);
}

function todayFunc(_args: FormulaNode[], ctx: EvalContext): Value {
  const now = new Date();
  return dateToSerial(now.getFullYear(), now.getMonth() + 1, now.getDate(), 0, isDate1904(ctx));
}

function nowFunc(_args: FormulaNode[], ctx: EvalContext): Value {
  const now = new Date();
  const fraction =
    (now.getHours() * 3600 + now.getMinutes() * 60 + now.getSeconds()) / 86400;
  return dateToSerial(now.getFullYear(), now.getMonth() + 1, now.getDate(), fraction, isDate1904(ctx));
}

// ---------------------------------------------------------------------------
// Function registration
// ---------------------------------------------------------------------------

function registerFunction(name: string, fn: FormulaFunction): void {
  FUNCTIONS.set(name.toUpperCase(), fn);
}

registerFunction("SUM", sum);
registerFunction("AVERAGE", average);
registerFunction("COUNT", count);
registerFunction("COUNTA", counta);
registerFunction("MIN", (args, ctx) => matchNumbers(args, ctx, false));
registerFunction("MAX", (args, ctx) => matchNumbers(args, ctx, true));
registerFunction("PRODUCT", product);
registerFunction("ROUND", round);
registerFunction("ROUNDUP", roundUp);
registerFunction("ROUNDDOWN", roundDown);
registerFunction("TRUNC", trunc);
registerFunction("INT", intFunc);
registerFunction("MOD", modFunc);
registerFunction("SQRT", sqrt);
registerFunction("ABS", abs);
registerFunction("POWER", power);
registerFunction("SIGN", sign);

registerFunction("COUNTIF", countIf);
registerFunction("COUNTIFS", countIfs);
registerFunction("SUMIF", sumIf);
registerFunction("SUMIFS", sumIfs);
registerFunction("AVERAGEIF", averageIf);
registerFunction("AVERAGEIFS", averageIfs);

registerFunction("IF", ifFunc);
registerFunction("IFERROR", ifError);
registerFunction("IFNA", ifNa);
registerFunction("AND", andFunc);
registerFunction("OR", orFunc);
registerFunction("NOT", notFunc);

registerFunction("CONCAT", concatFunc);
registerFunction("CONCATENATE", concatFunc);
registerFunction("TEXTJOIN", textJoin);
registerFunction("LEFT", leftFunc);
registerFunction("RIGHT", rightFunc);
registerFunction("MID", midFunc);
registerFunction("LEN", lenFunc);
registerFunction("TRIM", trimFunc);
registerFunction("UPPER", (args, ctx) => {
  const text = textArg(args, 0, ctx);
  return isFormulaError(text) ? text : text.toUpperCase();
});
registerFunction("LOWER", (args, ctx) => {
  const text = textArg(args, 0, ctx);
  return isFormulaError(text) ? text : text.toLowerCase();
});
registerFunction("PROPER", (args, ctx) => {
  const text = textArg(args, 0, ctx);
  return isFormulaError(text) ? text : capitalizeProper(text);
});
registerFunction("SUBSTITUTE", substitute);
registerFunction("REPLACE", replaceFunc);
registerFunction("FIND", (args, ctx) => findFunc(args, ctx, true));
registerFunction("SEARCH", (args, ctx) => findFunc(args, ctx, false));
registerFunction("EXACT", (args, ctx) => {
  const left = textArg(args, 0, ctx);
  if (isFormulaError(left)) return left;
  const right = textArg(args, 1, ctx);
  if (isFormulaError(right)) return right;
  return left === right;
});
registerFunction("REPT", (args, ctx) => {
  const text = textArg(args, 0, ctx);
  if (isFormulaError(text)) return text;
  const times = numArg(args, 1, ctx);
  if (isFormulaError(times)) return times;
  if (times < 0) return err("#VALUE!");
  return text.repeat(Math.trunc(times));
});
registerFunction("VALUE", valueFunc);
registerFunction("TEXT", textFunc);

registerFunction("VLOOKUP", vlookup);
registerFunction("HLOOKUP", hlookup);
registerFunction("MATCH", matchFunc);
registerFunction("INDEX", indexFunc);

registerFunction("YEAR", yearFunc);
registerFunction("MONTH", monthFunc);
registerFunction("DAY", dayFunc);
registerFunction("HOUR", hourFunc);
registerFunction("MINUTE", minuteFunc);
registerFunction("SECOND", secondFunc);
registerFunction("DATE", dateFunc);
registerFunction("DATEVALUE", dateValueFunc);
registerFunction("DAYS", daysFunc);
registerFunction("TODAY", todayFunc);
registerFunction("NOW", nowFunc);

function evaluateFunction(name: string, args: FormulaNode[], ctx: EvalContext): Value {
  const fn = FUNCTIONS.get(name.toUpperCase());
  if (!fn) {
    ctx.unsupported = true;
    return err("#NAME?");
  }
  try {
    const result = fn(args, ctx);
    if (result instanceof FormulaError) return result;
    return result;
  } catch (error) {
    return error instanceof FormulaError ? error : err("#VALUE!");
  }
}

// ---------------------------------------------------------------------------
// Public evaluation API
// ---------------------------------------------------------------------------

function evaluateFormulaCells(sheets: SheetData[], workbook: WorkbookData | undefined, stateSheet: SheetData): void {
  const state = createState(workbook, stateSheet);
  for (const sheet of sheets) {
    for (const key in sheet.cells) {
      const cell = sheet.cells[key];
      if (!cell || !cell.formula || !cell.formula.startsWith("=")) continue;
      const parts = key.split(",");
      const row = Number(parts[0]);
      const col = Number(parts[1]);
      if (!Number.isFinite(row) || !Number.isFinite(col)) continue;
      getCellValue(sheet, row, col, state);
    }
  }
}

/** Recalculate every formula cell of a sheet, resolving cross-sheet refs in `workbook`. */
export function evaluateSheetWithWorkbook(sheet: SheetData, workbook?: WorkbookData): void {
  evaluateFormulaCells([sheet], workbook, sheet);
}

/** Recalculate the whole workbook so cached values/formatted text are consistent. */
export function evaluateWorkbookFormulas(workbook: WorkbookData): void {
  const firstSheet = workbook.sheets[0];
  if (!firstSheet) return;
  evaluateFormulaCells(workbook.sheets, workbook, firstSheet);
}

/** Evaluate a single formula cell key (`"row,col"`) in workbook context. */
export function evaluateCellKey(sheet: SheetData, key: string, workbook?: WorkbookData): CellValue {
  const parts = key.split(",");
  const row = Number(parts[0]);
  const col = Number(parts[1]);
  if (!Number.isFinite(row) || !Number.isFinite(col)) return "#REF!";
  const state = createState(workbook, sheet);
  const value = getCellValue(sheet, row, col, state);
  if (value instanceof FormulaError) return value.code;
  return value;
}

/** Evaluate an expression (with or without leading `=`) in sheet context. */
export function evaluateFormulaExpression(expr: string, sheet: SheetData, workbook?: WorkbookData): CellValue {
  try {
    const ast = parseFormula(expr);
    const state = createState(workbook, sheet);
    const value = scalarize(evaluateNode(ast, { state, sheet }), state);
    if (value instanceof FormulaError) return value.code;
    if (value === undefined || value === null) return 0;
    return value;
  } catch (error) {
    return error instanceof FormulaError ? error.code : "#ERROR!";
  }
}
