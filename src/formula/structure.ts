import { needsPaneMigration } from "../core/sheet-delete";
import {
  a1ToCoord,
  coordToA1,
  cellKey,
  parseCellKey,
} from "../../vendor/office-suite/src/domain/spreadsheet/models/coordinates";
import type {
  WorkbookData,
  SheetData,
  MergeRange,
} from "../../vendor/office-suite/src/domain/spreadsheet/models/workbook";
import { references, address, rectangle } from "./ooxml";
import { quoted } from "./compat";
import { t } from "../i18n";

export interface Shift {
  id: string;
  axis: "row" | "col" | "sheet";
  at: number;
  delta: 1 | -1;
}
const shift = (n: number, op: Shift) => (n < op.at ? n : n === op.at && op.delta < 0 ? -1 : n + op.delta);
function span(first: number, last: number, op: Shift) {
  const lo = Math.min(first, last),
    hi = Math.max(first, last);
  if (lo === hi && shift(lo, op) < 0) return;
  const a = lo === op.at && op.delta < 0 ? lo : shift(lo, op),
    b = hi === op.at && op.delta < 0 ? hi - 1 : shift(hi, op);
  return first <= last ? [a, b] : [b, a];
}
function moveRange(range: MergeRange, op: Shift) {
  const from = op.axis === "row" ? "startRow" : "startCol",
    to = op.axis === "row" ? "endRow" : "endCol";
  const moved = span(range[from], range[to], op);
  if (!moved) return [];
  return [{ ...range, [from]: moved[0], [to]: moved[1] }];
}
function migrate(text: string, target: string, local: boolean, op: Shift) {
  return text.replace(references, (full: string, prefix: string, first: string, last?: string) => {
    if (!first) return full;
    if (
      prefix
        ? prefix.slice(0, -1).replace(/^'|'$/g, "").replace(/''/g, "'").toLowerCase() !== target.toLowerCase()
        : !local
    )
      return full;
    if (op.axis === "sheet") return "#REF!";
    const a = a1ToCoord(first.replace(/\$/g, ""))!,
      b = last ? a1ToCoord(last.replace(/\$/g, ""))! : { ...a };
    const moved = span(a[op.axis], b[op.axis], op);
    if (!moved) return "#REF!";
    if (moved[0] === a[op.axis] && moved[1] === b[op.axis]) return full;
    [a[op.axis], b[op.axis]] = moved;
    return (prefix ?? "") + address(first, a.row, a.col) + (last ? ":" + address(last, b.row, b.col) : "");
  });
}
function unsafe(text: string) {
  const code = text.replace(quoted, (x) =>
    x.startsWith('"') ? "" : x.includes(":") || x.includes("[") ? "[" : "Sheet",
  );
  return /\[|\]|\b(?:INDIRECT|OFFSET)\s*\(|[\w.]+:[\w.]+!|(?:^|[^\w])\$?[A-Z]+:\$?[A-Z]+\b|\b\d+:\d+\b|#REF!/i.test(
    code,
  );
}
export function obstruction(book: WorkbookData, op: Shift, docs: Document[], files: string[]) {
  const sheet = book.sheets.find((s) => s.id === op.id)!;
  const range = sheet.arrays?.find((ref) => {
    const a = rectangle(ref)!;
    return op.axis === "sheet" || op.at <= (op.axis === "row" ? a.endRow : a.endCol);
  });
  if (range) return t("hfLocked", `${sheet.name}!${range}`);
  const where =
    sheet.name +
    (op.axis === "sheet" ? "" : `!${op.axis === "row" ? op.at + 1 : coordToA1(0, op.at).slice(0, -1)}`);
  const block = (what: string) => t("hfBlock", where, what);
  const object = files.find((name) =>
    /^xl\/(charts|pivot|tables|drawings|comments|externalLinks|calcChain|worksheets\/_rels|slicers|threadedComments)/i.test(
      name,
    ),
  );
  if (object) return block(object);
  for (const [i, doc] of docs.entries()) {
    const local = op.id === `sheet_${i + 1}`;
    if (needsPaneMigration(doc, local, op.axis)) return block("pane");
    for (const tag of [
      "extLst",
      "sheetProtection",
      "customSheetViews",
      "protectedRanges",
      "ignoredErrors",
      "rowBreaks",
      "colBreaks",
      "sortState",
      "hyperlinks",
    ]) {
      if ((local || op.axis === "sheet") && doc.getElementsByTagName(tag).length) return block(tag);
    }
    for (const tag of ["conditionalFormatting", "dataValidation", "autoFilter"])
      for (const node of Array.from(doc.getElementsByTagName(tag))) {
        const refs = node.getAttribute(tag === "autoFilter" ? "ref" : "sqref")?.split(/\s+/) ?? [];
        if (local && op.axis !== "sheet") {
          if (
            !refs.length ||
            refs.some((ref) => !rectangle(ref) || migrate(ref, "", true, op).includes("#REF!"))
          )
            return block(tag);
          if (tag === "autoFilter") {
            const area = rectangle(refs[0])!;
            if (
              (op.axis === "row" && op.delta < 0 && op.at === area.startRow) ||
              (op.axis === "col" && op.at <= area.endCol && node.getElementsByTagName("filterColumn").length)
            )
              return block(tag);
          }
        }
        for (const label of ["formula", "formula1", "formula2"])
          for (const f of Array.from(node.getElementsByTagName(label))) {
            const text = f.textContent;
            if (unsafe(text) || migrate(text, sheet.name, local, op) !== text)
              return block(`${tag} ${refs.join(" ")}`);
          }
      }
  }
  for (const n of book.definedNames ?? []) {
    if (
      unsafe(n.expression) ||
      (n.unsupported && !/^_xlnm\./i.test(n.name)) ||
      (n.localSheetId === undefined && !n.expression.includes("!") && /\$?[A-Z]+\$?\d+/i.test(n.expression))
    )
      return block(n.name);
  }
  for (const s of book.sheets)
    for (const key in s.cells) {
      const c = s.cells[key],
        point = parseCellKey(key);
      if (
        s === sheet &&
        op.axis !== "sheet" &&
        op.delta > 0 &&
        point[op.axis] >= (op.axis === "row" ? 1048575 : 16383)
      )
        return block(t("hfBounds"));
      if (
        c.formula &&
        (unsafe(c.formula) ||
          (c.cached && !c.array) ||
          (c.array && migrate(c.formula, sheet.name, s === sheet, op) !== c.formula))
      )
        return block(`${s.name}!${coordToA1(point.row, point.col)}`);
    }
  if (
    op.axis !== "sheet" &&
    op.delta < 0 &&
    sheet.merges?.some((m) => op.at === (op.axis === "row" ? m.startRow : m.startCol))
  )
    return block("mergeCells");
}
export function moveGrid(sheet: SheetData, op: Shift) {
  if (op.axis === "sheet") return;
  const cells: SheetData["cells"] = {};
  for (const key in sheet.cells) {
    const point = parseCellKey(key);
    point[op.axis] = shift(point[op.axis], op);
    if (point[op.axis] >= 0) cells[cellKey(point.row, point.col)] = sheet.cells[key];
  }
  sheet.cells = cells;
  const sizes = op.axis === "row" ? "rowHeights" : "colWidths",
    count = op.axis === "row" ? "rowCount" : "colCount";
  const next: Record<number, number> = {};
  for (const [k, v] of Object.entries(sheet[sizes])) {
    const n = shift(+k, op);
    if (n >= 0) next[n] = v;
  }
  sheet[sizes] = next;
  sheet[count] = Math.max(1, Math.min(op.axis === "row" ? 1048576 : 16384, sheet[count] + op.delta));
  sheet.merges = sheet.merges
    ?.flatMap((m) => moveRange(m, op))
    .filter((m) => m.startRow !== m.endRow || m.startCol !== m.endCol);
}
export function restructure(book: WorkbookData, op: Shift) {
  const index = book.sheets.findIndex((s) => s.id === op.id),
    sheet = book.sheets[index];
  if (op.axis === "sheet") {
    book.sheets.splice(index, 1);
    book.activeSheetIndex = Math.min(index, book.sheets.length - 1);
    book.definedNames = book.definedNames?.filter((n) => n.localSheetId !== index);
  } else moveGrid(sheet, op);
  for (const s of book.sheets)
    for (const cell of Object.values(s.cells))
      if (cell.formula) {
        const next = migrate(cell.formula, sheet.name, s === sheet, op);
        if (next !== cell.formula) {
          delete cell.shared;
          cell.formula = next;
          delete cell.excelCache;
        }
        if (s === sheet) delete cell.shared;
      }
  for (const n of book.definedNames ?? []) {
    const next = migrate(n.expression, sheet.name, n.localSheetId === index, op);
    if (next !== n.expression) {
      n.expression = next;
      n.expressionChanged = n.migrated = true;
    }
    if (op.axis === "sheet" && n.localSheetId !== undefined && n.localSheetId > index) {
      n.localSheetId--;
      n.migrated = true;
    }
  }
  (book.shifts ??= []).push(op);
}
// Replay accepted operations against the original DOM, including empty hidden rows and rich strings.
export function shiftSource(doc: Document, op: Shift) {
  if (op.axis === "sheet") return;
  for (const tag of ["conditionalFormatting", "dataValidation", "autoFilter"])
    for (const el of Array.from(doc.getElementsByTagName(tag))) {
      const attr = tag === "autoFilter" ? "ref" : "sqref";
      el.setAttribute(attr, migrate(el.getAttribute(attr) ?? "", "", true, op));
    }
  for (const tag of ["row", "c", "col", "selection", "sheetView"])
    for (const el of Array.from(doc.getElementsByTagName(tag))) {
      if (tag === "c") {
        const point = a1ToCoord(el.getAttribute("r") ?? "");
        if (!point) continue;
        point[op.axis] = shift(point[op.axis], op);
        if (point[op.axis] < 0) el.parentNode?.removeChild(el);
        else el.setAttribute("r", coordToA1(point.row, point.col));
      } else if (tag === "row") {
        el.removeAttribute("spans");
        if (op.axis !== "row") continue;
        const n = shift(Number(el.getAttribute("r")) - 1, op);
        if (n < 0) el.parentNode?.removeChild(el);
        else el.setAttribute("r", String(n + 1));
      } else if (tag === "col" && op.axis === "col") {
        const moved = span(Number(el.getAttribute("min")) - 1, Number(el.getAttribute("max")) - 1, op);
        if (!moved) el.parentNode?.removeChild(el);
        else {
          el.setAttribute("min", String(moved[0] + 1));
          el.setAttribute("max", String(moved[1] + 1));
        }
      } else
        for (const attr of ["activeCell", "sqref", "topLeftCell"])
          if (el.hasAttribute(attr))
            el.setAttribute(attr, migrate(el.getAttribute(attr)!, "", true, op).replace(/#REF!/g, "A1"));
    }
}
