import type {
  WorkbookData,
  SheetData,
  DefinedName,
} from "../../vendor/office-suite/src/domain/spreadsheet/models/workbook";
import {
  coordToA1,
  a1ToCoord,
  cellKey,
} from "../../vendor/office-suite/src/domain/spreadsheet/models/coordinates";

export function readNames(doc: Document): DefinedName[] {
  return Array.from(doc.getElementsByTagNameNS("*", "definedName"), (el, source) => ({
    name: el.getAttribute("name") ?? "",
    expression: el.textContent ?? "",
    source,
    hidden: /^(1|true)$/i.test(el.getAttribute("hidden") ?? ""),
    ...(el.hasAttribute("localSheetId")
      ? { localSheetId: Number(el.getAttribute("localSheetId") || -1) }
      : {}),
  }));
}
export function rectangle(ref: string) {
  const [first, last = first, ...extra] = ref.replace(/\$/g, "").split(":");
  const a = a1ToCoord(first),
    b = a1ToCoord(last);
  if (
    extra.length ||
    !a ||
    !b ||
    a.row < 0 ||
    a.row > b.row ||
    a.col > b.col ||
    b.row >= 1048576 ||
    b.col >= 16384
  )
    return;
  return { startRow: a.row, startCol: a.col, endRow: b.row, endCol: b.col };
}
export function locked(sheet: SheetData, r: number, c: number, r2 = r, c2 = c) {
  return sheet.arrays?.find((ref) => {
    const a = rectangle(ref)!;
    return (
      a.startRow <= Math.max(r, r2) &&
      a.endRow >= Math.min(r, r2) &&
      a.startCol <= Math.max(c, c2) &&
      a.endCol >= Math.min(c, c2)
    );
  });
}
export const references =
  /"(?:[^"]|"")*"|\[[^\]]*\]|(?<![\p{L}\d_.])((?:'(?:[^']|'')+'|[\p{L}\d_.]+)!)?(\$?[a-z]{1,3}\$?\d+)(?::(\$?[a-z]{1,3}\$?\d+))?(?![\p{L}\d_.!(])/giu;
export function address(token: string, row: number, col: number) {
  if (row < 0 || col < 0 || row >= 1048576 || col >= 16384) return "#REF!";
  return (
    (token.startsWith("$") ? "$" : "") +
    coordToA1(row, col).replace(/\d+$/, (n) => (/\$\d/.test(token) ? "$" : "") + n)
  );
}
export function translated(expr: string, dr: number, dc: number) {
  const move = (token: string) => {
    const a = a1ToCoord(token.replace(/\$/g, ""))!;
    if (a.col >= 16384 || a.row >= 1048576) return token;
    return address(token, a.row + (/\$\d/.test(token) ? 0 : dr), a.col + (token.startsWith("$") ? 0 : dc));
  };
  // Whole-row/column ranges follow the same mixed-reference rules as A1.
  const shifted = expr.replace(
    /"(?:[^"]|"")*"|'(?:[^']|'')*'|\[[^\]]*\]|(?<![\w.])(\$?[a-z]{1,3}:\$?[a-z]{1,3}|\$?\d+:\$?\d+)(?![\w.!])/gi,
    (all: string, pair: string) => {
      if (!pair) return all;
      return pair
        .split(":")
        .map((part) => {
          if (part.startsWith("$")) return part;
          if (/^\d+$/.test(part))
            return +part + dr > 0 && +part + dr <= 1048576 ? String(+part + dr) : "#REF!";
          const col = a1ToCoord(part + "1")!.col + dc;
          return col < 0 || col >= 16384 ? "#REF!" : coordToA1(0, col).slice(0, -1);
        })
        .join(":");
    },
  );
  return shifted.replace(references, (all: string, prefix: string, start: string, end: string) =>
    start ? (prefix ?? "") + move(start) + (end ? ":" + move(end) : "") : all,
  );
}
export function expandGroups(doc: Document, sheet: SheetData, reasons: string[]) {
  const groups = new Map<string, Element[]>();
  for (const f of Array.from(doc.getElementsByTagName("f"))) {
    const kind = f.getAttribute("t"),
      ref = f.getAttribute("ref") ?? "";
    const cell = f.parentNode as Element,
      loc = cell.getAttribute("r") ?? "",
      a = a1ToCoord(loc);
    if (!a || !sheet.cells[cellKey(a.row, a.col)]) {
      if (kind === "shared" || kind === "array")
        reasons.push(`${sheet.name} (${kind} / 公式地址异常 ${loc})`);
      continue;
    }
    if (kind === "shared") {
      const si = f.getAttribute("si") ?? "";
      const members = groups.get(si) ?? [];
      members.push(f);
      groups.set(si, members);
    } else if (kind === "array") {
      const range = rectangle(ref);
      if (!range || range.startRow !== a.row || range.startCol !== a.col || !f.textContent)
        reasons.push(`${sheet.name}!${loc} (array / 数组范围异常)`);
      else {
        (sheet.arrays ??= []).push(ref);
        sheet.cells[cellKey(a.row, a.col)].array = ref;
      }
    }
  }
  for (const [si, members] of groups) {
    const masters = members.filter((f) => f.textContent?.trim());
    const master = masters[0],
      range = rectangle(master?.getAttribute("ref") ?? "");
    const bad = () => reasons.push(`${sheet.name} (shared / 共享公式异常 ${si})`);
    if (
      !/^\d+$/.test(si) ||
      masters.length !== 1 ||
      !range ||
      members.length !== (range.endRow - range.startRow + 1) * (range.endCol - range.startCol + 1)
    ) {
      bad();
      continue;
    }
    const origin = a1ToCoord((master.parentNode as Element).getAttribute("r") ?? "")!;
    const seen = new Set<string>();
    for (const f of members) {
      const parent = f.parentNode as Element,
        coord = a1ToCoord(parent.getAttribute("r") ?? "")!;
      const { row, col } = coord,
        k = cellKey(row, col),
        cell = sheet.cells[k];
      const rowAttr = (parent.parentNode as Element).getAttribute("r");
      if (
        !cell ||
        seen.has(k) ||
        row < range.startRow ||
        col < range.startCol ||
        row > range.endRow ||
        col > range.endCol ||
        (rowAttr && +rowAttr !== row + 1)
      ) {
        bad();
        break;
      }
      seen.add(k);
      cell.shared = si;
      cell.formula = translated("=" + master.textContent.trim(), row - origin.row, col - origin.col);
      if (
        cell.value != null &&
        (parent.getElementsByTagName("v")[0]?.textContent || parent.getAttribute("t") === "str")
      )
        cell.excelCache = {
          formula: cell.formula,
          value: cell.value,
          error: parent.getAttribute("t") === "e",
        };
    }
  }
}
// Detach only groups whose formula membership changed. Cache-only updates keep the shared nodes.
export function materialize(sheet: SheetData, base?: SheetData) {
  if (!base) return;
  const changed = new Set<string>();
  for (const k in base.cells) {
    const orig = base.cells[k];
    if (orig.shared && (orig.formula !== sheet.cells[k]?.formula || orig.shared !== sheet.cells[k]?.shared))
      changed.add(orig.shared);
  }
  // A history delta restored after materialization may carry a stale group id.
  // Never resurrect a shared master without all of its original followers.
  for (const k in sheet.cells) {
    const current = sheet.cells[k];
    if (current.shared && current.shared !== base.cells[k]?.shared) changed.add(current.shared);
  }
  if (changed.size)
    for (const c of Object.values(sheet.cells)) if (c.shared && changed.has(c.shared)) delete c.shared;
}
const namesXml = /<(?:\w+:)?definedNames\b[^>]*>[\s\S]*?<\/(?:\w+:)?definedNames>/;
export function workbookXml(original: string, xml: string, book: WorkbookData) {
  const raw = original.match(namesXml)?.[0];
  if (!raw) return xml;
  const defs = book.definedNames ?? [];
  let index = 0;
  const patched = raw.replace(
    /<((?:\w+:)?definedName)\b([^>]*?)(?:\/>|>([\s\S]*?)<\/\1>)/g,
    (full: string, tag: string, attrs: string, body: string) => {
      const source = index++;
      const n = defs.find((n) => n.source === source);
      if (!n) return "";
      if (!n.migrated) return full;
      const a = attrs.replace(/localSheetId=(['"])\d+\1/, `localSheetId="${n.localSheetId}"`);
      return `<${tag}${a}>${n.expressionChanged ? n.expression.replace(/&/g, "&amp;").replace(/</g, "&lt;") : body}</${tag}>`;
    },
  );
  return xml.replace(namesXml, () => patched);
}
const cellXml = /<c\b[^>]*?(?:\/>|>[\s\S]*?<\/c>)/g;
const formulaXml = /<f\b[^>]*?(?:\/>|>[\s\S]*?<\/f>)/;
export function preserveXml(raw: string, xml: string, sheet: SheetData, base: SheetData) {
  const source = new Map<string, string>();
  const key = (text: string) => {
    const a = a1ToCoord(text.match(/\br=["']([A-Z]+\d+)["']/)?.[1] ?? "");
    return a ? cellKey(a.row, a.col) : "";
  };
  for (const m of raw.matchAll(cellXml)) if (formulaXml.test(m[0])) source.set(key(m[0]), m[0]);
  if (!source.size) return xml;
  return xml.replace(cellXml, (full) => {
    const k = key(full),
      old = source.get(k),
      cell = sheet.cells[k],
      origin = base.cells[k];
    if (!old || !cell?.formula || cell.formula !== origin?.formula || cell.shared !== origin.shared)
      return full;
    if (
      cell.value === origin.value &&
      !!cell.error === !!origin.error &&
      JSON.stringify(cell.style) === JSON.stringify(origin.style)
    )
      return old;
    return full.replace(formulaXml, () => old.match(formulaXml)![0]);
  });
}
