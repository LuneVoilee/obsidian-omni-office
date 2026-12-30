import { WorkbookData, SheetData, CsvSourceRow } from "../models/workbook";
import { CellData } from "../models/cell";
import { cellKey } from "../models/coordinates";

/**
 * Parse a CSV field as a number only when it is lossless to do so:
 *  - leading zeros / a leading `+` / surrounding whitespace look like
 *    identifiers, so they stay strings;
 *  - more than 15 significant digits (or integers beyond 2^53) would lose
 *    precision in IEEE-754, so they stay strings as well.
 */
export function parseNumericCell(raw: string): number | null {
  const text = raw.trim();
  if (!text || text !== raw) return null;
  if (/^[+-]?0\d/.test(text)) return null;
  if (/^\+/.test(text)) return null;
  if (!/^-?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$/.test(text)) return null;

  const mantissa = text.replace(/^[+-]/, "").split(/[eE]/)[0];
  const digits = mantissa.replace(".", "").replace(/^0+/, "");
  if (digits.length > 15) return null;

  const num = Number(text);
  if (!Number.isFinite(num)) return null;
  if (!/[.eE]/.test(text) && !Number.isSafeInteger(num)) return null;
  return num;
}

/** Count delimiter candidates outside quoted fields in the first record. */
function detectDelimiter(text: string): string {
  const counts: Record<string, number> = { ",": 0, "\t": 0, ";": 0 };
  let inQuotes = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (inQuotes) {
      if (ch === '"') {
        if (text[i + 1] === '"') i++;
        else inQuotes = false;
      }
      continue;
    }
    if (ch === '"') {
      inQuotes = true;
    } else if (ch === "," || ch === "\t" || ch === ";") {
      counts[ch]++;
    } else if (ch === "\r" || ch === "\n") {
      break;
    }
  }
  if (counts["\t"] > counts[","] && counts["\t"] > counts[";"]) return "\t";
  if (counts[";"] > counts[","] && counts[";"] > counts["\t"]) return ";";
  return ",";
}

export class CsvService {
  parseRows(text: string, delimiter: string, clipboard = false): CsvSourceRow[] {
    const sourceRows: CsvSourceRow[] = [];
    let currentFields: CsvSourceRow["fields"] = [];
    let currentRaw = "";
    let currentDecoded = "";
    let inQuotes = false;
    let rowStarted = false;
    let i = 0;

    const pushField = (): void => {
      currentFields.push({ source: currentRaw, decoded: currentDecoded });
      currentRaw = "";
      currentDecoded = "";
    };
    const pushRow = (end: string): void => {
      pushField();
      sourceRows.push({ fields: currentFields, end });
      currentFields = [];
      rowStarted = false;
    };

    while (i < text.length) {
      const char = text[i];
      const nextChar = text[i + 1];

      if (inQuotes) {
        currentRaw += char;
        if (char === '"') {
          if (nextChar === '"') {
            // Escaped quote
            currentDecoded += '"';
            currentRaw += nextChar;
            i += 2;
            continue;
          } else {
            // End quote
            inQuotes = false;
            i++;
            continue;
          }
        } else {
          currentDecoded += char;
          i++;
          continue;
        }
      } else {
        if (char === '"' && (!clipboard || currentRaw === "")) {
          inQuotes = true;
          rowStarted = true;
          currentRaw += char;
          i++;
          continue;
        } else if (char === delimiter) {
          rowStarted = true;
          pushField();
          i++;
          continue;
        } else if (char === "\r" && nextChar === "\n") {
          pushRow("\r\n");
          i += 2;
          continue;
        } else if (char === "\n" || char === "\r") {
          pushRow(char);
          i++;
          continue;
        } else {
          rowStarted = true;
          currentRaw += char;
          currentDecoded += char;
          i++;
          continue;
        }
      }
    }

    if (clipboard || rowStarted || currentFields.length > 0 || currentRaw.length > 0 || currentDecoded.length > 0) {
      pushRow("");
    }

    return sourceRows;
  }

  parse(text: string, delimiter?: string): WorkbookData {
    if (!delimiter) delimiter = detectDelimiter(text);
    const sourceRows = this.parseRows(text, delimiter);
    const firstRowEnd = sourceRows.find((r) => r.end)?.end;
    const eol = firstRowEnd || "\n";
    const trailingNewline = sourceRows.length > 0 && sourceRows[sourceRows.length - 1].end !== "";

    let maxCols = 10;
    for (const row of sourceRows) maxCols = Math.max(maxCols, row.fields.length);
    const maxRows = Math.max(25, sourceRows.length + 5);

    const sheetCells: SheetData["cells"] = {};
    for (let r = 0; r < sourceRows.length; r++) {
      const fields = sourceRows[r].fields;
      for (let c = 0; c < fields.length; c++) {
        const decoded = fields[c].decoded;
        if (decoded !== "") {
          const numeric = parseNumericCell(decoded);
          sheetCells[cellKey(r, c)] = numeric !== null
            ? { value: numeric, formatted: decoded, raw: decoded, rawSource: fields[c].source }
            : { value: decoded, formatted: decoded, raw: decoded, rawSource: fields[c].source };
        }
      }
    }

    const sheet: SheetData = {
      id: "sheet1",
      name: "Sheet1",
      cells: sheetCells,
      rowCount: maxRows,
      colCount: maxCols,
      colWidths: {},
      rowHeights: {},
    };

    return {
      sheets: [sheet],
      activeSheetIndex: 0,
      csvDelimiter: delimiter,
      csvEol: eol,
      csvTrailingNewline: trailingNewline,
      csvSource: sourceRows,
    };
  }

  /** CSV/TSV can only ever hold a single sheet; structural row/column edits stay in sync with csvSource. */
  insertRow(workbook: WorkbookData, rowIndex: number): void {
    const sheet = workbook.sheets[0];
    if (!sheet || rowIndex < 0) return;
    const next: Record<string, CellData> = {};
    for (const key in sheet.cells) {
      const comma = key.indexOf(",");
      const r = Number(key.slice(0, comma));
      const c = Number(key.slice(comma + 1));
      next[cellKey(r >= rowIndex ? r + 1 : r, c)] = sheet.cells[key];
    }
    sheet.cells = next;
    sheet.rowCount = Math.max(sheet.rowCount, rowIndex + 1) + 1;
    if (workbook.csvSource) {
      const templateCols =
        workbook.csvSource[rowIndex]?.fields.length ??
        workbook.csvSource[rowIndex - 1]?.fields.length ??
        0;
      const fields = Array.from({ length: templateCols }, () => ({ source: "", decoded: "" }));
      workbook.csvSource.splice(rowIndex, 0, { fields, end: "" });
    }
  }

  deleteRow(workbook: WorkbookData, rowIndex: number): void {
    const sheet = workbook.sheets[0];
    if (!sheet || rowIndex < 0) return;
    const next: Record<string, CellData> = {};
    for (const key in sheet.cells) {
      const comma = key.indexOf(",");
      const r = Number(key.slice(0, comma));
      const c = Number(key.slice(comma + 1));
      if (r === rowIndex) continue;
      next[cellKey(r > rowIndex ? r - 1 : r, c)] = sheet.cells[key];
    }
    sheet.cells = next;
    sheet.rowCount = Math.max(10, sheet.rowCount - 1);
    if (workbook.csvSource && rowIndex < workbook.csvSource.length) {
      workbook.csvSource.splice(rowIndex, 1);
      // The previous separator becomes the file terminator only if the
      // original file ended with a newline. Keep that preference across edits.
      if (rowIndex === workbook.csvSource.length && rowIndex > 0 && !workbook.csvTrailingNewline) {
        workbook.csvSource[rowIndex - 1].end = "";
      }
    }
  }

  insertColumn(workbook: WorkbookData, colIndex: number): void {
    const sheet = workbook.sheets[0];
    if (!sheet || colIndex < 0) return;
    const next: Record<string, CellData> = {};
    for (const key in sheet.cells) {
      const comma = key.indexOf(",");
      const r = Number(key.slice(0, comma));
      const c = Number(key.slice(comma + 1));
      next[cellKey(r, c >= colIndex ? c + 1 : c)] = sheet.cells[key];
    }
    sheet.cells = next;
    sheet.colCount = Math.max(sheet.colCount, colIndex + 1) + 1;
    if (workbook.csvSource) {
      for (const row of workbook.csvSource) {
        while (row.fields.length < colIndex) row.fields.push({ source: "", decoded: "" });
        row.fields.splice(colIndex, 0, { source: "", decoded: "" });
      }
    }
  }

  deleteColumn(workbook: WorkbookData, colIndex: number): void {
    const sheet = workbook.sheets[0];
    if (!sheet || colIndex < 0) return;
    const next: Record<string, CellData> = {};
    for (const key in sheet.cells) {
      const comma = key.indexOf(",");
      const r = Number(key.slice(0, comma));
      const c = Number(key.slice(comma + 1));
      if (c === colIndex) continue;
      next[cellKey(r, c > colIndex ? c - 1 : c)] = sheet.cells[key];
    }
    sheet.cells = next;
    sheet.colCount = Math.max(5, sheet.colCount - 1);
    if (workbook.csvSource) {
      for (const row of workbook.csvSource) {
        if (colIndex < row.fields.length) row.fields.splice(colIndex, 1);
      }
    }
  }

  serialize(workbook: WorkbookData, delimiter = ","): string {
    if (!workbook.sheets || workbook.sheets.length !== 1) {
      throw new Error("CSV/TSV serialization requires exactly one sheet.");
    }
    const sheet = workbook.sheets[0];

    const sourceRows = workbook.csvSource;

    // Build a per-row cell index in a single pass (avoid O(rows * cells) rescans).
    const rowsByIndex = new Map<number, Map<number, CellData>>();
    let maxCellRow = -1;
    for (const k in sheet.cells) {
      const comma = k.indexOf(",");
      if (comma <= 0) continue;
      const r = Number(k.slice(0, comma));
      const c = Number(k.slice(comma + 1));
      if (!Number.isFinite(r) || !Number.isFinite(c)) continue;
      let rowMap = rowsByIndex.get(r);
      if (!rowMap) {
        rowMap = new Map();
        rowsByIndex.set(r, rowMap);
      }
      rowMap.set(c, sheet.cells[k]);
      if (r > maxCellRow) maxCellRow = r;
    }

    const maxR = Math.max(maxCellRow, sourceRows ? sourceRows.length - 1 : -1);
    if (maxR < 0) return "";

    const eol = workbook.csvEol || "\r\n";
    const lines: string[] = [];

    for (let r = 0; r <= maxR; r++) {
      const sourceRow = sourceRows?.[r];
      const rowMap = rowsByIndex.get(r);
      let rowMaxC = (sourceRow?.fields.length ?? 1) - 1;
      if (rowMap) {
        for (const cc of rowMap.keys()) {
          if (cc > rowMaxC) rowMaxC = cc;
        }
      }
      if (rowMaxC < 0) rowMaxC = 0;

      const rowCells: string[] = [];
      for (let c = 0; c <= rowMaxC; c++) {
        const cell = rowMap?.get(c) ?? sheet.cells[cellKey(r, c)];
        const sourceField = sourceRow?.fields[c];
        let val = "";
        if (cell) {
          if (cell.formula) {
            val = cell.formula;
          } else if (cell.raw !== undefined && cell.rawSource !== undefined) {
            // Unedited field: write the original source text (quotes included)
            // back verbatim so identifier text and quoting survive.
            rowCells.push(cell.rawSource);
            continue;
          } else if (cell.raw !== undefined) {
            val = cell.raw;
          } else if (cell.value !== undefined && cell.value !== null) {
            val = String(cell.value);
          }
        } else if (sourceField && sourceField.decoded === "") {
          // Untouched empty field: keep its source (`""` or empty) and boundary.
          rowCells.push(sourceField.source);
          continue;
        }

        // Escape quotes and delimiters
        if (val.includes('"') || val.includes(delimiter) || val.includes("\n") || val.includes("\r")) {
          val = `"${val.replace(/"/g, '""')}"`;
        }
        rowCells.push(val);
      }
      const line = rowCells.join(delimiter);
      // Every non-final record must carry a row separator, even if it used to
      // be the unterminated last line of the source. A source row's own
      // terminator is preserved when it is non-empty.
      const end = r < maxR || workbook.csvTrailingNewline ? sourceRow?.end || eol : "";
      lines.push(line + end);
    }

    return lines.join("");
  }
}

export const defaultCsvService = new CsvService();

export function parseCSV(text: string, delimiter?: string): WorkbookData {
  return defaultCsvService.parse(text, delimiter);
}

export function serializeCSV(workbook: WorkbookData, delimiter = ","): string {
  return defaultCsvService.serialize(workbook, delimiter);
}

export function insertCsvRow(workbook: WorkbookData, rowIndex: number): void {
  defaultCsvService.insertRow(workbook, rowIndex);
}

export function deleteCsvRow(workbook: WorkbookData, rowIndex: number): void {
  defaultCsvService.deleteRow(workbook, rowIndex);
}

export function insertCsvColumn(workbook: WorkbookData, colIndex: number): void {
  defaultCsvService.insertColumn(workbook, colIndex);
}

export function deleteCsvColumn(workbook: WorkbookData, colIndex: number): void {
  defaultCsvService.deleteColumn(workbook, colIndex);
}
