import { WorkbookData, SheetData, CsvSourceRow } from "../models/workbook";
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
  parse(text: string, delimiter?: string): WorkbookData {
    // Detect delimiter if not provided (ignore commas inside quoted fields).
    if (!delimiter) delimiter = detectDelimiter(text);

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
        if (char === '"') {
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

    if (rowStarted || currentFields.length > 0 || currentRaw.length > 0 || currentDecoded.length > 0) {
      pushRow("");
    }

    const firstRowEnd = sourceRows.find((r) => r.end)?.end;
    const eol = firstRowEnd || "\n";
    const trailingNewline = sourceRows.length > 0 && sourceRows[sourceRows.length - 1].end !== "";

    const maxCols = Math.max(10, ...sourceRows.map((r) => r.fields.length));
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

  serialize(workbook: WorkbookData, delimiter = ","): string {
    const sheet = workbook.sheets[workbook.activeSheetIndex || 0] || workbook.sheets[0];
    if (!sheet) return "";

    const sourceRows = workbook.csvSource;

    // Find max row and col with data
    let maxR = -1;
    for (const k in sheet.cells) {
      const r = parseInt(k.split(",")[0], 10);
      if (r > maxR) maxR = r;
    }
    if (sourceRows) maxR = Math.max(maxR, sourceRows.length - 1);
    if (maxR < 0) return "";

    const eol = workbook.csvEol || "\r\n";
    const lines: string[] = [];
    let outRows = 0;

    for (let r = 0; r <= maxR; r++) {
      const sourceRow = sourceRows?.[r];
      let rowMaxC = (sourceRow?.fields.length ?? 1) - 1;
      for (const k in sheet.cells) {
        const [rr, cc] = k.split(",").map((n) => parseInt(n, 10));
        if (rr === r && cc > rowMaxC) rowMaxC = cc;
      }
      if (rowMaxC < 0) rowMaxC = 0;

      const rowCells: string[] = [];
      for (let c = 0; c <= rowMaxC; c++) {
        const cell = sheet.cells[cellKey(r, c)];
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
      let end: string;
      if (sourceRow) {
        end = sourceRow.end;
      } else {
        end = r < maxR ? eol : workbook.csvTrailingNewline ? eol : "";
      }
      lines.push(line + end);
      outRows++;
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
