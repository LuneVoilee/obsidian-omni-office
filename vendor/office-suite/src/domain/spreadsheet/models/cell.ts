export type CellValue = string | number | boolean | null | undefined;

export interface CellStyle {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  color?: string;
  background?: string;
  align?: "left" | "center" | "right";
  verticalAlign?: "top" | "middle" | "bottom";
  fontSize?: number; // pt
  fontFamily?: string;
  numberFormat?: string; // "text" | "number" | "currency" | "percent" | "date"
  wrap?: boolean;
  borderTop?: string;
  borderBottom?: string;
  borderLeft?: string;
  borderRight?: string;
}

export interface CellData {
  cached?: boolean;
  error?: boolean;
  shared?: string;
  array?: string;
  value?: CellValue;
  formula?: string; // e.g. "=SUM(A1:B5)"
  formatted?: string;
  /** Only a matching formula imported from XLSX may use its Excel result. */
  excelCache?: { formula: string; value: string | number | boolean; error: boolean };
  style?: CellStyle;
  rawStyleIndex?: number;
  /** Original text of an unedited CSV/TSV field, written back verbatim. */
  raw?: string;
  /** Original CSV/TSV source text (including quotes) of an unedited field. */
  rawSource?: string;
}

export function cellEditText(cell?: CellData): string {
  if (cell?.formula) return cell.formula;
  if (cell?.raw !== undefined) return cell.raw;
  if (typeof cell?.value === "boolean") return cell.value ? "TRUE" : "FALSE";
  return String(cell?.value ?? "");
}

export function formatCellValue(val: CellValue, numFormat?: string): string {
  if (val === undefined || val === null) return "";
  if (typeof val === "boolean") return val ? "TRUE" : "FALSE";

  if (typeof val === "number" && !isNaN(val)) {
    if (numFormat && /^\$?0(?:\.0{1,15})?%?$/.test(numFormat)) {
      const places = numFormat.match(/\.(0+)/)?.[1].length ?? 0;
      const percent = numFormat.endsWith("%");
      return (numFormat.startsWith("$") ? "$" : "") + (percent ? val * 100 : val).toFixed(places) + (percent ? "%" : "");
    }
    if (numFormat === "currency") {
      return `$${val.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
    }
    if (numFormat === "percent") {
      return `${(val * 100).toFixed(2)}%`;
    }
    return val.toLocaleString();
  }

  return String(val);
}
