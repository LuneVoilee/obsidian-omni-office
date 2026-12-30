import { CellData } from "./cell";

export interface MergeRange {
  startRow: number;
  startCol: number;
  endRow: number;
  endCol: number;
}

export interface SheetData {
  id: string;
  name: string;
  cells: Record<string, CellData>; // key e.g. "0,0" (row,col)
  rowCount: number;
  colCount: number;
  colWidths: Record<number, number>; // colIndex -> px width
  rowHeights: Record<number, number>; // rowIndex -> px height
  arrays?: string[];
  merges?: MergeRange[];
}

export interface CsvSourceField {
  /** Exact source text of the field, including surrounding quotes. */
  source: string;
  /** Decoded field value. */
  decoded: string;
}

export interface CsvSourceRow {
  fields: CsvSourceField[];
  /** Exact line terminator after this row (`""` for an unterminated last row). */
  end: string;
}

export interface DefinedName {
  name: string; expression: string; hidden: boolean; localSheetId?: number;
  migrated?: boolean; expressionChanged?: boolean; unsupported?: boolean; source: number;
}
export interface WorkbookData {
  shifts?: Array<{id:string;axis:'row'|'col'|'sheet';at:number;delta:1|-1}>;
  definedNames?: DefinedName[];
  sheets: SheetData[];
  activeSheetIndex: number;
  /** Excel 1904 date system (workbookPr@date1904). Defaults to the 1900 system. */
  date1904?: boolean;
  /** CSV/TSV plumbing: delimiter, line ending and trailing newline from the source file. */
  csvDelimiter?: string;
  csvEol?: string;
  csvTrailingNewline?: boolean;
  /** CSV/TSV only: original row/field source text and line endings. */
  csvSource?: CsvSourceRow[];
}

export function createDefaultSheet(id = "sheet1", name = "Sheet1", rowCount = 40, colCount = 26): SheetData {
  return {
    id,
    name,
    cells: {},
    rowCount,
    colCount,
    colWidths: {},
    rowHeights: {},
    merges: [],
  };
}

export function createDefaultWorkbook(): WorkbookData {
  return {
    sheets: [createDefaultSheet()],
    activeSheetIndex: 0,
  };
}
