/**
 * Structural fragment types shared by editor views so an embed's "open in tab"
 * action can hand over the parsed position (page / heading / sheet range).
 */
export interface ViewCellRange {
  sc: number;
  sr: number;
  ec: number;
  er: number;
}

export type ViewFragment =
  | { type: "pages"; start: number; end: number }
  | { type: "heading"; text: string }
  | { type: "sheet"; name: string }
  | { type: "sheetRange"; sheet?: string; range: ViewCellRange; isRowForm?: boolean };
