/**
 * View type ids owned by the Office Suite engine. Kept in one host module so
 * routing, commands and deep links never drift; tests assert these against the
 * vendor view exports.
 */
export const VIEW_TYPE_DOCX = "docx-editor-view";
export const VIEW_TYPE_SHEET = "spreadsheet-editor-view";
export const VIEW_TYPE_PPTX = "pptx-view";
export const VIEW_TYPE_PDF = "pdf-editor-view";
/** Native Obsidian PDF view type. */
export const NATIVE_PDF_VIEW_TYPE = "pdf";

export const OFFICE_EXTENSION_VIEW: Readonly<Record<string, string>> = {
  docx: VIEW_TYPE_DOCX,
  xlsx: VIEW_TYPE_SHEET,
  csv: VIEW_TYPE_SHEET,
  tsv: VIEW_TYPE_SHEET,
  pptx: VIEW_TYPE_PPTX,
  pdf: VIEW_TYPE_PDF,
};

/** Extensions that the plugin can own, in settings display order. */
export const OFFICE_EXTENSIONS = ["docx", "xlsx", "csv", "tsv", "pptx", "pdf"] as const;
