import JSZip from "jszip";
import type { TFile, Vault } from "obsidian";
import { serializeCSV, type SheetData, type WorkbookData } from "../../vendor/office-suite/src/domain/spreadsheet";
import { XlsxDocument } from "../../vendor/office-suite/src/infrastructure/spreadsheet/xlsx-document";
import { t } from "../i18n";

export const FORMULAS = 1;
const FORMATTING = 2;

// Consent covers only the kinds of information the user has already seen.
export function textLoss(sheet: SheetData) {
  let loss = Object.keys(sheet.colWidths).length || Object.keys(sheet.rowHeights).length ? FORMATTING : 0;
  for (const key in sheet.cells) {
    const cell = sheet.cells[key];
    if (cell.formula) loss |= FORMULAS;
    if (cell.style && Object.values(cell.style).some(value => value !== undefined)) loss |= FORMATTING;
    if (loss === (FORMULAS | FORMATTING)) break;
  }
  return loss;
}

// Project only the saved data. Keep live formulas, styles and undo history intact.
export function textSnapshot(book: WorkbookData) {
  const sheet = book.sheets[0], cells: SheetData["cells"] = {};
  for (const key in sheet.cells) {
    const cell = sheet.cells[key];
    if (cell.formula) {
      const value = cell.value;
      if (value == null) throw new Error(t("csvNoResult"));
      cells[key] = { value, raw: typeof value === "boolean" ? String(value).toUpperCase() : String(value) };
    } else if (cell.raw !== undefined || cell.value != null) cells[key] = cell;
  }
  return serializeCSV({ ...book, sheets: [{ ...sheet, cells }] }, book.csvDelimiter);
}

// The engine's fresh package omits the worksheet content type. Complete the
// empty template, then use its regular patch writer (including empty row sizes).
async function blankWorkbook() {
  const empty = XlsxDocument.createEmpty();
  const zip = await JSZip.loadAsync(await empty.save(empty.getWorkbookData()));
  const part = "[Content_Types].xml";
  const xml = await zip.file(part)!.async("text");
  if (!xml.includes("/xl/worksheets/sheet1.xml")) {
    zip.file(part, xml.replace("</Types>", '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>'));
  }
  const styles = await zip.file("xl/styles.xml")!.async("text");
  if (!styles.includes("<cellStyles")) {
    const normal = '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>';
    zip.file("xl/styles.xml", styles.replace("</cellXfs>", "</cellXfs>" + normal));
  }
  return XlsxDocument.load(await zip.generateAsync({ type: "arraybuffer" }));
}

export async function createExcelCopy(vault: Vault, file: TFile, source: SheetData, recovery: boolean) {
  const sheet = structuredClone(source);
  for (const key in sheet.cells) {
    const [r, c] = key.split(",").map(Number);
    const cell = sheet.cells[key];
    if (r >= 1048576 || c >= 16384 || (typeof cell.value === "string" && cell.value.length > 32767)) {
      throw new Error(t("csvExcelLimit"));
    }
  }
  const doc = await blankWorkbook();
  try {
    const book = doc.getWorkbookData();
    sheet.id = book.sheets[0].id;
    book.sheets[0] = sheet;
    const bytes = await doc.save(book);
    const stem = file.path.slice(0, -file.extension.length - 1) + (recovery ? `.recovery-${Date.now()}` : "");
    let path = `${stem}.xlsx`;
    for (let n = 1; vault.getAbstractFileByPath(path); n++) path = `${stem} (${n}).xlsx`;
    return await vault.createBinary(path, bytes);
  } finally {
    doc.destroy();
  }
}
