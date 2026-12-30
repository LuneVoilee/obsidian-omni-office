import { SheetData, WorkbookData } from "../models/workbook";
import { CellValue } from "../models/cell";
import {
  evaluateCellKey,
  evaluateFormulaExpression,
  evaluateSheetWithWorkbook,
  evaluateWorkbookFormulas as evaluateWholeWorkbook,
} from "./workbook-evaluator";

/**
 * Formula engine facade. The workbook context is an explicit argument (never a
 * global lookup) so the editor and the read-only `![[...]]` embed share one
 * deterministic cross-sheet evaluation path.
 */
export class FormulaEngine {
  evaluateSheet(sheet: SheetData, workbook?: WorkbookData): void {
    evaluateSheetWithWorkbook(sheet, workbook);
  }

  evaluateWorkbook(workbook: WorkbookData): void {
    evaluateWholeWorkbook(workbook);
  }

  evaluateSingleExpression(
    expr: string,
    sheet: SheetData,
    workbook?: WorkbookData
  ): CellValue {
    return evaluateFormulaExpression(expr, sheet, workbook);
  }

  evaluateCell(key: string, sheet: SheetData, workbook?: WorkbookData): CellValue {
    return evaluateCellKey(sheet, key, workbook);
  }
}

export const defaultFormulaEngine = new FormulaEngine();

/**
 * Recalculate every formula cell of `sheet`. Pass the owning `workbook` to
 * resolve cross-sheet references (`=Sheet2!A1`, `SUM(Sheet2!A1:A10)`).
 */
export function evaluateSheetFormulas(sheet: SheetData, workbook?: WorkbookData): void {
  defaultFormulaEngine.evaluateSheet(sheet, workbook);
}

/** Recalculate the whole workbook with consistent cached values/formatting. */
export function evaluateWorkbookFormulas(workbook: WorkbookData): void {
  defaultFormulaEngine.evaluateWorkbook(workbook);
}

export function evaluateExpressionStandalone(
  expr: string,
  sheet: SheetData,
  workbook?: WorkbookData
): CellValue {
  return defaultFormulaEngine.evaluateSingleExpression(expr, sheet, workbook);
}
