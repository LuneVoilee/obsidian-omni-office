import { FormulaEngine } from "../../vendor/office-suite/src/domain/spreadsheet/formula/formula-engine";
import { XlsxDocument } from "../../vendor/office-suite/src/infrastructure/spreadsheet/xlsx-document";
import type { CellValue } from "../../vendor/office-suite/src/domain/spreadsheet/models/cell";
import type { SheetData, WorkbookData } from "../../vendor/office-suite/src/domain/spreadsheet/models/workbook";
import {
  evaluateCellKey,
  evaluateFormulaExpression,
  evaluateSheetWithWorkbook,
  evaluateWorkbookFormulas,
  serialToDateString,
} from "./formula/evaluator";

/**
 * Host-side formula engine fix; vendor/ stays untouched.
 *
 * Upstream Office Suite evaluates formulas with a per-sheet context, so
 * sheet-qualified references (`史实公司表!$F$4:$F$45`) and functions it does not
 * register (COUNTIF/COUNTIFS/VLOOKUP/…) resolve to `#NAME?`/`#REF!`. We replace
 * the shared FormulaEngine prototype methods with the workbook-aware engine in
 * `./formula/evaluator` and re-evaluate a workbook as soon as XlsxDocument
 * hands it to the view (where all sheets are known).
 */

interface WorkspaceLeafLike {
  view?: { workbook?: WorkbookData };
}

interface AppLike {
  workspace?: {
    getLeavesOfType?: (viewType: string) => WorkspaceLeafLike[];
  };
}

const sheetWorkbookMap = new WeakMap<SheetData, WorkbookData>();
let appRef: AppLike | undefined;
let installed = false;

/** Remember which workbook owns each sheet so `evaluateSheet(sheet)` can find sibling sheets. */
export function registerWorkbook(workbook: WorkbookData): void {
  for (const sheet of workbook.sheets) {
    sheetWorkbookMap.set(sheet, workbook);
  }
}

function findWorkbookForSheet(sheet: SheetData): WorkbookData | undefined {
  const mapped = sheetWorkbookMap.get(sheet);
  if (mapped && mapped.sheets.includes(sheet)) return mapped;

  const leaves = appRef?.workspace?.getLeavesOfType?.("spreadsheet-editor-view") ?? [];
  for (const leaf of leaves) {
    const workbook = leaf.view?.workbook;
    if (workbook && Array.isArray(workbook.sheets) && workbook.sheets.includes(sheet)) {
      registerWorkbook(workbook);
      return workbook;
    }
  }
  return undefined;
}

/** Upstream formatCellValue ignores `date`; recalculate static date cells once workbook is known. */
function refreshStaticDateFormats(workbook: WorkbookData): void {
  for (const sheet of workbook.sheets) {
    for (const key in sheet.cells) {
      const cell = sheet.cells[key];
      if (!cell || cell.formula) continue;
      if (cell.style?.numberFormat === "date" && typeof cell.value === "number") {
        cell.formatted = serialToDateString(cell.value);
      }
    }
  }
}

export function installFormulaEngineFix(app?: unknown): void {
  if (installed) return;
  installed = true;
  appRef = app as AppLike | undefined;

  const engineProto = FormulaEngine.prototype;

  engineProto.evaluateSheet = function (sheet: SheetData): void {
    evaluateSheetWithWorkbook(sheet, findWorkbookForSheet(sheet));
  };

  engineProto.evalCell = function (key: string, sheet: SheetData): CellValue {
    return evaluateCellKey(sheet, key, findWorkbookForSheet(sheet));
  };

  engineProto.evaluateSingleExpression = function (expr: string, sheet: SheetData): CellValue {
    return evaluateFormulaExpression(expr, sheet, findWorkbookForSheet(sheet));
  };

  const documentProto = XlsxDocument.prototype;
  const originalGetWorkbookData: XlsxDocument["getWorkbookData"] = Reflect.get(documentProto, "getWorkbookData");
  documentProto.getWorkbookData = function (this: XlsxDocument): ReturnType<XlsxDocument["getWorkbookData"]> {
    const workbook = originalGetWorkbookData.call(this);
    registerWorkbook(workbook);
    evaluateWorkbookFormulas(workbook);
    refreshStaticDateFormats(workbook);
    return workbook;
  };
}
