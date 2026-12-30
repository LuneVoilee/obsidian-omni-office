import type { WorkbookData, CellData } from "../../domain/spreadsheet";
import { Notice } from "obsidian";

type Scope = "structure" | "cells" | "rowHeights" | "colWidths";
interface Entry { scope: Scope; index: number; json: string }
const MAX_CHARS = 16 * 1024 * 1024;

/** Store the pre-edit values. Only structural edits need the complete CSV source. */
export class SpreadsheetHistory {
  restored?: string[];
  private undoStack: Entry[] = [];
  private redoStack: Entry[] = [];
  private group?: string;

  endGroup(): void { this.group = undefined; }

  capture(book: WorkbookData, scope: Scope = "structure", keys: string[] = [], group?: string): void {
    if (group && this.group === group) return;
    this.group = group;
    this.redoStack = [];
    this.append(this.undoStack, this.snapshot(book, book.activeSheetIndex, scope, keys));
  }

  private snapshot(book: WorkbookData, index: number, scope: Scope, keys: string[]): Entry {
    const source = scope === "structure" ? null : book.sheets[index][scope] as Record<string, unknown>;
    const value = source ? keys.map(key => [key, source[key] ?? null]) : book;
    return { index, scope, json: JSON.stringify(value) };
  }

  private append(stack: Entry[], entry: Entry): void {
    stack.push(entry);
    let total = stack.reduce((n, item) => n + item.json.length, 0);
    while (stack.length > 50 || total > MAX_CHARS) total -= stack.shift()!.json.length;
    if (!stack.length) new Notice("This edit exceeds the undo memory limit. Undo history was reset.");
  }

  private restore(book: WorkbookData, from: Entry[], to: Entry[]): boolean {
    this.endGroup();
    const entry = from.pop();
    if (!entry) return false;
    const { scope, index, json } = entry;
    this.restored=scope==="structure"?undefined:[];
    if (scope === "structure") {
      this.append(to, this.snapshot(book, book.activeSheetIndex, scope, []));
      Object.assign(book, JSON.parse(json));
    } else {
      const values: [string, CellData | number | null][] = JSON.parse(json);
      this.append(to, this.snapshot(book, index, scope, values.map(([key]) => key)));
      if(scope==="cells")this.restored=values.map(([key])=>key);
      const target = book.sheets[index][scope] as Record<string, unknown>;
      for (const [key, value] of values) {
        if (value === null) delete target[key];
        else target[key] = value;
      }
      book.activeSheetIndex = index;
    }
    return true;
  }

  undo(book: WorkbookData): boolean { return this.restore(book, this.undoStack, this.redoStack); }
  redo(book: WorkbookData): boolean { return this.restore(book, this.redoStack, this.undoStack); }
  clear(): void {
    this.endGroup();
    this.undoStack = [];
    this.redoStack = [];
  }
}
