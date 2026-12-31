import { getCurrentLanguage } from "../i18n";
import type { SelectionGrid } from "./sheet-selection";
import type { SheetData } from "../../vendor/office-suite/src/domain/spreadsheet";
import type { SpreadsheetGridDelegate } from "../../vendor/office-suite/src/presentation/spreadsheet/spreadsheet-grid";

type Binding = { chord: string; en: string; zh: string; edit?: boolean };
export const bindings: Binding[] = [];
for (const [key, en, zh] of [["ArrowUp", "up", "上"], ["ArrowDown", "down", "下"], ["ArrowLeft", "left", "左"], ["ArrowRight", "right", "右"]]) {
  bindings.push(
    { chord: key, en: `Move ${en}`, zh: `向${zh}移动` },
    { chord: `Shift+${key}`, en: `Extend ${en}`, zh: `向${zh}扩选` },
    { chord: `Ctrl+${key}`, en: `Jump ${en} to data boundary`, zh: `向${zh}跳到数据边界` },
    { chord: `Ctrl+Shift+${key}`, en: `Extend ${en} to data boundary`, zh: `向${zh}扩选到数据边界` },
  );
}
bindings.push(
  { chord: "Ctrl+Shift+L", en: "Toggle filter", zh: "开启或关闭筛选" },
  { chord: "Ctrl+F", en: "Find in sheet", zh: "在工作表中查找" },
  { chord: "Ctrl+S", en: "Save workbook", zh: "保存工作簿" },
  { chord: "Ctrl+G", en: "Go to cell", zh: "定位单元格" },
  { chord: "F5", en: "Go to cell (alternate)", zh: "定位单元格（备用）" },
  { chord: "Shift+Space", en: "Select rows", zh: "选中整行" },
  { chord: "Ctrl+Space", en: "Select columns", zh: "选中整列" },
  { chord: "Home", en: "First column", zh: "移到行首" },
  { chord: "Shift+Home", en: "Extend to first column", zh: "扩选到行首" },
  { chord: "Ctrl+Home", en: "Go to A1", zh: "移到 A1" },
  { chord: "Ctrl+Shift+Home", en: "Extend to A1", zh: "扩选到 A1" },
  { chord: "Ctrl+End", en: "Last used corner", zh: "移到已用区域右下角" },
  { chord: "Ctrl+Shift+End", en: "Extend to last used corner", zh: "扩选到已用区域右下角" },
  { chord: "PageUp", en: "Page up", zh: "向上翻页" },
  { chord: "PageDown", en: "Page down", zh: "向下翻页" },
  { chord: "Shift+PageUp", en: "Extend up a page", zh: "向上扩选一页" },
  { chord: "Shift+PageDown", en: "Extend down a page", zh: "向下扩选一页" },
  { chord: "Ctrl+PageUp", en: "Previous sheet", zh: "上一个工作表" },
  { chord: "Ctrl+PageDown", en: "Next sheet", zh: "下一个工作表" },
  { chord: "Ctrl+A", en: "Select entire sheet", zh: "全选工作表" },
  { chord: "Ctrl+C", en: "Copy", zh: "复制" },
  { chord: "Ctrl+V", en: "Paste", zh: "粘贴" },
  { chord: "Ctrl+Z", en: "Undo", zh: "撤销" },
  { chord: "Ctrl+Y", en: "Redo", zh: "重做" },
  { chord: "Ctrl+Shift+Z", en: "Redo (alternate)", zh: "重做（备用）" },
  { chord: "Ctrl+B", en: "Bold", zh: "加粗" },
  { chord: "Ctrl+I", en: "Italic", zh: "斜体" },
  { chord: "Ctrl+U", en: "Underline", zh: "下划线" },
  { chord: "Delete", en: "Clear cells", zh: "清空单元格" },
  { chord: "Backspace", en: "Clear cells (alternate)", zh: "清空单元格（备用）" },
  { chord: "F2", en: "Edit cell", zh: "编辑单元格" },
  { chord: "Enter", en: "Confirm / move down", zh: "确认输入或下移", edit: true },
  { chord: "Shift+Enter", en: "Move up", zh: "移到上一行", edit: true },
  { chord: "Tab", en: "Accept suggestion / move right", zh: "接受建议或右移", edit: true },
  { chord: "Shift+Tab", en: "Move left", zh: "移到上一列", edit: true },
  { chord: "Escape", en: "Cancel edit", zh: "取消编辑", edit: true },
  { chord: "F4", en: "Cycle reference type", zh: "切换公式引用类型", edit: true },
);
export type Overrides = Record<string, string>;
export function chordOf(e: KeyboardEvent) {
  if (e.isComposing || ["Meta", "Shift", "Control", "Alt", "Dead", "Process", "Unidentified"].includes(e.key)) return "";
  const key = e.key === " " ? "Space" : e.key.length === 1 ? e.key.toUpperCase() : e.key;
  return (e.ctrlKey || e.metaKey ? "Ctrl+" : "") + (e.altKey ? "Alt+" : "") + (e.shiftKey ? "Shift+" : "") + key;
}
export function normalizeKeys(raw: Record<string, unknown>): Overrides {
  const result: Overrides = {};
  for (const { chord } of bindings) {
    const value = raw[chord];
    if (typeof value === "string" && value !== chord && value.length < 64) result[chord] = value;
  }
  return result;
}
export function lookup(keys: Overrides, value: string) {
  return bindings.find(b => (keys[b.chord] ?? b.chord) === value);
}

function findInSheet(root: HTMLElement, target: HTMLElement, sheet: SheetData, select: (row: number, col: number) => void) {
  const existing = root.querySelector<HTMLInputElement>(".omni-sheet-find input");
  if (existing) { existing.select(); return; }
  const zh = getCurrentLanguage() === "zh";
  const bar = root.createDiv({ cls: "omni-sheet-find" });
  const input = bar.createEl("input", { type: "search", placeholder: zh ? "在工作表中查找" : "Find in sheet" });
  const count = bar.createSpan();
  let matches: number[][] = [], index = -1;
  const close = () => { target.focus({ preventScroll: true }); };
  const move = (step: number) => {
    if (!matches.length) return;
    index = (index + step + matches.length) % matches.length;
    const [row, col] = matches[index];
    select(row, col);
    count.setText(String(index + 1) + " / " + String(matches.length));
  };
  input.oninput = () => {
    const query = input.value.toLowerCase();
    matches = [];
    index = -1;
    count.setText(query ? "0 / 0" : "");
    if (!query) return;
    for (const id in sheet.cells) {
      const cell = sheet.cells[id];
      if ([cell.formatted, cell.value, cell.formula].some(v => v != null && String(v).toLowerCase().includes(query))) {
        matches.push(id.split(",").map(Number));
      }
    }
    matches.sort((a, b) => a[0] - b[0] || a[1] - b[1]);
    move(1);
  };
  input.onkeydown = e => {
    if (e.isComposing) return;
    if (e.key === "Escape") close();
    else if (e.key === "Enter") move(e.shiftKey ? -1 : 1);
    else if (chordOf(e) === "Ctrl+F") input.select();
    else return;
    e.preventDefault();
    e.stopPropagation();
  };
  input.onblur = () => bar.remove();
  input.focus();
}

/** Translate a rebound key once, so the existing edit, formula and history handlers stay authoritative. */
export function bindSheetKeys(root: HTMLElement, grid: SelectionGrid, delegate: SpreadsheetGridDelegate & { requestSave(): Promise<void> },
  sheet: () => SheetData, overrides: () => Overrides, switchSheet: (step: number) => void, toggleFilter: () => void) {
  const forwarded = new WeakSet<KeyboardEvent>();
  root.addEventListener("keydown", e => {
    if ((!e.bubbles && !e.isTrusted) || forwarded.has(e) || e.isComposing || e.keyCode === 229 || e.defaultPrevented) return;
    const target = e.target as HTMLElement;
    const editing = target.matches(".sheet-cell-editor,.sheet-formula-input,.sheet-address-input");
    if (!editing && !target.matches(".sheet-grid-container")) return;
    const value = chordOf(e);
    if (!value) return;
    const keys = overrides() ?? {};
    const action = lookup(keys, value);
    const original = bindings.find(b => b.chord === value);
    if (editing && !action?.edit && !original?.edit) return;
    const stop = () => { e.preventDefault(); e.stopImmediatePropagation(); };
    if (!action || (editing && !action.edit)) {
      if (original || (!editing && /^(?:Arrow\w+|Tab|Enter|F2|Delete|Backspace)$/.test(e.key))) stop();
      return;
    }
    const chord = action.chord;
    const key = chord.split("+").pop()!;
    const shiftKey = chord.includes("Shift+"), ctrlKey = chord.includes("Ctrl+");
    if (!editing && chord === "Ctrl+Shift+L") { stop(); toggleFilter(); return; }
    if (!editing && chord === "Ctrl+F") {
      stop();
      const current = sheet();
      findInSheet(root, target, current, (row, col) => {
        if (sheet() !== current) return;
        grid.selectCell(row, col, current);
        delegate.onSelectionChange(grid.activeCell, grid.selectionRange);
      });
      return;
    }
    if (!editing && chord === "Ctrl+S") {
      stop();
      void delegate.requestSave();
      return;
    }
    if (!editing && (chord === "Ctrl+G" || chord === "F5")) {
      stop();
      const address = root.querySelector<HTMLInputElement>(".sheet-address-input");
      address?.focus();
      address?.select();
      if (address) address.onkeyup = event => {
        if ((event.key === "Enter" || event.key === "Escape") && !event.isComposing) {
          delegate.onSelectionChange(grid.activeCell, grid.selectionRange);
          target.focus({ preventScroll: true });
          address.onkeyup = null;
        }
      };
      return;
    }
    if (!editing && ctrlKey && key.startsWith("Page")) {
      stop();
      switchSheet(key === "PageUp" ? -1 : 1);
      return;
    }
    if (!editing && (key.startsWith("Arrow") || chord === "Ctrl+A" || ["Space", "Home", "End", "PageUp", "PageDown"].includes(key))) {
      stop();
      if (chord === "Ctrl+A") grid.selectAll(sheet());
      else if (key === "Space") {
        const { startRow, startCol, endRow, endCol } = grid.selectionRange;
        grid.selectHeader(sheet(), ctrlKey ? "col" : "row", ctrlKey ? endCol : endRow, true);
        grid.activeCell = { row: startRow, col: startCol };
        grid.updateSelectionHighlights();
      } else if (key.startsWith("Arrow")) grid.move(sheet(), key, ctrlKey, shiftKey);
      else grid.navigate(sheet(), key, ctrlKey, shiftKey, target.clientHeight);
      delegate.onSelectionChange(grid.activeCell, grid.selectionRange);
      return;
    }
    if (value === chord) return;
    stop();
    const translated = new KeyboardEvent("keydown", { key, shiftKey, ctrlKey, bubbles: true, cancelable: true });
    forwarded.add(translated);
    target.dispatchEvent(translated);
  }, true);
}
