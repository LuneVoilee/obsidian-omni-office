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

/** Translate a rebound key once, so the existing edit, formula and history handlers stay authoritative. */
export function bindSheetKeys(root: HTMLElement, grid: SelectionGrid, delegate: SpreadsheetGridDelegate,
  sheet: () => SheetData, overrides: () => Overrides) {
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
    if (!editing && (key.startsWith("Arrow") || chord === "Ctrl+A")) {
      stop();
      if (chord === "Ctrl+A") grid.selectAll(sheet());
      else grid.move(sheet(), key, ctrlKey, shiftKey);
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
