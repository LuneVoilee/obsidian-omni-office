import { getCurrentLanguage } from "../i18n";
import { sheetButton } from "./sheet-ui";
import type { SheetData } from "../../vendor/office-suite/src/domain/spreadsheet";

/** Keep viewport state separate from the serialized workbook and undo history. */
export class SheetZoom {
  private levels = new WeakMap<SheetData, number>();
  private percent = 100;
  private container?: HTMLElement;
  private refresh?: () => void;

  attach(grid: HTMLElement, sheet: SheetData) {
    this.container = grid;
    this.percent = this.levels.get(sheet) ?? 100;
    grid.setCssStyles({ zoom: String(this.percent / 100) });
    this.refresh?.();
    let remainder = 0, last = 0;
    const change = (delta: number, event?: WheelEvent) => {
      const next = delta ? Math.max(10, Math.min(400, this.percent + delta)) : 100;
      if (next === this.percent) return;
      // Scroll offsets and virtual grid dimensions are in unzoomed CSS pixels.
      const rect = grid.getBoundingClientRect();
      const x = event ? event.clientX - rect.left : rect.width / 2;
      const y = event ? event.clientY - rect.top : rect.height / 2;
      const shift = 100 / this.percent - 100 / next;
      const left = grid.scrollLeft + x * shift, top = grid.scrollTop + y * shift;
      this.percent = next;
      this.levels.set(sheet, next);
      grid.setCssStyles({ zoom: String(next / 100) });
      grid.scrollLeft = left;
      grid.scrollTop = top;
      this.refresh?.();
    };
    this.adjust = delta => { change(delta); grid.focus({ preventScroll: true }); };
    grid.onwheel = event => {
      if (!(event.ctrlKey || event.metaKey) || event.altKey || !event.deltaY) return;
      event.preventDefault();
      event.stopPropagation();
      if (event.timeStamp - last > 200 || remainder * event.deltaY < 0) remainder = 0;
      last = event.timeStamp;
      // Accumulate fine trackpad deltas, while a mouse detent acts immediately.
      remainder += event.deltaMode ? Math.sign(event.deltaY) * 40 : event.deltaY;
      if (Math.abs(remainder) < 40) return;
      change(-Math.sign(remainder) * 10, event);
      remainder = 0;
    };
  }

  adjust?: (delta: number) => void;

  controls(bar: HTMLElement) {
    const zh = getCurrentLanguage() === "zh";
    const group = bar.createDiv({ cls: "omni-sheet-zoom" });
    const less = sheetButton(group, "minus", zh ? "缩小" : "Zoom out", () => this.adjust?.(-10));
    const reset = sheetButton(group, "", zh ? "恢复到 100%" : "Reset to 100%", () => this.adjust?.(0));
    const more = sheetButton(group, "plus", zh ? "放大" : "Zoom in", () => this.adjust?.(10));
    this.refresh = () => {
      reset.setText(`${this.percent}%`);
      less.disabled = this.percent === 10;
      more.disabled = this.percent === 400;
    };
    this.refresh();
  }

  dispose() {
    if (this.container) this.container.onwheel = null;
    this.container = undefined;
    this.adjust = this.refresh = undefined;
  }
}
