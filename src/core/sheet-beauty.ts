import { getCurrentLanguage } from "../i18n";
import { sheetButton } from "./sheet-ui";
import type { CellStyle } from "../../vendor/office-suite/src/domain/spreadsheet";

const palette = ["#182022", "#4778B2", "#C0504D", "#9BBB59", "#8064A2", "#4BACC6", "#F79646"];
const presets = [
  ["solid", "rows", "open", "隔行底纹", "Banded rows"],
  ["solid", "cols", "open", "隔列底纹", "Banded columns"],
  ["white", "rows", "open", "简约横纹", "Light rows"],
  ["white", "plain", "open", "浅色底纹", "Light fill"],
  ["light", "rows", "frame", "外框横纹", "Framed rows"],
  ["light", "none", "grid", "浅色网格", "Light grid"],
  ["solid", "none", "grid", "彩色网格", "Color grid"],
  ["solid", "rows", "grid", "网格横纹", "Banded grid"],
  ["solid", "none", "lines", "横向框线", "Horizontal lines"],
  ["solid", "rows", "lines", "横线与底纹", "Banded lines"],
] as const;
const layouts = [
  ["medium", "table-2", "适中", "Medium"], ["compact", "minimize-2", "紧凑", "Compact"],
  ["loose", "maximize-2", "宽松", "Spacious"], ["fit", "scan", "适屏", "Fit width"],
] as const;
export type BeautyAction = typeof layouts[number][0] | ReturnType<typeof presetStyle>;

/** The thumbnail and the workbook share the same colors and edge rules. */
function presetStyle([header, bands, edges]: typeof presets[number], color: string) {
  const rgb = [1, 3, 5].map(i => parseInt(color.slice(i, i + 2), 16));
  const tint = (weight: number) => "#" + rgb.map(v => Math.round(255 - (255 - v) * weight).toString(16).padStart(2, "0")).join("").toUpperCase();
  const [r, g, b] = rgb.map(v => v <= 10 ? v / 3294.6 : ((v / 255 + .055) / 1.055) ** 2.4);
  const ink = r * .2126 + g * .7152 + b * .0722 > .179 ? "#101820" : "#FFFFFF";
  const stripe = tint(.11), head = header === "solid" ? color : header === "light" ? tint(.22) : "#FFFFFF";
  const accent = `1px solid ${color}`, line = `1px solid ${tint(.42)}`;
  const grid = edges === "grid", frame = grid || edges === "frame";
  return (row: number, col: number, lastRow: boolean, lastCol: boolean): CellStyle => {
    const shaded = bands === "plain" || (bands === "rows" && row % 2 === 0) || (bands === "cols" && col % 2 === 0);
    return {
      background: !row ? head : shaded ? stripe : "#FFFFFF",
      color: !row && header === "solid" ? ink : "#202630", bold: !row,
      borderTop: !row ? accent : undefined,
      borderBottom: !row || lastRow ? accent : grid || edges === "lines" ? line : undefined,
      borderLeft: frame && !col ? accent : undefined,
      borderRight: frame && lastCol ? accent : grid ? line : undefined,
    };
  };
}

export class BeautyPanel {
  private panel?: HTMLElement;
  private color = palette[1];
  constructor(private readonly root: HTMLElement, private readonly apply: (action: BeautyAction) => void) {}

  dispose() {
    this.panel?.remove();
    this.panel = undefined;
  }

  build(parent: HTMLElement, textFile: boolean) {
    const zh = getCurrentLanguage() === "zh";
    const title = zh ? "美化" : "Beautify";
    const close = () => {
      this.dispose();
      toggle.setAttribute("aria-expanded", "false");
      this.root.querySelector<HTMLElement>(".sheet-grid-container")?.focus({ preventScroll: true });
    };
    const toggle = sheetButton(parent, "paintbrush", title, () => {
      if (this.panel) return close();
      parent.closest<HTMLElement>(":popover-open")?.hidePopover();
      toggle.setAttribute("aria-expanded", "true");
      const panel = this.panel = this.root.createEl("aside", { cls: "omni-beauty", attr: { "aria-label": title } });
      panel.onkeydown = event => {
        if (event.key === "Escape") close();
      };
      const heading = panel.createDiv("omni-beauty-heading");
      heading.createEl("strong", { text: zh ? "表格排版方式" : "Table layout" });
      const label = heading.createEl("label");
      const checkbox = label.createEl("input", { type: "checkbox" });
      checkbox.checked = this.root.dataset.omniGridlines !== "off";
      checkbox.onchange = () => { this.root.dataset.omniGridlines = checkbox.checked ? "on" : "off"; };
      label.createSpan({ text: zh ? "网格线" : "Gridlines" });
      sheetButton(heading, "x", zh ? "关闭" : "Close", close);
      const layout = panel.createDiv("omni-beauty-layout");
      for (const [mode, icon, cn, en] of layouts) {
        const name = zh ? cn : en;
        sheetButton(layout, icon, name, () => this.apply(mode)).createSpan({ text: name });
      }
      panel.createDiv({ cls: "omni-beauty-note", text: zh ? "应用于选区。单选时应用于全表数据区域。" : "Select a range or click one cell for all data." });
      if (textFile) panel.createDiv({ cls: "omni-beauty-note", text: zh ? "另存为 XLSX 可保留样式。" : "Save as XLSX to keep styles." });
      const filter = panel.createEl("select", { attr: { "aria-label": zh ? "筛选样式" : "Filter styles" } });
      for (const [value, cn, en] of [["all", "全部样式", "All styles"], ["rows", "隔行底纹", "Banded rows"], ["cols", "隔列底纹", "Banded columns"], ["grid", "网格框线", "Grid borders"], ["open", "无左右框线", "Open sides"]]) {
        filter.createEl("option", { value, text: zh ? cn : en });
      }
      const colors = panel.createDiv("omni-beauty-colors");
      const gallery = panel.createDiv("omni-beauty-gallery");
      const render = () => {
        for (const button of Array.from(colors.querySelectorAll("button"))) {
          const active = button.title === this.color;
          button.setAttribute("aria-pressed", String(active));
          button.textContent = active ? "✓" : "";
        }
        add.setCssProps({ "--omni-custom-tone": palette.includes(this.color) ? "transparent" : this.color });
        gallery.empty();
        for (const preset of presets) {
          if (filter.value !== "all" && filter.value !== preset[1] && filter.value !== preset[2]) continue;
          const style = presetStyle(preset, this.color);
          const tile = sheetButton(gallery, "", preset[zh ? 3 : 4], () => this.apply(style));
          for (let row = 0; row < 5; row++) for (let col = 0; col < 5; col++) {
            const { background, color, borderTop, borderBottom, borderLeft, borderRight } = style(row, col, row === 4, col === 4);
            tile.createSpan().setCssStyles({ background, color, borderTop, borderBottom, borderLeft, borderRight });
          }
        }
      };
      filter.onchange = render;
      for (const color of palette) {
        sheetButton(colors, "", color, () => { this.color = custom.value = color; render(); }).setCssProps({ "--omni-tone": color });
      }
      const add = colors.createEl("label", { cls: "omni-beauty-custom", text: "+" });
      const custom = add.createEl("input", { type: "color", attr: { "aria-label": zh ? "自定义颜色" : "Custom color" } });
      custom.value = this.color;
      custom.onchange = () => { this.color = custom.value.toUpperCase(); render(); };
      render();
      checkbox.focus({ preventScroll: true });
    });
    toggle.classList.add("omni-beautify");
    toggle.createSpan({ text: title });
    toggle.setAttribute("aria-expanded", "false");
  }
}
