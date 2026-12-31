import type { App } from "obsidian";
import { paletteButton } from "./sheet-colors";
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
  constructor(private readonly root: HTMLElement, private readonly app: App, private readonly apply: (action: BeautyAction) => void) {}

  private resizeObserver?: ResizeObserver;
  private sizes: { width?: number; height?: number } = {};

  private installResize(panel: HTMLElement, zh: boolean) {
    const grip = panel.createDiv({ cls: "omni-beauty-grip", attr: {
      role: "separator", tabindex: "0", "aria-label": zh ? "调整美化面板大小" : "Resize style panel",
      title: zh ? "拖动调整大小，双击恢复默认" : "Drag to resize, double-click to reset",
    } });
    const axis = () => grip.offsetWidth > grip.offsetHeight ? "height" : "width";
    const setSize = (key: "width" | "height", value?: number) => {
      const property = `--omni-beauty-${key}`;
      if (value === undefined) panel.style.removeProperty(property);
      else panel.setCssProps({ [property]: `${value}px` });
    };
    setSize("width", this.sizes.width);
    setSize("height", this.sizes.height);
    this.resizeObserver = new ResizeObserver(() => {
      const key = axis(), horizontal = key === "height";
      grip.setAttribute("aria-orientation", horizontal ? "horizontal" : "vertical");
      grip.setAttribute("aria-valuenow", String(Math.round(100 * panel.getBoundingClientRect()[key] / this.root.getBoundingClientRect()[key])));
    });
    this.resizeObserver.observe(panel);
    const save = () => { this.sizes[axis()] = panel.getBoundingClientRect()[axis()]; };
    grip.onpointerdown = event => {
      if (event.button !== 0 || !event.isPrimary) return;
      event.preventDefault();
      const key = axis(), coord = key === "width" ? "clientX" : "clientY";
      const start = panel.getBoundingClientRect()[key] + event[coord];
      grip.setPointerCapture(event.pointerId);
      grip.onpointermove = move => {
        if (move.pointerId === event.pointerId) setSize(key, start - move[coord]);
      };
      grip.onlostpointercapture = () => {
        grip.onpointermove = null;
        save();
        setSize(key, this.sizes[key]);
      };
    };
    grip.ondblclick = () => {
      delete this.sizes[axis()];
      setSize(axis());
    };
    grip.onkeydown = event => {
      const key = axis();
      const [grow, shrink] = key === "width" ? ["ArrowLeft", "ArrowRight"] : ["ArrowUp", "ArrowDown"];
      if (event.key !== grow && event.key !== shrink) return;
      event.preventDefault();
      event.stopPropagation();
      setSize(key, panel.getBoundingClientRect()[key] + (event.key === grow ? 16 : -16));
      save();
    };
  }

  dispose() {
    this.resizeObserver?.disconnect();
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
      this.installResize(panel, zh);
      panel.onkeydown = event => {
        if (event.key === "Escape" && !panel.querySelector(":popover-open")) close();
      };
      const heading = panel.createDiv("omni-beauty-heading");
      heading.createEl("strong", { text: zh ? "表格排版方式" : "Table layout" });
      const label = heading.createEl("label");
      const checkbox = label.createEl("input", { type: "checkbox" });
      checkbox.checked = this.root.dataset.omniGridlines !== "off";
      checkbox.onchange = () => { this.root.dataset.omniGridlines = checkbox.checked ? "on" : "off"; };
      label.createSpan({ text: zh ? "网格线" : "Gridlines" });
      sheetButton(heading, "x", zh ? "关闭" : "Close", close);
      const body = panel.createDiv("omni-beauty-body");
      const layout = body.createDiv("omni-beauty-layout");
      for (const [mode, icon, cn, en] of layouts) {
        const name = zh ? cn : en;
        sheetButton(layout, icon, name, () => this.apply(mode)).createSpan({ text: name });
      }
      body.createDiv({ cls: "omni-beauty-note", text: zh ? "应用于选区。单选时应用于全表数据区域。" : "Select a range or click one cell for all data." });
      if (textFile) body.createDiv({ cls: "omni-beauty-note", text: zh ? "另存为 XLSX 可保留样式。" : "Save as XLSX to keep styles." });
      const filter = body.createEl("select", { attr: { "aria-label": zh ? "筛选样式" : "Filter styles" } });
      for (const [value, cn, en] of [["all", "全部样式", "All styles"], ["rows", "隔行底纹", "Banded rows"], ["cols", "隔列底纹", "Banded columns"], ["grid", "网格框线", "Grid borders"], ["open", "无左右框线", "Open sides"]]) {
        filter.createEl("option", { value, text: zh ? cn : en });
      }
      const colors = body.createDiv("omni-beauty-colors");
      const gallery = body.createDiv("omni-beauty-gallery");
      const render = () => {
        for (const button of quickColors) {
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
      const changeColor = (color = palette[1]) => { this.color = color; render(); };
      const quickColors = palette.map(color => {
        const button = sheetButton(colors, "", color, () => changeColor(color));
        button.setCssProps({ "--omni-tone": color });
        return button;
      });
      const add = paletteButton(colors, this.app, "style", () => this.color, changeColor);
      add.classList.add("omni-beauty-custom");
      add.textContent = "+";
      render();
      checkbox.focus({ preventScroll: true });
    });
    toggle.classList.add("omni-beautify");
    toggle.createSpan({ text: title });
    toggle.setAttribute("aria-expanded", "false");
  }
}
