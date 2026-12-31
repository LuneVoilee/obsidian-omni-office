import { Modal, Notice, type App } from "obsidian";
import { t } from "../i18n";
import { sheetButton } from "./sheet-ui";

const theme = [
  "FFFFFF 000000 EEECE1 1F497D 4F81BD C0504D 9BBB59 8064A2 4BACC6 F79646",
  "F2F2F2 7F7F7F DDD9C3 C6D9F0 DBE5F1 F2DCDB EAF1DD E5E0EC DBEEF3 FDE9D9",
  "D8D8D8 595959 C4BD97 8DB3E2 B8CCE4 E5B9B7 D7E3BC CCC1D9 B7DDE8 FBD5B5",
  "BFBFBF 3F3F3F 938953 548DD4 95B3D7 D99694 C3D69B B2A2C7 92CDDC FAC08F",
  "A5A5A5 262626 494429 17365D 366092 953734 76923C 5F497A 31859B E36C09",
  "808080 0D0D0D 1D1B10 0F243E 244061 632423 4F6128 3F3151 205867 974806",
];
const standard = ["C00000 FF0000 FFC000 FFFF00 92D050 00B050 00B0F0 0070C0 002060 7030A0"];
type Triple = [number, number, number];

function toHsl(rgb: Triple): Triple {
  const [r,g,b] = rgb.map(n => n / 255);
  const hi = Math.max(r,g,b), lo = Math.min(r,g,b), span = hi - lo, l = (hi + lo) / 2;
  if (!span) return [0, 0, l * 100];
  const sector = hi === r ? (g-b)/span : hi === g ? (b-r)/span + 2 : (r-g)/span + 4;
  return [(sector + 6) % 6 * 60, span / (1 - Math.abs(2*l - 1)) * 100, l * 100];
}
function toRgb([h,s,l]: Triple): Triple {
  const amplitude = Math.min(l, 100-l) * s / 100;
  const channel = (offset: number) => {
    const k = (offset + h / 30) % 12;
    return Math.round(255 * (l - amplitude * Math.max(-1, Math.min(k-3, 9-k, 1))) / 100);
  };
  return [channel(0), channel(8), channel(4)];
}
function parseHex(hex: string): Triple {
  const n = parseInt(hex.replace(/^#/, ""), 16);
  return [n >> 16, (n >> 8) & 255, n & 255];
}

function customColor(app: App, initial: string, apply: (color: string) => void) {
  const modal = new Modal(app);
  modal.titleEl.setText(t("colorCustom"));
  const body = modal.contentEl;
  body.classList.add("omni-custom-color");
  const card = body.createDiv({ cls: "omni-color-card" });
  card.createSpan({ text: t("colorLabel") });
  const spectrum = card.createDiv({ cls: "omni-spectrum" });
  const plane = spectrum.createDiv({ cls: "omni-hue" });
  const bar = spectrum.createDiv({ cls: "omni-lightness" });
  const mode = card.createEl("label", { text: t("colorMode") }).createEl("select", { cls: "dropdown" });
  for (const text of ["RGB", "HSL"]) mode.createEl("option", { text, value: text });
  const fields = [0,1,2].map(() => {
    const row = card.createEl("label");
    const label = row.createSpan();
    const input = row.createEl("input", { type: "number", attr: { min: "0", step: "1", required: "" } });
    return { label, input };
  });
  const hex = card.createEl("label", { text: "HEX" }).createEl("input", { type: "text", attr: { spellcheck: "false", maxlength: "7" } });
  const preview = body.createDiv({ cls: "omni-color-preview" });
  preview.createSpan({ text: t("colorNew") });
  const sample = preview.createDiv();
  sample.setCssProps({ "--omni-old": initial });
  preview.createSpan({ text: t("colorCurrent") });
  const actions = body.createDiv({ cls: "modal-button-container" });
  const ok = actions.createEl("button", { text: t("fxConfirm"), cls: "mod-cta" });
  actions.createEl("button", { text: t("hfCancel") }).onclick = () => modal.close();
  let rgb = parseHex(initial), hsl = toHsl(rgb), result = initial;
  function refresh(source?: HTMLInputElement) {
    const [h,s,l] = hsl;
    result = "#" + rgb.map(n => n.toString(16).padStart(2, "0")).join("").toUpperCase();
    sample.setCssProps({ "--omni-new": result });
    spectrum.setCssProps({ "--omni-x": `${h/3.6}%`, "--omni-y": `${100-s}%`, "--omni-l": `${100-l}%`, "--omni-mid": `hsl(${h} ${s}% 50%)` });
    const isRgb = mode.value === "RGB";
    fields.forEach(({ label, input }, i) => {
      label.setText(t((isRgb ? ["colorRed","colorGreen","colorBlue"] : ["colorHue","colorSat","colorLight"])[i]));
      input.max = isRgb ? "255" : i ? "100" : "360";
      if (input !== source) input.value = String(Math.round((isRgb ? rgb : hsl)[i]));
    });
    if (hex !== source) hex.value = result.slice(1);
    hex.removeAttribute("aria-invalid");
    ok.disabled = false;
  }
  mode.onchange = () => refresh();
  hex.oninput = () => {
    if (!/^#?[\da-f]{6}$/i.test(hex.value)) {
      hex.setAttribute("aria-invalid", "true");
      ok.disabled = true;
      return;
    }
    rgb = parseHex(hex.value);
    hsl = toHsl(rgb);
    refresh(hex);
  };
  fields.forEach(({ input }) => {
    input.oninput = () => {
      if (fields.some(f => !f.input.validity.valid)) { ok.disabled = true; return; }
      const values = fields.map(f => f.input.valueAsNumber) as Triple;
      if (mode.value === "RGB") { rgb = values; hsl = toHsl(rgb); }
      else { hsl = values; rgb = toRgb(hsl); }
      refresh(input);
    };
  });
  for (const el of [plane, bar]) {
    const move = (e: PointerEvent) => {
      const rect = el.getBoundingClientRect();
      const clamp = (v: number) => Math.min(1, Math.max(0, v));
      const y = 100 * (1 - clamp((e.clientY - rect.top) / rect.height));
      if (el === plane) hsl = [360 * clamp((e.clientX - rect.left) / rect.width), y, hsl[2]];
      else hsl[2] = y;
      rgb = toRgb(hsl);
      refresh();
    };
    el.onpointerdown = e => { el.setPointerCapture(e.pointerId); move(e); };
    el.onpointermove = e => { if (el.hasPointerCapture(e.pointerId)) move(e); };
  }
  ok.onclick = () => { modal.close(); apply(result); };
  card.onkeydown = e => { if (e.key === "Enter" && e.target !== mode) { e.preventDefault(); ok.click(); } };
  refresh();
  modal.open();
}

type PickerWindow = Window & { EyeDropper?: new () => { open(): Promise<{ sRGBHex: string }> } };

function drawColorIcon(button: HTMLButtonElement, icon: "text" | "fill" | "arrow") {
  const svg = button.createSvg("svg", { attr: {
    viewBox: icon === "arrow" ? "0 0 12 12" : "0 0 24 24", "aria-hidden": "true",
    fill: "none", stroke: "currentColor", "stroke-width": icon === "arrow" ? "1.5" : "1.8",
    "stroke-linecap": "round", "stroke-linejoin": "round",
  } });
  const paths = {
    text: "M4.5 17 11.3 3.8Q12 2.5 12.7 3.8L19.5 17M7 12.1H17",
    fill: "M3 12.5 12 3.5 20.5 12 12 20.5Q10.7 21.8 9.2 20.4L3 14.3Q2.2 13.4 3 12.5ZM3.1 12.5H20M4.5 2.3 12 9.8",
    arrow: "M2.5 4.5 6 8 9.5 4.5",
  };
  svg.createSvg("path", { attr: { d: paths[icon] } });
  if (icon === "fill") svg.createSvg("path", { attr: {
    d: "M21 16.2Q17 21.6 21 21.6Q25 21.6 21 16.2", fill: "currentColor", stroke: "none",
  } });
}

export function colorButton(parent: HTMLElement, app: App, fill: boolean, apply: (color?: string) => void) {
  const title = t(fill ? "sheetFill" : "sheetText");
  const split = parent.createDiv({ cls: "omni-color-split" });
  if (fill) split.dataset.omniFill = "1";
  let current: string | undefined = fill ? "#218542" : "#B1282D";
  const main = sheetButton(split, "", title, () => choose(current));
  drawColorIcon(main, fill ? "fill" : "text");
  function choose(color?: string) {
    current = color;
    main.setCssProps({ "--omni-swatch": current ?? "transparent" });
    parent.closest<HTMLElement>(":popover-open")?.hidePopover();
    apply(current);
  }
  main.setCssProps({ "--omni-swatch": current });
  paletteButton(split, app, fill ? "fill" : "text", () => current, choose);
}

/** Share the palette and custom picker while leaving the selected color with its owner. */
export function paletteButton(parent: HTMLElement, app: App, kind: "fill" | "text" | "style",
  current: () => string | undefined, apply: (color?: string) => void) {
  const style = kind === "style", fill = kind === "fill";
  const title = style ? t("colorCustom") : t(fill ? "sheetFill" : "sheetText");
  const trigger = sheetButton(parent, "", style ? title : t("colorChoose", title), () => {
    if (panel.matches(":popover-open")) { panel.hidePopover(); return; }
    for (const [button, value] of swatches) button.setAttribute("aria-pressed", String(value === current()));
    const rect = (style ? trigger : parent).getBoundingClientRect();
    const { clientWidth, clientHeight } = parent.ownerDocument.documentElement;
    panel.showPopover();
    const width = panel.offsetWidth, height = panel.offsetHeight;
    const left = style ? rect.right - width : rect.left;
    const x = Math.max(4, Math.min(left, clientWidth - width - 4));
    const below = rect.bottom + 3;
    const y = below + height <= clientHeight - 4 ? below : Math.max(4, rect.top - height - 3);
    panel.setCssProps({ "--omni-left": `${x}px`, "--omni-top": `${y}px` });
  });
  if (!style) drawColorIcon(trigger, "arrow");
  const panel = parent.createDiv({ cls: "omni-palette", attr: { role: "group", "aria-label": title } });
  panel.popover = "auto";
  trigger.popoverTargetElement = panel;
  trigger.setAttribute("aria-expanded", "false");
  panel.ontoggle = () => trigger.setAttribute("aria-expanded", String(panel.matches(":popover-open")));
  const swatches = new Map<HTMLButtonElement, string>();
  function close() {
    if (panel.matches(":popover-open")) panel.hidePopover();
    parent.closest<HTMLElement>(":popover-open")?.hidePopover();
  }
  function choose(color?: string) {
    if (!trigger.isConnected) return;
    close();
    apply(color?.toUpperCase());
  }
  function action(icon: string, label: string, run: () => void) {
    const button = sheetButton(panel, icon, label, run);
    button.createSpan({ text: label });
  }
  action(fill ? "ban" : "square", t(fill ? "colorNone" : "colorAuto"), () => choose());
  for (const [label, rows] of [["colorTheme", theme], ["colorStandard", standard]] as const) {
    panel.createDiv({ text: t(label) });
    const grid = panel.createDiv({ cls: "omni-swatches" });
    for (const row of rows) for (const value of row.split(" ")) {
      const color = "#" + value;
      const button = sheetButton(grid, "", color, () => choose(color));
      button.setCssProps({ "--omni-chip": color });
      swatches.set(button, color);
    }
  }
  action("palette", t("colorCustom"), () => { close(); customColor(app, current() ?? "#808080", choose); });
  action("pipette", t("colorPick"), () => {
    close();
    const Picker = (parent.ownerDocument.defaultView as PickerWindow | null)?.EyeDropper;
    if (!Picker) { new Notice(t("colorUnavailable")); return; }
    void new Picker().open().then(({ sRGBHex }) => choose(sRGBHex)).catch((error: unknown) => {
      if ((error as Error).name !== "AbortError") new Notice(t("colorUnavailable"));
    });
  });
  return trigger;
}
