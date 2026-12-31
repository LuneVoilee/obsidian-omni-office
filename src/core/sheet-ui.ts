import { Menu, setIcon } from "obsidian";
import { t } from "../i18n";

/** Only the editor path installs delegates into Office Suite's buildUI.
 * The read-only grid receives just the requested coordinate headings. */
type GridMode = { mode: "embed"; showAxes: boolean } | { mode: "editor"; install: () => void };
export function mountGridChrome(options: GridMode) {
  if (options.mode === "embed") return { axes: options.showAxes };
  options.install();
  return { axes: true };
}

export function styleEditorButton(button: HTMLButtonElement, icon: string, label: string) {
  button.classList.add("omni-sheet-button");
  button.type = "button";
  button.setAttribute("aria-label", label);
  button.title = label;
  if (icon) {
    button.empty();
    setIcon(button, icon);
  }
}

export function sheetButton(parent: HTMLElement, icon: string, label: string, run: (e: MouseEvent) => void) {
  const button = parent.createEl("button");
  styleEditorButton(button, icon, label);
  button.onclick = event => {
    event.preventDefault();
    event.stopPropagation();
    run(event);
  };
  return button;
}

export function sheetMenu(event: MouseEvent, populate: (menu: Menu) => void) {
  const menu = new Menu();
  populate(menu);
  const rect = (event.currentTarget as HTMLElement).getBoundingClientRect();
  menu.showAtPosition({ x: rect.left, y: rect.bottom });
}

export function embedDirectory(parent: HTMLElement, names: string[], active: number, select: (index: number) => void, track: (menu: Menu) => void) {
  const button = sheetButton(parent, "", t("sheetDirectory"), event => {
    sheetMenu(event, menu => {
      track(menu);
      names.forEach((name, i) => {
        menu.addItem(item => item.setTitle(name).setChecked(active === i).onClick(() => select(i)));
      });
    });
  });
  button.classList.add("omni-sheet-directory");
  button.createSpan({ text: names[active] });
  setIcon(button.createSpan(), "chevron-down");
  button.setAttribute("aria-label", `${t("sheetDirectory")} · ${names[active]}`);
  return button;
}
