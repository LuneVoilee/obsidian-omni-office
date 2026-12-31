import { Modal, setIcon, type App } from "obsidian";
import { getCurrentLanguage, t } from "../i18n";
import { functionCatalog, type FunctionEntry } from "./catalog";

const commonNames = ["SUMIF", "MAX", "COUNT", "IF", "AVERAGE", "SUM", "TODAY"];
let pickerId = 0;

export function showFunctionPicker(app: App, insert: (name: string) => void) {
  const modal = new Modal(app);
  modal.titleEl.setText(t("sheetFunctions"));
  const body = modal.contentEl;
  body.classList.add("omni-fx");
  const catalog = functionCatalog(getCurrentLanguage());
  const byName = new Map(catalog.map(entry => [entry.name, entry]));
  const common = t("fxCommon"), all = t("fxAll");
  const groups = new Map<string, FunctionEntry[]>([
    [common, commonNames.flatMap(name => byName.get(name) ?? [])], [all, catalog],
  ]);
  for (const entry of catalog) {
    if (!groups.has(entry.category)) groups.set(entry.category, []);
    groups.get(entry.category)?.push(entry);
  }

  const id = `omni-fx-${++pickerId}`;
  const field = body.createEl("label", { cls: "omni-fx-field" });
  setIcon(field.createSpan(), "search");
  field.createSpan({ cls: "omni-fx-hidden", text: t("fxSearch") });
  const search = field.createEl("input", {
    type: "search", placeholder: t("fxPlaceholder"), attr: { autocomplete: "off" },
  });
  const panel = body.createDiv({ cls: "omni-fx-panel" });
  const categories = panel.createDiv({ cls: "omni-fx-categories" });
  const results = panel.createDiv({ cls: "omni-fx-results" });
  categories.createDiv({ text: t("fxCategory"), cls: "omni-fx-heading", attr: { id: `${id}-category` } });
  const heading = results.createDiv({ cls: "omni-fx-heading", attr: { id: `${id}-heading` } });
  // Refer to visible headings so Obsidian does not turn aria-label into a hover tooltip.
  const nav = categories.createDiv({ attr: { role: "listbox", "aria-labelledby": `${id}-category` } });
  const list = results.createDiv({ cls: "omni-fx-list", attr: { role: "listbox", "aria-labelledby": `${id}-heading` } });
  const footer = body.createDiv({ cls: "omni-fx-footer" });
  const description = footer.createDiv({ attr: { "aria-live": "polite" } });
  const actions = footer.createDiv({ cls: "modal-button-container" });
  const confirm = actions.createEl("button", { text: t("fxConfirm"), cls: "mod-cta" });
  actions.createEl("button", { text: t("hfCancel") }).onclick = () => modal.close();
  const signature = body.createDiv({ cls: "omni-fx-signature", attr: { "aria-live": "polite" } });

  let category = common;
  let selected: FunctionEntry | undefined;
  let active: HTMLElement | undefined;
  const links = new Map<string, HTMLElement>();
  function mark(row: HTMLElement, on: boolean) {
    row.setAttribute("aria-selected", String(on));
    row.tabIndex = on ? 0 : -1;
  }
  function choose(row: HTMLElement, entry: FunctionEntry) {
    if (active) mark(active, false);
    active = row;
    mark(row, true);
    selected = entry;
    signature.setText(entry.signature);
    description.setText(entry.description);
  }
  function accept() {
    if (!selected) return;
    modal.close();
    insert(selected.name);
  }
  function refresh() {
    const query = search.value.trim().toLowerCase();
    // Search the full catalog from the landing category. Clearing restores its curated order.
    const scope = query && category === common ? all : category;
    for (const [name, link] of links) mark(link, name === scope);
    const matches = (groups.get(scope) ?? []).filter(entry => entry.keywords.includes(query));
    const rank = (entry: FunctionEntry) => {
      const name = entry.name.toLowerCase();
      return name === query ? 0 : name.startsWith(query) ? 1 : name.includes(query) ? 2 : 3;
    };
    if (query) matches.sort((a, b) => rank(a) - rank(b));
    heading.setText(`${t("fxSelect")} (${matches.length})`);
    list.empty();
    list.scrollTop = 0;
    selected = active = undefined;
    confirm.disabled = !matches.length;
    signature.empty();
    description.empty();
    if (!matches.length) list.createDiv({ cls: "omni-fx-empty", text: t("fxEmpty") });
    for (const entry of matches) {
      const row = list.createDiv({ attr: { role: "option" } });
      row.createSpan({ text: entry.name });
      if (scope === common || scope === all) row.createSpan({ text: entry.category });
      mark(row, false);
      row.onclick = () => choose(row, entry);
      row.ondblclick = accept;
      if (!active) choose(row, entry);
    }
  }
  for (const name of groups.keys()) {
    const link = nav.createDiv({ text: name, attr: { role: "option" } });
    links.set(name, link);
    link.onclick = event => {
      category = name;
      if (name === common) search.value = "";
      refresh();
      if (event.detail) active?.focus({ preventScroll: true });
    };
  }
  search.oninput = refresh;
  confirm.onclick = accept;
  nav.onkeydown = search.onkeydown = list.onkeydown = event => {
    if (event.isComposing) return;
    const inNav = event.currentTarget === nav;
    const current = inNav ? nav.querySelector<HTMLElement>('[aria-selected="true"]') : active;
    if (!current) return;
    if (event.key === "Enter" || (event.key === " " && event.target !== search)) {
      event.preventDefault();
      if (inNav) active?.focus();
      else accept();
    } else if (event.key === "ArrowDown" || event.key === "ArrowUp") {
      event.preventDefault();
      const next = event.key === "ArrowDown" ? current.nextElementSibling : current.previousElementSibling;
      if (next) {
        const row = next as HTMLElement;
        row.click();
        row.scrollIntoView({ block: "nearest" });
        if (event.target !== search) row.focus();
      }
    }
  };
  refresh();
  modal.open();
  search.focus();
  return modal;
}
