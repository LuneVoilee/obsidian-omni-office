import { Modal, type App } from "obsidian";
import { getCurrentLanguage, t } from "../i18n";
import { functionCatalog, type FunctionEntry } from "./catalog";

const common = new Set([
  "SUM", "AVERAGE", "COUNT", "MAX", "MIN", "IF", "CONCAT", "ROUND", "SUMIF", "SUMIFS",
  "COUNTIF", "COUNTIFS", "IFERROR", "VLOOKUP", "XLOOKUP", "INDEX", "MATCH", "TODAY", "TEXTJOIN",
]);

export function showFunctionPicker(app: App, insert: (name: string) => void) {
  const modal = new Modal(app);
  modal.titleEl.setText(t("sheetFunctions"));
  const body = modal.contentEl;
  body.classList.add("omni-fx");
  const catalog = functionCatalog(getCurrentLanguage());
  const tabs = body.createDiv({ cls: "omni-fx-tabs" });
  const all = tabs.createEl("button", { text: t("fxAll") });
  const frequent = tabs.createEl("button", { text: t("fxCommon") });
  const search = body.createEl("label", { text: t("fxSearch") }).createEl("input", {
    type: "search", placeholder: t("fxPlaceholder"), attr: { autocomplete: "off" },
  });
  const category = body.createEl("label", { text: t("fxCategory") }).createEl("select", { cls: "dropdown" });
  const heading = body.createDiv();
  const list = body.createDiv({ cls: "omni-fx-list", attr: { role: "group", "aria-label": t("fxSelect") } });
  const detail = body.createDiv({ cls: "omni-fx-detail", attr: { "aria-live": "polite" } });
  const signature = detail.createEl("strong");
  const description = detail.createDiv();
  const actions = body.createDiv({ cls: "modal-button-container" });
  const confirm = actions.createEl("button", { text: t("fxConfirm"), cls: "mod-cta" });
  actions.createEl("button", { text: t("hfCancel") }).onclick = () => modal.close();

  let commonOnly = false;
  let selected: FunctionEntry | undefined;
  let active: HTMLButtonElement | undefined;
  function choose(button: HTMLButtonElement, entry: FunctionEntry) {
    active?.setAttribute("aria-pressed", "false");
    if (active) active.tabIndex = -1;
    active = button;
    active.tabIndex = 0;
    active.setAttribute("aria-pressed", "true");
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
    all.setAttribute("aria-pressed", String(!commonOnly));
    frequent.setAttribute("aria-pressed", String(commonOnly));
    const query = search.value.trim().toLowerCase();
    const matches = catalog.filter(entry => (!commonOnly || common.has(entry.name)) &&
      (category.selectedIndex === 0 || category.value === entry.category) && entry.keywords.includes(query));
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
      const button = list.createEl("button", { attr: { "aria-pressed": "false" } });
      button.createSpan({ text: entry.name });
      button.createSpan({ text: entry.category });
      button.tabIndex = -1;
      button.onclick = () => choose(button, entry);
      button.ondblclick = accept;
      if (!active) choose(button, entry);
    }
  }
  function switchTab(value: boolean) {
    commonOnly = value;
    category.empty();
    category.createEl("option", { text: t("fxAny"), value: "" });
    const entries = commonOnly ? catalog.filter(entry => common.has(entry.name)) : catalog;
    for (const name of new Set(entries.map(entry => entry.category))) {
      category.createEl("option", { text: name, value: name });
    }
    search.value = "";
    refresh();
    if (body.isConnected) search.focus();
  }
  all.onclick = () => switchTab(false);
  frequent.onclick = () => switchTab(true);
  category.onchange = search.oninput = refresh;
  confirm.onclick = accept;
  search.onkeydown = list.onkeydown = event => {
    if (event.isComposing || !active) return;
    if (event.key === "Enter") {
      event.preventDefault();
      accept();
    } else if (event.key === "ArrowDown" || event.key === "ArrowUp") {
      event.preventDefault();
      const next = event.key === "ArrowDown" ? active.nextElementSibling : active.previousElementSibling;
      if (next) {
        const button = next as HTMLButtonElement;
        button.click();
        button.scrollIntoView({ block: "nearest" });
        if (event.target !== search) button.focus();
      }
    }
  };
  switchTab(false);
  modal.open();
  search.focus();
  return modal;
}
