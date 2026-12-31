import { Modal, Notice, setIcon, type App } from "obsidian";
import type { SheetData } from "../../vendor/office-suite/src/domain/spreadsheet";
import { getCurrentLanguage } from "../i18n";
import { colToLetter } from "./sheet-columns";
import { compare, display, passes, region, type Area, type Filter, type Level, type Rule } from "./sheet-data";
import type { SelectionGrid } from "./sheet-selection";
import { sheetButton, sheetMenu } from "./sheet-ui";

const tr = (zh: string, en: string) => getCurrentLanguage() === "zh" ? zh : en;
const direction = (desc: boolean) => desc ? tr("降序", "Descending") : tr("升序", "Ascending");
const address = (a: Area) => `${colToLetter(a.left + 1)}${a.top + 1}:${colToLetter(a.right + 1)}${a.bottom + 1}`;
const heading = (sheet: SheetData, a: Area, c: number) => display(sheet.cells[`${a.top},${c}`]) || colToLetter(c + 1);
const custom = () => tr("自定义排序", "Custom sort");
function check(parent: HTMLElement, label: string, checked: boolean) {
  const line = parent.createEl("label");
  const input = line.createEl("input", { type: "checkbox" });
  input.checked = checked;
  line.createSpan({ text: label });
  return input;
}
function footer(parent: HTMLElement, close: () => void, apply: () => void) {
  const actions = parent.createDiv({ cls: "omni-data-actions" });
  const ok = actions.createEl("button", { text: tr("确定", "OK"), cls: "mod-cta" });
  ok.onclick = apply;
  actions.createEl("button", { text: tr("取消", "Cancel") }).onclick = close;
  return ok;
}

export class DataTools {
  private toggle?: HTMLElement;
  private popup?: HTMLElement;
  private dialog?: Modal;
  private panelResize?: ResizeObserver;
  constructor(private app: App, private grid: SelectionGrid, private current: () => SheetData,
    private redraw: () => void, private sort: (area: Area, levels: Level[], header: boolean) => boolean) {
    grid.onFilter = filter => {
      this.panelResize?.disconnect(); this.popup?.remove();
      this.toggle?.setAttribute("aria-pressed", String(!!filter));
    };
    grid.decorate = (td, filter) => {
      const c = Number(td.dataset.col), active = filter.rules.has(c);
      const icon = active ? "filter" : filter.order?.col === c ? (filter.order.desc ? "arrow-down" : "arrow-up") : "chevron-down";
      const button = sheetButton(td, icon, `${tr("筛选", "Filter")} · ${heading(this.current(),filter,c)}`, () => this.panel(button, filter, c));
      button.classList.add("omni-filter-arrow");
      button.setAttribute("aria-pressed", String(active));
      button.onmousedown = button.ondblclick = e => e.stopPropagation();
      button.onkeydown = e => e.stopPropagation();
    };
  }

  dispose() { this.panelResize?.disconnect(); this.popup?.remove(); this.dialog?.close(); }

  build(group: HTMLElement) {
    group.classList.add("omni-data-tools");
    this.toggle = sheetButton(group, "filter", tr("筛选", "Filter"), () => this.toggleFilter());
    this.toggle.classList.add("omni-filter-toggle");
    const sort = sheetButton(group, "arrow-up-down", tr("排序", "Sort"), e => sheetMenu(e, menu => {
      this.addSortItems((label, icon, run) => menu.addItem(i => i.setTitle(label).setIcon(icon).onClick(run)));
    }));
    sort.setAttribute("aria-haspopup", "menu");
    for (const button of [this.toggle, sort]) button.createSpan({ text: button.title });
  }

  addSortItems(add: (label: string, icon: string, run: () => void) => void) {
    for (const desc of [false,true]) add(direction(desc), desc ? "arrow-down" : "arrow-up", () => this.choose(desc));
    add(custom(), "list-ordered", () => this.choose());
  }

  private range() {
    this.grid.commitEdit();
    const result = region(this.current(), this.grid.selectionRange);
    if (!result) new Notice(tr("请选择包含至少两行数据的区域。", "Select a range with at least two rows."));
    return result;
  }

  toggleFilter() {
    this.grid.commitEdit();
    const sheet = this.current();
    if (!this.grid.filters.delete(sheet)) {
      const result = this.range();
      if (!result) return;
      const { area } = result;
      if (sheet.merges?.some(m => m.startRow <= area.bottom && m.endRow >= area.top && (m.startRow !== m.endRow || m.startRow === area.top))) {
        new Notice(tr("请先取消标题行或跨行的合并单元格。", "Unmerge header and multi-row cells first."));
        return;
      }
      this.grid.filters.set(sheet, { ...area, rows: sheet.rowCount, cols: sheet.colCount, rules: new Map() });
      this.grid.selectHeaderCell(area.top, Math.max(area.left, Math.min(area.right, this.grid.activeCell.col)));
    }
    this.redraw();
    this.grid.selectCell(this.grid.activeCell.row, this.grid.activeCell.col, sheet);
  }

  private choose(desc?: boolean) {
    this.grid.commitEdit();
    const sheet = this.current(), filter = this.grid.filters.get(sheet);
    const { row, col } = this.grid.activeCell;
    const inside = filter && row >= filter.top && row <= filter.bottom && col >= filter.left && col <= filter.right;
    const result = inside ? { area: filter, narrow: undefined } : this.range();
    if (!result) return;
    const { area, narrow } = result;
    const key = Math.max(area.left, Math.min(area.right, col));
    if (desc == null || narrow) return this.sortDialog(area, key, narrow, desc);
    this.apply(area, [{ col: key, desc }], !!inside || this.hasHeader(area));
  }

  private hasHeader(a: Area) {
    const cells = this.current().cells;
    for (let c = a.left; c <= a.right; c++) {
      const cell = cells[`${a.top},${c}`];
      if (cell?.formula || (display(cell).trim() && Number.isFinite(Number(cell?.value)))) return false;
    }
    return true;
  }

  private apply(area: Area, levels: Level[], header: boolean) {
    if (!this.sort(area, levels, header)) return false;
    const filter = this.grid.filters.get(this.current());
    if (area === filter) filter.order = levels[0];
    this.redraw();
    return true;
  }

  private sortDialog(area: Area, col: number, narrow?: Area, desc = false) {
    const sheet = this.current(), modal = this.dialog = new Modal(this.app);
    modal.onClose = () => { this.dialog = undefined; };
    modal.titleEl.setText(custom());
    const root = modal.contentEl.createDiv({ cls: "omni-sort-dialog" });
    const expand = narrow && check(root, `${tr("扩展选定区域", "Expand selection")} (${address(narrow)} → ${address(area)})`, true);
    const header = check(root, tr("数据包含标题", "My data has headers"), area === this.grid.filters.get(sheet) || this.hasHeader(area));
    header.disabled = area === this.grid.filters.get(sheet);
    const levels = [{ col, desc }];
    const list = root.createDiv({ cls: "omni-sort-levels" });
    const add = root.createEl("button", { text: tr("＋ 添加条件", "+ Add level") });
    const range = () => narrow && !expand?.checked ? narrow : area;
    const ok = footer(root, () => modal.close(), () => {
      if (sheet === this.current() && this.apply(range(),levels,header.checked)) modal.close();
    });
    const render = () => {
      const a = range();
      list.empty();
      list.createDiv({ cls: "omni-sort-range", text: `${tr("排序区域", "Range")}  ${address(a)}` });
      levels.forEach((level,i) => {
        const row = list.createDiv({ cls: "omni-sort-row" });
        row.createSpan({ text: i ? tr("次要关键字", "Then by") : tr("主要关键字", "Sort by") });
        const key = row.createEl("select", { attr: { "aria-label": tr("关键字", "Column") } });
        for (let c = a.left; c <= a.right; c++) {
          const letter = colToLetter(c+1), label = heading(sheet,a,c);
          const opt = key.createEl("option", { text: header.checked && label !== letter ? `${letter} · ${label}` : letter, value: String(c) });
          opt.value = String(c);
          opt.selected = c === level.col;
          opt.disabled = levels.some(l => l !== level && l.col === c);
        }
        key.onchange = () => { level.col = +key.value; render(); };
        const order = row.createEl("select", { attr: { "aria-label": tr("次序", "Order") } });
        for (const d of [false,true]) order.createEl("option", { text: direction(d) }).selected = level.desc === d;
        order.onchange = () => { level.desc = !!order.selectedIndex; };
        for (const step of [-1,1]) sheetButton(row, step < 0 ? "arrow-up" : "arrow-down", step < 0 ? tr("上移", "Move up") : tr("下移", "Move down"), () => {
          levels.splice(i + step,0,...levels.splice(i,1)); render();
        }).disabled = !levels[i + step];
        sheetButton(row, "trash-2", tr("删除条件", "Delete level"), () => { levels.splice(i,1); render(); }).disabled = levels.length === 1;
      });
      add.disabled = levels.length >= a.right - a.left + 1;
      ok.disabled = a.bottom <= a.top + Number(header.checked);
    };
    add.onclick = () => {
      let c = range().left;
      while (levels.some(l => l.col === c)) c++;
      levels.push({ col: c, desc: false }); render();
    };
    if (expand) expand.onchange = () => { levels.splice(1); levels[0].col = col; render(); };
    header.onchange = render;
    render(); modal.open();
  }
  private panel(anchor: HTMLElement, filter: Filter, col: number) {
    this.panelResize?.disconnect(); this.popup?.remove();
    const sheet = this.current(), doc = anchor.ownerDocument;
    const root = this.popup = doc.body.createDiv({ cls: "omni-filter-panel" });
    root.popover = "auto";
    root.setAttribute("role", "dialog");
    root.setAttribute("aria-label", heading(sheet,filter,col));
    const bounds = anchor.closest("td") ?? anchor;
    const position = () => {
      if (!root.isConnected) return;
      const cell = bounds.getBoundingClientRect(), viewport = doc.documentElement;
      const width = root.offsetWidth, height = root.offsetHeight;
      const right = cell.right + 4, left = cell.left - width - 4;
      const x = right + width <= viewport.clientWidth - 4 ? right : left >= 4 ? left : viewport.clientWidth - width - 4;
      root.setCssStyles({ left: `${Math.max(4,x)}px`, top: `${Math.max(4, Math.min(cell.bottom + 2,viewport.clientHeight-height-4))}px` });
    };
    const resize = this.panelResize = new ResizeObserver(() => {
      if (!root.isConnected || !anchor.isConnected) { resize.disconnect(); root.remove(); return; }
      position();
    });
    const close = () => { resize.disconnect(); root.remove(); this.popup = undefined; anchor.focus({ preventScroll: true }); };
    root.ontoggle = () => { if (!root.matches(":popover-open")) { resize.disconnect(); root.remove(); if (this.popup === root) this.popup = undefined; } };
    const commit = (rule?: Rule, all = false) => {
      close();
      if (this.grid.filters.get(this.current()) !== filter) return;
      if (all) filter.rules.clear();
      else if (rule) filter.rules.set(col,rule);
      else filter.rules.delete(col);
      this.redraw();
    };
    const title = root.createDiv({ cls: "omni-filter-title" });
    title.createSpan({ text: `${colToLetter(col + 1)} · ${heading(sheet,filter,col)}` });
    const count = title.createSpan({ attr: { "aria-live": "polite" } });
    const bar = root.createDiv({ cls: "omni-filter-sort" });
    for (const desc of [false,true]) {
      const b = sheetButton(bar, "", direction(desc), () => {
        close(); this.apply(filter,[{ col, desc }],true);
      });
      const icon = b.createSvg("svg", { attr: { viewBox: "0 0 18 18", "aria-hidden": "true" } });
      icon.createSvg("path", { attr: {
        d: desc ? "M4 2V16M1 13L4 16L7 13M9 4H17M9 9H15M9 14H12" : "M4 16V2M1 5L4 2L7 5M9 4H12M9 9H15M9 14H17",
        stroke: "currentColor", "stroke-width": "1.6", fill: "none", "stroke-linecap": "round", "stroke-linejoin": "round",
      } });
      b.createSpan({ text: direction(desc) });
      b.setAttribute("aria-pressed", String(filter.order?.col === col && filter.order.desc === desc));
    }
    sheetButton(bar, "list-ordered", custom(), () => { close(); this.sortDialog(filter,col); });
    const rule = filter.rules.get(col);
    const line = root.createDiv({ cls: "omni-filter-mode" });
    const picker = line.createDiv();
    const mode = picker.createEl("select", { attr: { "aria-label": tr("筛选条件", "Filter condition") } });
    setIcon(picker.createSpan(), "chevron-down");
    if (rule) line.createEl("button", { text: tr("清除此列", "Clear column"), cls: "omni-clear-filter" }).onclick = () => commit();
    for (const [value,zh,en] of [["","按值筛选","Filter by value"],["contains","包含","Contains"],["excludes","不包含","Does not contain"],["starts","开头是","Begins with"],["ends","结尾是","Ends with"],["eq","等于","Equals"],["ne","不等于","Does not equal"],["gt","大于","Greater than"],["ge","大于或等于","Greater than or equal"],["lt","小于","Less than"],["le","小于或等于","Less than or equal"]]) {
      mode.createEl("option", { text: tr(zh,en) }).value = value;
    }
    mode.value = rule?.op ?? "";
    const field = root.createDiv({ cls: "omni-filter-search" });
    setIcon(field.createSpan(), "search");
    const search = field.createEl("input", { type: "search" });
    search.value = rule?.term ?? "";
    const frequency = new Map<string, number>();
    for (let r = filter.top+1; r <= filter.bottom; r++) {
      if (!passes(sheet,filter,r,col)) continue;
      const v = display(sheet.cells[`${r},${col}`]);
      frequency.set(v, (frequency.get(v) ?? 0) + 1);
    }
    const values = new Set(frequency.keys());
    const sorted = [...values].sort((a,b) => !a || !b ? Number(!a)-Number(!b) : compare(a,b));
    let selected = new Set(rule?.values ?? values), matches = sorted;
    let changed = false;
    const checks = root.createDiv({ cls: "omni-filter-checks" });
    const all = check(checks,tr("全选", "Select all"),true);
    const list = checks.createDiv({ cls: "omni-filter-values" });
    const ok = footer(root, close, () => {
      if (mode.value) commit({ op: mode.value, term: search.value });
      else if (!changed && rule?.values) close();
      else commit(sorted.every(v => selected.has(v)) ? undefined : { values: selected });
    });
    if (filter.rules.size > 1 || (!rule && filter.rules.size)) {
      const reset = root.lastElementChild!.createEl("button", { text: tr("清除全部", "Clear all"), cls: "omni-reset-filter" });
      reset.onclick = () => commit(undefined,true);
    }
    const update = () => {
      const n = matches.reduce((total,v) => total + Number(selected.has(v)),0);
      all.checked = n > 0 && n === matches.length;
      all.indeterminate = n > 0 && !all.checked;
      all.disabled = !matches.length;
      ok.disabled = !!mode.value && !search.value;
      let hits = 0;
      if (!mode.value) {
        for (const v of selected) hits += frequency.get(v) ?? 0;
      } else if (search.value) {
        const preview = { ...filter, rules: new Map(filter.rules) };
        preview.rules.set(col, { op: mode.value, term: search.value });
        for (let r = filter.top + 1; r <= filter.bottom; r++) if (passes(sheet,preview,r)) hits++;
      }
      count.setText(ok.disabled ? "" : `${hits} / ${filter.bottom - filter.top} ${tr("行", "rows")}`);
    };
    const draw = () => {
      search.placeholder = mode.value ? tr("输入条件值", "Enter a value") : tr("搜索", "Search");
      checks.hidden = !!mode.value;
      list.empty();
      let count = 0;
      const more = () => {
        for (const v of matches.slice(count,count + 100)) {
          const input = check(list, v || tr("(空白)", "(Blanks)"),selected.has(v));
          input.parentElement?.createSpan({ cls: "omni-filter-frequency", text: String(frequency.get(v)) });
          input.onchange = () => { changed = true; if (input.checked) selected.add(v); else selected.delete(v); update(); };
          count++;
        }
      };
      more();
      list.onscroll = () => { if (list.scrollTop + list.clientHeight >= list.scrollHeight - 40) more(); };
      if (!matches.length) list.createDiv({ text: tr("无匹配项", "No matches") });
      update();
    };
    all.onchange = () => { changed = true; selected = new Set(all.checked ? matches : []); draw(); };
    search.oninput = () => {
      if (mode.value) { update(); return; }
      changed = true;
      const term = search.value.toLocaleLowerCase();
      matches = sorted.filter(v => (v || tr("(空白)", "(Blanks)")).toLocaleLowerCase().includes(term));
      selected = new Set(matches); draw();
    };
    mode.onchange = () => { changed = true; search.value = ""; matches = sorted; selected = new Set(values); draw(); search.focus(); };
    root.onkeydown = e => {
      if (e.isComposing) return;
      if (e.key === "Enter" && e.target === search) { e.preventDefault(); ok.click(); }
      if (e.key === "Escape") { e.preventDefault(); close(); }
    };
    draw(); root.showPopover(); position();
    resize.observe(root);
    resize.observe(doc.documentElement);
    search.focus({ preventScroll: true });
  }
}
