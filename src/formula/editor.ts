import { showSheetDeleteDialog } from "../core/sheet-delete";
import { Notice, type App } from "obsidian";
import { HyperFormula } from "hyperformula";
import { t } from "../i18n";
import { functions, normalize, quoted } from "./compat";
import { rectangle, references } from "./ooxml";
import {
  coordToA1,
  type CellCoord,
} from "../../vendor/office-suite/src/domain/spreadsheet/models/coordinates";
import type { WorkbookData } from "../../vendor/office-suite/src/domain/spreadsheet/models/workbook";

export class Feedback {
  onDiskChanged?: () => void;
  private times = new Map<string, number>();
  warn(message: string): false {
    if (this.onDiskChanged && message.endsWith("(DISK_CHANGED)")) {
      this.onDiskChanged();
      return false;
    }
    const now = Date.now();
    for (const [k, time] of this.times) if (now - time >= 1500) this.times.delete(k);
    if (!this.times.has(message)) {
      this.times.set(message, now);
      new Notice(message);
    }
    return false;
  }
}
export function confirmDelete(app: App, name: string, remove: () => void) {
  showSheetDeleteDialog(app, {
    title: t("hfDelete", name),
    description: t("hfDeleteInfo", name),
    cancel: t("hfCancel"),
    confirm: t("hfConfirm"),
  }, remove);
}
export function acceptsReference(text: string, pos: number, end = pos) {
  const left = text.slice(0, pos).replace(quoted, "X");
  return (
    left.startsWith("=") &&
    !/["']/.test(left) &&
    /[=(,;:+\-*/^&<>]\s*$/.test(left) &&
    /^\s*(?:$|[),;+\-*/^&<>%])/.test(text.slice(end))
  );
}
export function incomplete(value: string) {
  if (!value.startsWith("=")) return false;
  const text = normalize(value).replace(quoted, "X");
  let depth = 0;
  for (const ch of text) {
    if (ch === "(") depth++;
    if (ch === ")" && --depth < 0) return true;
  }
  return (
    !!depth ||
    /(?:^=|[,(+*/^&-])\s*[*^/]|\d\s+\d/.test(text) ||
    /["']/.test(text) ||
    /[=,(;:+\-*/^&<>]\s*$/.test(text) ||
    /[+\-*/^&<>]\s*\)/.test(text)
  );
}
function cycle(text: string) {
  return text.replace(
    /(\$?)([a-z]+)(\$?)(\d+)/gi,
    (_, x: string, c: string, y: string, r: string) =>
      `${(x === y && !x) || (!x && y) ? "$" : ""}${c}${x === y ? "$" : ""}${r}`,
  );
}
interface Pick {
  start: CellCoord;
  sheet: number;
  head: string;
  tail: string;
  end: number;
}
interface Controls {
  book: WorkbookData;
  active: () => CellCoord;
  canWrite: () => boolean;
  select: (idx: number, coord: CellCoord) => void;
  change: (text: string) => void;
  cancel: () => void;
  commit: () => void;
  invalid: () => void;
  valid: (text: string) => boolean;
}
export class FormulaTools {
  private input: HTMLInputElement;
  private bar: HTMLInputElement;
  private inline: HTMLInputElement;
  private layer: HTMLElement;
  private wrap: HTMLElement;
  private resize?: ResizeObserver;
  private menu: HTMLElement;
  private hint: HTMLElement;
  private origin?: { index: number; cell: CellCoord };
  private drag?: Pick;
  // Keep the last inserted span replaceable after mouseup until the user edits or moves the caret.
  private picked?: Pick;
  private active = 0;
  private composing = false;
  private abort = new AbortController();
  private get caret() {
    return this.input.selectionStart ?? this.input.value.length;
  }
  constructor(
    private root: HTMLElement,
    private controls: Controls,
  ) {
    const input = (this.bar = this.input = root.querySelector<HTMLInputElement>(".sheet-formula-input")!);
    const wrap = root.querySelector<HTMLElement>(".sheet-formula-input-wrap")!;
    this.wrap = wrap;
    // Keep the input alive when the virtual grid replaces its table.
    this.layer = root.createDiv({ cls: "omni-cell-draft" });
    this.layer.hidden = true;
    this.inline = this.layer.createEl("input", { type: "text", cls: "sheet-cell-editor" });
    this.inline.setAttribute("aria-label", t("hfSearch"));
    this.menu = wrap.createDiv({ cls: "omni-formula-list" });
    this.menu.hidden = true;
    input.setAttribute("aria-label", t("hfSearch"));
    this.hint = wrap.createSpan({ cls: "omni-formula-hint" });
    const fx = root.querySelector<HTMLElement>(".sheet-fx-symbol");
    if (fx) {
      fx.setAttribute("title", t("hfSearch"));
      fx.onmousedown = (e) => {
        e.preventDefault();
        if (controls.canWrite()) {
          input.focus();
          this.search(true);
        }
      };
    }
    const opts = { capture: true, signal: this.abort.signal };
    for (const field of [input, this.inline]) {
      field.addEventListener("focus", () => {
        this.input = field;
        this.anchorTools();
        if (this.origin) this.search();
      }, opts);
      field.addEventListener("selectionchange", () => {
        if (this.input === field) this.syncPointer();
      }, opts);
      field.addEventListener("compositionstart", () => {
        this.composing = true;
        this.syncPointer();
      }, opts);
      field.addEventListener("compositionend", () => {
        this.composing = false;
        this.search();
      }, opts);
      field.addEventListener("beforeinput", (e) => {
        if (!controls.canWrite()) e.preventDefault();
      }, opts);
      field.addEventListener("input", () => {
        this.picked = undefined;
        if (field === this.inline) controls.change(field.value);
        this.mirror();
        if (!this.composing) this.search();
      }, opts);
      field.addEventListener("mousedown", () => { this.picked = undefined; }, opts);
      field.addEventListener("keydown", (e) => this.key(e), opts);
      field.addEventListener("blur", (e) => {
        this.root.removeClass("omni-picking");
        this.menu.hidden = true;
        // Moving between editors must bypass the formula bar's native blur commit.
        if (e.relatedTarget === input || e.relatedTarget === this.inline) {
          e.stopImmediatePropagation();
        } else if (field === this.inline && this.origin) controls.commit();
      }, opts);
    }
    root.addEventListener("dblclick", (e) => {
      if (!(e.target as HTMLElement).closest("td.sheet-cell")) return;
      e.preventDefault();
      e.stopImmediatePropagation();
      if (!this.currentPick) this.openCell();
    }, opts);
    root.addEventListener("keydown", (e) => {
      if (!(e.target as HTMLElement).classList.contains("sheet-grid-container") || e.isComposing ||
          e.ctrlKey || e.metaKey || e.altKey || (e.key !== "F2" && e.key.length !== 1)) return;
      e.preventDefault();
      e.stopImmediatePropagation();
      this.openCell(e.key === "F2" ? undefined : e.key);
    }, opts);
    this.resize = new ResizeObserver(() => this.position());
    this.resize.observe(root);
    root.addEventListener("scroll", (e) => {
      if (this.origin && (e.target as HTMLElement).classList?.contains("sheet-grid-container")) {
        // Virtualized grids replace the visible cells in their scroll handler.
        queueMicrotask(() => { this.position(); this.highlight(); });
      }
    }, opts);
    root.addEventListener("mousedown", (e) => this.pointer(e, false), opts);
    root.addEventListener(
      "mouseover",
      (e) => {
        if (this.drag) this.pointer(e, true);
      },
      opts,
    );
    root.ownerDocument.addEventListener(
      "mouseup",
      () => {
        this.drag = undefined;
      },
      opts,
    );
    root.ownerDocument.defaultView?.addEventListener(
      "blur",
      () => {
        this.drag = undefined;
      },
      opts,
    );
  }
  private openCell(first?: string) {
    if (!this.controls.canWrite()) return;
    this.begin();
    this.inline.value = first ?? this.bar.value;
    this.position();
    this.inline.focus({ preventScroll: true });
    if (first !== undefined) this.insert(first);
    else {
      const end = this.inline.value.length;
      this.inline.setSelectionRange(end, end);
      this.search();
    }
  }
  private anchorTools() {
    const parent = this.input === this.inline ? this.layer : this.wrap;
    if (this.menu.parentElement !== parent) parent.append(this.menu, this.hint);
  }
  private mirror() {
    const other = this.input === this.inline ? this.bar : this.inline;
    other.value = this.input.value;
    other.setSelectionRange?.(this.caret, this.input.selectionEnd ?? this.caret);
    this.position();
  }
  private position() {
    if (!this.origin) return;
    const { index, cell } = this.origin;
    const grid = this.root.querySelector<HTMLElement>(".sheet-grid-container");
    const td = grid?.querySelector(`td[data-row="${cell.row}"][data-col="${cell.col}"]`);
    const rect = td?.getBoundingClientRect(), bounds = grid?.getBoundingClientRect();
    if (index !== this.controls.book.activeSheetIndex || !rect || !bounds ||
        rect.bottom <= bounds.top || rect.top >= bounds.bottom || rect.right <= bounds.left || rect.left >= bounds.right) {
      if (this.input === this.inline) this.bar.focus({ preventScroll: true });
      this.layer.hidden = true;
      return;
    }
    const root = this.root.getBoundingClientRect();
    this.layer.hidden = false;
    this.layer.setCssStyles({
      left: `${rect.left - root.left - this.root.clientLeft}px`,
      top: `${rect.top - root.top - this.root.clientTop}px`,
      width: `${Math.min(bounds.right - rect.left, Math.max(rect.width, this.inline.value.length * 9 + 18))}px`,
      height: `${rect.height}px`,
    });
    this.layer.toggleClass("is-above", bounds.bottom - rect.bottom < 250 && rect.top - bounds.top > bounds.bottom - rect.bottom);
    this.layer.toggleClass("is-right", bounds.right - rect.left < 365);
  }
  destroy() {
    this.root.removeClass("omni-picking");
    this.resize?.disconnect();
    this.abort.abort();
    this.drag = this.picked = undefined;
    this.origin = undefined;
  }
  update(cached: boolean) {
    if (!this.origin) this.hint.textContent = cached ? t("hfCached") : "";
  }
  begin() {
    if (this.origin) return;
    this.origin = { index: this.controls.book.activeSheetIndex, cell: { ...this.controls.active() } };
    this.mirror();
    this.syncPointer();
  }
  get editing() {
    return !!this.origin;
  }
  private get currentPick() {
    return this.picked && this.caret === this.picked.end && this.input.selectionEnd === this.caret
      ? this.picked : undefined;
  }
  private get canPoint() {
    return !!this.currentPick || acceptsReference(this.input.value, this.caret, this.input.selectionEnd ?? this.caret);
  }
  get picking() {
    return !!this.origin && this.canPoint;
  }
  private syncPointer() {
    this.root.toggleClass("omni-picking", !this.composing && this.input.ownerDocument.activeElement === this.input && this.picking);
  }
  finish(cancel = false) {
    this.root.removeClass("omni-picking");
    const saved = this.origin;
    this.origin = undefined;
    this.drag = this.picked = undefined;
    this.menu.hidden = true;
    this.input = this.bar;
    this.anchorTools();
    this.layer.hidden = true;
    this.composing = false;
    this.hint.textContent = "";
    this.root.querySelectorAll<HTMLElement>(".omni-reference").forEach((el) => {
      el.classList.remove("omni-reference");
      delete el.dataset.omniRef;
      delete el.dataset.omniEdges;
    });
    if (saved && (cancel || saved.index !== this.controls.book.activeSheetIndex))
      this.controls.select(saved.index, saved.cell);
  }
  insert(value: string, pos = value.length) {
    this.picked = undefined;
    this.begin();
    this.input.value = value;
    this.input.focus();
    this.input.setSelectionRange?.(pos, pos);
    this.mirror();
    this.controls.change(value);
    this.search();
  }
  private key(e: KeyboardEvent) {
    const stop = () => {
      e.preventDefault();
      e.stopImmediatePropagation();
    };
    if (this.composing || e.isComposing) {
      e.stopImmediatePropagation();
      return;
    }
    const items = Array.from(this.menu.querySelectorAll("button"));
    if (!this.menu.hidden && items.length) {
      if (e.key === "ArrowUp" || e.key === "ArrowDown") {
        stop();
        this.active = (this.active + (e.key === "ArrowDown" ? 1 : -1) + items.length) % items.length;
        items.forEach((b, i) => b.classList.toggle("is-active", i === this.active));
        items[this.active].scrollIntoView({ block: "nearest" });
        return;
      }
      if (e.key === "Tab" || e.key === "Enter") {
        stop();
        items[this.active].click();
        return;
      }
    }
    if (e.key === "Escape") {
      stop();
      this.controls.cancel();
      this.finish(true);
      this.root.querySelector<HTMLElement>(".sheet-grid-container")?.focus();
      return;
    }
    if (e.key === ")" && this.currentPick && this.input.value[this.caret] === ")") {
      stop();
      const next = this.caret + 1;
      this.picked = undefined;
      this.input.setSelectionRange(next, next);
      this.search();
      return;
    }
    if (e.key === "Enter" && this.currentPick) {
      const value = this.input.value;
      const plain = value.replace(quoted, "");
      const missing = plain.split("(").length - plain.split(")").length;
      if (missing > 0 && this.caret === value.length) {
        const closed = value + ")".repeat(missing);
        if (this.controls.valid(closed)) this.insert(closed);
      }
    }
    if ((e.key === "Enter" || e.key === "Tab") && !this.controls.valid(this.input.value)) {
      stop();
      this.controls.invalid();
      return;
    }
    if (this.input === this.inline && (e.key === "Enter" || e.key === "Tab")) {
      stop();
      this.controls.commit();
      const grid = this.root.querySelector<HTMLElement>(".sheet-grid-container");
      grid?.focus({ preventScroll: true });
      grid?.dispatchEvent(new KeyboardEvent("keydown", { key: e.key, shiftKey: e.shiftKey }));
      return;
    }
    if (e.key === "F4" && this.controls.canWrite()) {
      stop();
      const pos = this.caret,
        left = this.input.value.slice(0, pos),
        ref = left.match(/(?<![\w.])\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?$/i)?.[0];
      if (ref && left.startsWith("=")) {
        const head = left.slice(0, -ref.length) + cycle(ref);
        const pick = this.currentPick;
        this.insert(head + this.input.value.slice(pos), head.length);
        if (pick) this.picked = { ...pick, end: head.length };
        this.syncPointer();
      }
    }
  }
  private search(all = false) {
    const input = this.input,
      book = this.controls.book,
      left = input.value.slice(0, this.caret),
      prefix = left.match(/[\p{L}_.][\p{L}\d_.]*$/u)?.[0] ?? "";
    this.syncPointer();
    this.highlight();
    this.menu.empty();
    this.menu.hidden = true;
    this.active = 0;
    const fn = left.match(/([A-Z.]+)\([^()]*$/i)?.[1]?.toUpperCase();
    const spec = fn ? HyperFormula.getFunctionPlugin(fn)?.implementedFunctions[fn] : undefined;
    this.hint.textContent = spec
      ? `${fn}(${spec.parameters?.map((p) => p.argumentType).join(", ") ?? ""}${spec.repeatLastArgs ? ", …" : ""})`
      : "";
    if (!all && (!prefix || !acceptsReference(left.slice(0, -prefix.length), left.length - prefix.length)))
      return;
    const options = new Map<string, string>();
    for (const name of functions) if (!name.startsWith("HF.")) options.set(name, "");
    for (const scope of [undefined, book.activeSheetIndex])
      for (const n of book.definedNames ?? []) {
        if (n.localSheetId === scope && !n.hidden && !n.unsupported && !/^_xlnm\./i.test(n.name))
          options.set(n.name, scope === undefined ? t("hfWorkbook") : book.sheets[scope].name);
      }
    const rank = (name: string, scope: string) =>
      name.toUpperCase() === prefix.toUpperCase() ? 0 : scope ? 1 : 2;
    for (const [name, scope] of [...options].sort(
      ([a, x], [b, y]) => rank(a, x) - rank(b, y) || a.localeCompare(b),
    )) {
      if (!all && !name.toUpperCase().startsWith(prefix.toUpperCase())) continue;
      const button = this.menu.createEl("button", {
        text: scope ? `${name} · ${scope}` : name,
        cls: this.menu.hidden ? "is-active" : "",
      });
      this.menu.hidden = false;
      button.onmousedown = (e) => e.preventDefault();
      button.onclick = () => {
        const append = all && acceptsReference(input.value, this.caret);
        const before = all ? (append ? left : "=") : left.slice(0, -prefix.length),
          after = all && !append ? "" : input.value.slice(this.caret);
        this.insert(
          before + name + (scope ? "" : "()") + after,
          before.length + name.length + (scope ? 0 : 1),
        );
        this.menu.hidden = true;
      };
    }
  }
  private pointer(e: MouseEvent, moving: boolean) {
    if ((!moving && e.button !== 0) || this.composing) return;
    // A selection in an existing formula can be replaced without a preceding input event.
    if (!this.origin && !moving && this.input.ownerDocument.activeElement === this.input &&
      (e.target as HTMLElement).closest("td.sheet-cell, .sheet-tab") && this.canPoint && this.controls.canWrite())
      this.begin();
    if (!this.origin) return;
    const target = e.target as HTMLElement,
      td = target.closest<HTMLElement>("td.sheet-cell");
    if (!moving && target.closest(".sheet-tab") && this.picking) {
      if (this.input === this.inline) {
        this.mirror();
        this.bar.focus({ preventScroll: true });
        this.layer.hidden = true;
      }
      e.preventDefault();
      return;
    }
    if (!td) return;
    if (!moving && !this.picking) {
      if (!this.controls.valid(this.input.value)) {
        e.preventDefault();
        e.stopImmediatePropagation();
        this.controls.invalid();
        return;
      }
      const index = this.controls.book.activeSheetIndex;
      const point = { row: Number(td.dataset.row), col: Number(td.dataset.col) };
      this.controls.commit();
      if (!td.isConnected) {
        e.preventDefault();
        e.stopImmediatePropagation();
        this.controls.select(index, point);
        this.root.querySelector<HTMLElement>(".sheet-grid-container")?.focus();
      }
      return;
    }
    e.preventDefault();
    e.stopImmediatePropagation();
    const point = { row: Number(td.dataset.row), col: Number(td.dataset.col) };
    const book = this.controls.book;
    if (!moving) {
      const previous = this.currentPick;
      const append = previous && (e.ctrlKey || e.metaKey);
      const extend = previous && !append && e.shiftKey && previous.sheet === book.activeSheetIndex;
      this.drag = {
        start: extend ? previous.start : point,
        sheet: book.activeSheetIndex,
        head: append ? this.input.value.slice(0, this.caret) + "," : previous?.head ?? this.input.value.slice(0, this.caret),
        tail: this.input.value.slice(this.input.selectionEnd ?? this.caret),
        end: this.caret,
      };
    }
    const pick = this.drag;
    if (!pick) return;
    const { start, head, tail } = pick;
    const prefix =
      this.origin.index === book.activeSheetIndex
        ? ""
        : `'${book.sheets[book.activeSheetIndex].name.replace(/'/g, "''")}'!`;
    const first = coordToA1(Math.min(start.row, point.row), Math.min(start.col, point.col)),
      last = coordToA1(Math.max(start.row, point.row), Math.max(start.col, point.col));
    const range = first === last ? first : `${first}:${last}`,
      text = head + prefix + range;
    this.insert(text + tail, text.length);
    pick.end = text.length;
    this.picked = pick;
    this.syncPointer();
  }
  private highlight() {
    if (!this.origin) return;
    const book = this.controls.book,
      sheet = book.sheets[book.activeSheetIndex];
    if (!this.input.value.startsWith("=") && !this.root.querySelector(".omni-reference")) return;
    const ranges: NonNullable<ReturnType<typeof rectangle>>[] = [];
    if (this.input.value.startsWith("="))
      for (const [, prefix, first, last] of this.input.value.matchAll(references)) {
        if (!first) continue;
        const name = prefix
          ? prefix.slice(0, -1).replace(/^'|'$/g, "").replace(/''/g, "'")
          : book.sheets[this.origin.index].name;
        if (name.toUpperCase() !== sheet.name.toUpperCase()) continue;
        const box = rectangle(last ? `${first}:${last}` : first);
        if (box) ranges.push(box);
      }
    this.root.querySelectorAll<HTMLElement>("td.sheet-cell").forEach((el) => {
      const r = Number(el.dataset.row),
        c = Number(el.dataset.col);
      const index = ranges.findIndex(
        (box) => r >= box.startRow && r <= box.endRow && c >= box.startCol && c <= box.endCol,
      );
      el.classList.toggle("omni-reference", index >= 0);
      if (index < 0) {
        delete el.dataset.omniRef;
        delete el.dataset.omniEdges;
        return;
      }
      const box = ranges[index];
      el.dataset.omniRef = String(index % 3);
      el.dataset.omniEdges = [
        r === box.startRow && "top", r === box.endRow && "bottom",
        c === box.startCol && "left", c === box.endCol && "right",
      ].filter(Boolean).join(" ");
    });
  }
}
