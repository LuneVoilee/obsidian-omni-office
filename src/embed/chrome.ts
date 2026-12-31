import { MarkdownRenderChild, setIcon, type Menu } from "obsidian";
import { showAppearanceMenu } from "../core/appearance";
import { openOfficeFile } from "../core/open";
import { sheetButton, sheetMenu } from "../core/sheet-ui";
import { iconNameForExt, openFileExternally } from "../core/util";
import { t } from "../i18n";
import type { EmbedSettings } from "../settings";
import { fragmentBadge } from "./format";
import type { ParsedFragment } from "./fragment";
import type { EmbedRenderContext } from "./types";

interface CardOptions {
  target?: ParsedFragment;
  directory?: (bar: HTMLElement, track: (menu: Menu) => void) => void;
  menuItems?: (menu: Menu) => void;
}

export function mountCardHeader(ctx: EmbedRenderContext, life: MarkdownRenderChild, options: CardOptions) {
  const { stage, root } = ctx;
  const target = options.target ?? ctx.fragment ?? null;
  const open = (event?: MouseEvent) => {
    const destination = sheetOpenDestination(event ? "tab" : ctx.plugin.settings.embeds.openMode ?? "tab", event);
    void openOfficeFile(ctx.plugin, ctx.file, target, destination);
  };
  let currentMenu: Menu | undefined;
  const trackMenu = (menu: Menu) => {
    currentMenu = menu;
    ctx.root.classList.add("omni-sheet-menu-open");
    menu.onHide(() => {
      if (menu !== currentMenu) return;
      currentMenu = undefined;
      ctx.root.classList.remove("omni-sheet-menu-open");
    });
  };
  life.register(() => currentMenu?.hide());
  if (ctx.plugin.settings.embeds.showHeader === false) return open;
  const capsule = root.createDiv({ cls: "omni-sheet-capsule" });
  life.register(() => {
    for (const button of Array.from(capsule.querySelectorAll("button"))) button.onclick = null;
    capsule.remove();
  });
  const identity = capsule.createSpan({ cls: "omni-sheet-file" });
  identity.title = ctx.file.path;
  setIcon(identity.createSpan(), iconNameForExt(ctx.file.extension));
  identity.createSpan({ text: ctx.file.name });
  if (ctx.kind && ctx.kind !== "sheet") {
    const badge = fragmentBadge(ctx.kind, ctx.fragment);
    if (badge) capsule.createSpan({ cls: "omni-embed-badge", text: badge });
  }
  options.directory?.(capsule, trackMenu);
  const openButton = sheetButton(capsule, "file-output", t("embedOpenInTab"), open);
  openButton.classList.add("omni-sheet-open");
  life.registerDomEvent(openButton, "mousedown", event => {
    if (event.button === 1) event.preventDefault();
  });
  life.registerDomEvent(openButton, "auxclick", event => {
    if (event.button !== 1) return;
    event.preventDefault();
    event.stopPropagation();
    open(event);
  });
  sheetButton(capsule, "external-link", t("embedOpenExternally"), () => openFileExternally(ctx.plugin.app, ctx.file));
  if (ctx.editLink) {
    sheetButton(capsule, "lucide-code-2", t("sheetEditBlock"), ctx.editLink).classList.add("omni-sheet-edit");
  }
  sheetButton(capsule, "more-horizontal", t("sheetMore"), event => sheetMenu(event, menu => {
    trackMenu(menu);
    options.menuItems?.(menu);
    menu.addItem(item => item.setTitle(t("appearanceMenuButton")).setIcon("palette")
      .onClick(() => showAppearanceMenu({ host: ctx.plugin, surface: "embed", event })));
    menu.addItem(item => item.setTitle(t("sheetHoverBars"))
      .setChecked(ctx.root.classList.contains("omni-sheet-hover-bars"))
      .onClick(() => { ctx.root.classList.toggle("omni-sheet-hover-bars"); }));
    menu.addItem(item => item.setTitle(t("sheetSource")).setChecked(Boolean(stage.querySelector(".omni-sheet-source")))
      .onClick(() => {
        const source = stage.querySelector(".omni-sheet-source");
        if (source) source.remove();
        else {
          const note = stage.createDiv({ cls: "omni-embed-note omni-sheet-source",
            text: [ctx.file.path, ctx.fragment?.raw].filter(Boolean).join(" · ") });
          stage.prepend(note);
          stage.scrollTop = 0;
        }
      }));
  }));
  return open;
}

export function sheetOpenDestination(mode: EmbedSettings["openMode"], event?: MouseEvent): EmbedSettings["openMode"] {
  if (event?.button === 1) return "tab";
  if (!event?.ctrlKey && !event?.metaKey) return mode;
  return event.altKey || mode !== "current" ? "split" : "tab";
}

export function bindCardGestures(life: MarkdownRenderChild, content: HTMLElement, open: () => void, selector: string): void {
  let start: { x: number; y: number } | undefined;
  let dragged = false;
  life.registerDomEvent(content, "mousedown", event => {
    if (event.button !== 0) return;
    // The second press selects a word natively. Check for an existing selection
    // before that happens, so a normal double-click still opens the file.
    if (event.detail === 1) dragged = false;
    const selection = content.ownerDocument.getSelection();
    if (event.detail === 2 && selection && !selection.isCollapsed && selection.containsNode(content, true)) dragged = true;
    start = { x: event.clientX, y: event.clientY };
  });
  life.registerDomEvent(content, "mousemove", event => {
    if (start && (event.buttons & 1) && Math.hypot(event.clientX - start.x, event.clientY - start.y) > 4) dragged = true;
  });
  life.registerDomEvent(content, "dblclick", event => {
    const target = event.target as HTMLElement;
    if (event.button !== 0 || dragged || !target.closest(selector) || target.closest("button, a, input")) return;
    event.stopPropagation();
    open();
  });
}

/** Capture link sizing once, including across worksheet changes. */
export function cardHeightState(ctx: EmbedRenderContext, scrollByDefault: boolean) {
  const { height, maxHeight } = ctx.root.style;
  return { height, maxHeight, scrolling: scrollByDefault || Boolean(height || maxHeight), expanded: false };
}

type CardHeight = ReturnType<typeof cardHeightState>;

export function addScrollMode(menu: Menu, ctx: EmbedRenderContext, view: CardHeight, update: () => void) {
  menu.addItem(item => item.setTitle(t("embedScrollInside")).setChecked(view.scrolling).onClick(() => {
    view.scrolling = !view.scrolling;
    view.expanded = false;
    ctx.stage.scrollTop = 0;
    update();
  }));
  menu.addSeparator();
}

export function mountCardFold(ctx: EmbedRenderContext, life: MarkdownRenderChild,
  view: CardHeight, updateLayout: () => void, count?: string) {
  const { root, stage } = ctx;
  const limit = ctx.plugin.settings.embeds.embedMaxHeight || 420;
  const fixed = Boolean(view.height || view.maxHeight);
  const toggle = ctx.root.createEl("button", { cls: "omni-sheet-fold", type: "button" });
  toggle.hidden = true;
  const arrow = toggle.createSpan();
  setIcon(arrow, "chevron-down");
  const label = toggle.createSpan();
  if (count) toggle.createSpan({ cls: "omni-sheet-count", text: count });
  life.register(() => {
    toggle.remove();
    ctx.root.classList.remove("omni-more-rows");
  });
  life.registerDomEvent(toggle, "click", event => {
    event.preventDefault();
    event.stopPropagation();
    view.expanded = !view.expanded;
    updateLayout();
    if (!view.expanded) ctx.root.scrollIntoView({ block: "nearest" });
  });
  return () => {
    root.classList.toggle("omni-card-scroll", view.scrolling);
    root.style.height = view.expanded ? "" : view.height;
    root.style.maxHeight = view.expanded ? "" : view.maxHeight;
    stage.style.maxHeight = view.expanded || fixed ? "inherit" : `${limit}px`;
    const foldable = !view.scrolling && (view.expanded
      ? fixed || stage.offsetHeight > limit
      : stage.scrollHeight > stage.clientHeight);

    ctx.root.classList.toggle("omni-more-rows", foldable && !view.expanded);
    toggle.hidden = !foldable;
    if (foldable) {
      toggle.setAttribute("aria-expanded", String(view.expanded));
      label.textContent = view.expanded ? t("sheetCollapse") : t("sheetExpand");
    }
  };
}

/** The stage is the only scroll container. Measure its children even while clipped. */
export function mountDocumentCard(ctx: EmbedRenderContext): void {
  const { stage } = ctx;
  const life = new MarkdownRenderChild(stage);
  life.load();
  ctx.registerDispose(() => life.unload());
  const view = cardHeightState(ctx, true);
  const updateLayout = mountCardFold(ctx, life, view, () => updateLayout());
  const open = mountCardHeader(ctx, life, {
    menuItems: menu => addScrollMode(menu, ctx, view, updateLayout),
  });
  bindCardGestures(life, stage, open, ".omni-pdf-canvas, .office-pptx-slide, .omni-docx-readonly");
  if (typeof ResizeObserver !== "undefined") {
    const observer = new ResizeObserver(updateLayout);
    observer.observe(stage);
    for (const child of Array.from(stage.children)) observer.observe(child);
    life.register(() => observer.disconnect());
  }
  updateLayout();
}
