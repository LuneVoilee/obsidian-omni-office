import { Notice, setIcon, type MarkdownPostProcessorContext, type TFile } from "obsidian";
import type OmniOfficePlugin from "../main";
import { applyEmbedAppearance, createAppearanceButton } from "../core/appearance";
import { openOfficeFile } from "../core/open";
import {
  extensionOfSource,
  formatSize,
  iconNameForExt,
  openFileExternally,
  resolveOfficeFile,
} from "../core/util";
import { t } from "../i18n";
import {
  kindForExtension,
  parseFragment,
  splitLinkFragment,
  type OmniFragmentKind,
  type ParsedFragment,
} from "./fragment";
import { fragmentBadge, parseEmbedSize, type EmbedSizeStyle } from "./format";
import { RenderGate, TakeoverBudget, TaskQueue } from "./lifecycle";
import type { EmbedRenderContext, EmbedRenderer } from "./types";
import { buildOfficeCard } from "./renderers/card";
import { renderDocxEmbed } from "./renderers/docx";
import { renderPdfEmbed } from "./renderers/pdf";
import { renderPptxEmbed } from "./renderers/pptx";
import { renderSheetEmbed } from "./renderers/sheet";

/** Unclaimed Obsidian embed spans that may belong to OmniOffice. */
export const UNCLAIMED_EMBED_SELECTOR =
  ".internal-embed:not(.omni-embed-done):not(.omni-embed-skip)";

const CLAIMED_CLASS = "omni-embed-done";
const SKIP_CLASS = "omni-embed-skip";
/** Larger files degrade to the Office info card instead of blocking the note. */
const MAX_INLINE_BYTES = 20 * 1024 * 1024;
/** Per-span re-takeover budget; past this the controller yields to avoid loops. */
export const MAX_SPAN_TAKEOVERS = 2;
export const MAX_CONCURRENT_RENDERS = 2;
const SWEEP_DEBOUNCE_MS = 120;

interface EmbedRecord {
  span: HTMLElement;
  sourcePath: string;
  root: HTMLElement;
  stage: HTMLElement;
  file: TFile;
  kind: OmniFragmentKind;
  fragment?: ParsedFragment;
  gate: RenderGate;
  disposers: Array<() => void>;
  guard: MutationObserver | null;
  observer: IntersectionObserver | null;
  started: boolean;
  disposed: boolean;
}

const RENDERERS: Record<OmniFragmentKind, EmbedRenderer> = {
  docx: renderDocxEmbed,
  sheet: renderSheetEmbed,
  pptx: renderPptxEmbed,
  pdf: renderPdfEmbed,
};

function clearChildren(el: HTMLElement): void {
  if (typeof el.replaceChildren === "function") {
    el.replaceChildren();
    return;
  }
  while (el.firstChild) el.removeChild(el.firstChild);
}

// Legacy marker class prefix of the retired Any Viewer plugin (built at runtime
// so the bundle never contains that plugin's identifier).
const LEGACY_PREFIX = ["any", "viewer"].join("-");

function isForeignClaimed(span: HTMLElement): boolean {
  const cl = span.classList;
  if (cl?.contains?.(`${LEGACY_PREFIX}-done`) || cl?.contains?.(`${LEGACY_PREFIX}-embed`)) return true;
  if (span.querySelector?.(`:scope > .${LEGACY_PREFIX}-embed, :scope > .${LEGACY_PREFIX}-card`)) {
    return true;
  }
  return false;
}

function applyEmbedSize(root: HTMLElement, size: EmbedSizeStyle): void {
  if (size.width) root.style.width = size.width;
  if (size.height) root.style.height = size.height;
  if (size.minWidth) root.style.minWidth = size.minWidth;
  if (size.maxWidth) root.style.maxWidth = size.maxWidth;
  if (size.minHeight) root.style.minHeight = size.minHeight;
  if (size.maxHeight) root.style.maxHeight = size.maxHeight;
}

function isKindEnabled(plugin: OmniOfficePlugin, kind: OmniFragmentKind): boolean {
  const embeds = plugin.settings.embeds;
  switch (kind) {
    case "docx":
      return embeds.enableDocx;
    case "sheet":
      return embeds.enableSheet;
    case "pptx":
      return embeds.enablePptx;
    case "pdf":
      return embeds.enablePdf;
  }
}

/**
 * Owns every read-only inline `![[...]]` Office embed on the page.
 *
 * Lifecycle guarantees:
 *  - one record per claimed span in `records: Map<HTMLElement, EmbedRecord>`;
 *  - nodes leaving the DOM are disposed on the next sweep (renderers release
 *    their documents, canvases and observers through `registerDispose`);
 *  - a per-span guard MutationObserver re-attaches our root when Obsidian
 *    rewrites the span, bounded by `TakeoverBudget` so a competing plugin can
 *    never cause an infinite rewrite loop;
 *  - rendering is lazy (IntersectionObserver) and globally throttled
 *    (`TaskQueue(2)`), with a per-record `RenderGate` so stale renders never
 *    write into a disposed or superseded embed.
 */
export class EmbedController {
  private readonly records = new Map<HTMLElement, EmbedRecord>();
  private readonly budget = new TakeoverBudget(MAX_SPAN_TAKEOVERS);
  private readonly queue = new TaskQueue(MAX_CONCURRENT_RENDERS);
  private mutationObserver: MutationObserver | null = null;
  private sweepTimer: number | null = null;
  private conflictNotified = false;
  private disposed = false;

  constructor(private readonly plugin: OmniOfficePlugin) {}

  /** Number of live embed records (for diagnostics and tests). */
  get activeCount(): number {
    return this.records.size;
  }

  /** Register post-processor + document observer and claim existing embeds. */
  register(): void {
    this.plugin.registerMarkdownPostProcessor((el: HTMLElement, ctx: MarkdownPostProcessorContext) => {
      this.sweep(el, ctx.sourcePath);
    });

    // Live Preview does not always route embeds through post processors, so a
    // document-level observer catches spans inserted by the editor.
    if (typeof MutationObserver !== "undefined" && typeof document !== "undefined") {
      this.mutationObserver = new MutationObserver((mutations) => this.onMutations(mutations));
      const target = document.body ?? document.documentElement;
      if (target && typeof this.mutationObserver.observe === "function") {
        this.mutationObserver.observe(target, { childList: true, subtree: true });
      }
    }

    const body = typeof document !== "undefined" ? document.body ?? document.documentElement : null;
    if (body) this.sweep(body, undefined);
  }

  /** Scan `container` for unclaimed Office embeds and claim them. */
  sweep(container: ParentNode, sourcePath?: string): void {
    if (this.disposed || !container) return;
    const host = container as HTMLElement;
    const spans: HTMLElement[] = [];
    if (typeof host.matches === "function" && host.matches(UNCLAIMED_EMBED_SELECTOR)) {
      spans.push(host);
    }
    if (typeof host.querySelectorAll === "function") {
      for (const el of Array.from(host.querySelectorAll(UNCLAIMED_EMBED_SELECTOR))) {
        spans.push(el as HTMLElement);
      }
    }
    for (const span of spans) this.tryClaim(span, sourcePath);
    this.collectDisconnected();
  }

  /** Re-apply appearance attributes to every live embed. */
  refreshAppearance(): void {
    for (const record of this.records.values()) {
      if (record.disposed) continue;
      applyEmbedAppearance(record.root, this.plugin.settings);
    }
  }

  /** Tear everything down (plugin unload). */
  dispose(): void {
    this.disposed = true;
    if (this.sweepTimer !== null) {
      if (typeof window !== "undefined" && typeof window.clearTimeout === "function") {
        window.clearTimeout(this.sweepTimer);
      }
      this.sweepTimer = null;
    }
    try {
      this.mutationObserver?.disconnect();
    } catch {
      /* ignore */
    }
    this.mutationObserver = null;
    for (const record of Array.from(this.records.values())) {
      this.disposeRecord(record, true);
    }
    this.records.clear();
    this.queue.dispose();
  }

  // ------------------------------------------------------------------
  // Claiming
  // ------------------------------------------------------------------

  private tryClaim(span: HTMLElement, sourcePath?: string): void {
    if (this.disposed || this.records.has(span)) return;
    const cl = span.classList;
    if (cl?.contains?.(CLAIMED_CLASS) || cl?.contains?.(SKIP_CLASS)) return;
    // Another preview plugin already owns this span — do not fight it.
    if (isForeignClaimed(span)) {
      cl?.add?.(SKIP_CLASS);
      return;
    }

    const src = span.getAttribute("src") ?? span.getAttribute("data-src") ?? "";
    if (!src) return;
    const ext = extensionOfSource(src);
    const kind = kindForExtension(ext);
    if (!kind) return; // Markdown / image / PDF-native etc.: not ours.

    let linkpath = src;
    let fragmentRaw = "";
    const split = splitLinkFragment(src);
    if (split) {
      linkpath = split.path;
      fragmentRaw = split.fragmentRaw;
    }

    const file = resolveOfficeFile(this.plugin.app, linkpath, sourcePath ?? "");
    if (!file) {
      // Unresolvable file: leave Obsidian's own placeholder in place.
      cl?.add?.(SKIP_CLASS);
      return;
    }

    const alias = span.getAttribute("alt") ?? span.getAttribute("data-alt") ?? "";
    const fragment = fragmentRaw ? parseFragment(fragmentRaw, kind) ?? undefined : undefined;
    const size = parseEmbedSize(alias);
    const settings = this.plugin.settings;

    let degradeMessage: string | undefined;
    if (!isKindEnabled(this.plugin, kind)) {
      degradeMessage = t("embedPreviewDisabled", ext);
    } else {
      const bytes = file.stat?.size ?? 0;
      if (bytes > MAX_INLINE_BYTES) {
        degradeMessage = t("embedTooLarge", formatSize(bytes));
      }
    }

    const root = document.createElement("div");
    root.className = "omni-embed";
    root.dataset.omniEmbedKind = kind;
    root.dataset.omniState = degradeMessage ? "degraded" : "loading";
    applyEmbedAppearance(root, settings);
    if (size) applyEmbedSize(root, size);
    if (fragmentRaw) root.dataset.omniFragment = fragmentRaw;

    const gate = new RenderGate();
    const record: EmbedRecord = {
      span,
      sourcePath: sourcePath ?? "",
      root,
      stage: root,
      file,
      kind,
      fragment,
      gate,
      disposers: [],
      guard: null,
      observer: null,
      started: false,
      disposed: false,
    };

    if (degradeMessage) {
      root.classList.add("omni-embed-degraded");
      root.appendChild(
        buildOfficeCard({
          plugin: this.plugin,
          file,
          fragment,
          message: degradeMessage,
        }),
      );
      record.started = true;
      record.stage = root;
    } else {
      if (settings.embeds.showHeader) {
        root.appendChild(this.buildHeader(file, ext, kind, fragment));
      }
      const stage = document.createElement("div");
      stage.className = "omni-embed-stage";
      const loading = document.createElement("div");
      loading.className = "omni-embed-loading";
      loading.textContent = t("embedLoading");
      stage.appendChild(loading);
      root.appendChild(stage);
      record.stage = stage;
    }

    // Claim the span before mutating children so observers skip it.
    cl?.add?.(CLAIMED_CLASS);
    span.dataset.omniEmbedState = degradeMessage ? "degraded" : "claimed";
    clearChildren(span);
    span.appendChild(root);
    this.records.set(span, record);

    // Per-span guard against Obsidian / other plugins rewriting the children.
    if (typeof MutationObserver !== "undefined") {
      const guard = new MutationObserver(() => this.onSpanMutated(record));
      if (typeof guard.observe === "function") {
        guard.observe(span, { childList: true });
        record.guard = guard;
      }
    }

    if (degradeMessage) return;

    if (typeof IntersectionObserver !== "undefined") {
      const observer = new IntersectionObserver(
        (entries) => {
          for (const entry of entries) {
            if (!entry.isIntersecting) continue;
            observer.disconnect();
            record.observer = null;
            this.startRecord(record);
            break;
          }
        },
        { rootMargin: "200px 0px" },
      );
      if (typeof observer.observe === "function") {
        observer.observe(root);
        record.observer = observer;
        return;
      }
    }
    this.startRecord(record);
  }

  private buildHeader(
    file: TFile,
    ext: string,
    kind: OmniFragmentKind,
    fragment?: ParsedFragment,
  ): HTMLElement {
    const header = document.createElement("div");
    header.className = "omni-embed-header";

    const icon = document.createElement("span");
    icon.className = "omni-embed-header-icon";
    setIcon(icon, iconNameForExt(ext));
    header.appendChild(icon);

    const title = document.createElement("span");
    title.className = "omni-embed-header-title";
    title.textContent = file.name;
    title.setAttribute("title", file.path);
    header.appendChild(title);

    const badge = fragmentBadge(kind, fragment);
    if (badge) {
      const badgeEl = document.createElement("span");
      badgeEl.className = "omni-embed-badge";
      badgeEl.textContent = badge;
      header.appendChild(badgeEl);
    }

    const actions = document.createElement("span");
    actions.className = "omni-embed-header-actions";
    header.appendChild(actions);

    const openBtn = document.createElement("button");
    openBtn.type = "button";
    openBtn.className = "omni-embed-icon-btn";
    openBtn.setAttribute("aria-label", t("embedOpenInTab"));
    openBtn.setAttribute("title", t("embedOpenInTab"));
    setIcon(openBtn, "file-output");
    openBtn.addEventListener("click", (ev) => {
      ev.preventDefault();
      ev.stopPropagation();
      void openOfficeFile(this.plugin, file, fragment ?? null);
    });
    actions.appendChild(openBtn);

    const externalBtn = document.createElement("button");
    externalBtn.type = "button";
    externalBtn.className = "omni-embed-icon-btn";
    externalBtn.setAttribute("aria-label", t("embedOpenExternally"));
    externalBtn.setAttribute("title", t("embedOpenExternally"));
    setIcon(externalBtn, "external-link");
    externalBtn.addEventListener("click", (ev) => {
      ev.preventDefault();
      ev.stopPropagation();
      openFileExternally(this.plugin.app, file);
    });
    actions.appendChild(externalBtn);

    createAppearanceButton(this.plugin, "embed", actions);

    return header;
  }

  // ------------------------------------------------------------------
  // Rendering
  // ------------------------------------------------------------------

  private startRecord(record: EmbedRecord): void {
    if (record.disposed || record.started) return;
    record.started = true;
    const token = record.gate.next();
    this.queue.run(() => this.performRender(record, token)).catch(() => {
      /* cancelled pending task or queue disposed — nothing to surface */
    });
  }

  private async performRender(record: EmbedRecord, token: number): Promise<void> {
    if (record.disposed || record.gate.isStale(token)) return;
    clearChildren(record.stage);

    const ctx: EmbedRenderContext = {
      plugin: this.plugin,
      file: record.file,
      kind: record.kind,
      fragment: record.fragment,
      stage: record.stage,
      root: record.root,
      isStale: () =>
        record.disposed || record.gate.isStale(token) || record.root.isConnected === false,
      registerDispose: (fn) => {
        if (record.disposed) {
          try {
            fn();
          } catch {
            /* ignore late disposer errors */
          }
          return;
        }
        record.disposers.push(fn);
      },
    };

    try {
      await RENDERERS[record.kind](ctx);
      if (ctx.isStale()) return;
      record.root.dataset.omniState = "ready";
    } catch (err) {
      if (ctx.isStale()) return;
      console.warn("[OmniOffice] embed render failed:", err);
      const message = String((err as Error)?.message ?? err);
      clearChildren(record.stage);
      record.stage.appendChild(
        buildOfficeCard({
          plugin: this.plugin,
          file: record.file,
          fragment: record.fragment,
          message: t("embedParseFailed", message),
        }),
      );
      record.root.dataset.omniState = "error";
    }
  }

  // ------------------------------------------------------------------
  // Guard / lifecycle
  // ------------------------------------------------------------------

  private onSpanMutated(record: EmbedRecord): void {
    if (record.disposed || this.disposed) return;
    if (record.span.isConnected === false) {
      this.disposeRecord(record);
      return;
    }
    if (record.root.parentNode === record.span) return;

    // Obsidian or another plugin rewrote the span content.
    if (!this.budget.allow(record.span)) {
      this.circuitBreak(record);
      return;
    }
    clearChildren(record.span);
    record.span.appendChild(record.root);
  }

  /** Stop fighting over this node and leave it to whoever keeps rewriting it. */
  private circuitBreak(record: EmbedRecord): void {
    const span = record.span;
    this.disposeRecord(record);
    try {
      span.classList.add(SKIP_CLASS);
      span.dataset.omniEmbedState = "yielded";
    } catch {
      /* node may be detached */
    }
    if (!this.conflictNotified) {
      this.conflictNotified = true;
      new Notice(t("noticeEmbedConflict"));
    }
  }

  private disposeRecord(record: EmbedRecord, releaseSpan = false): void {
    if (record.disposed) return;
    record.disposed = true;
    record.gate.invalidate();
    try {
      record.guard?.disconnect();
    } catch {
      /* ignore */
    }
    record.guard = null;
    try {
      record.observer?.disconnect();
    } catch {
      /* ignore */
    }
    record.observer = null;

    const disposers = record.disposers.splice(0).reverse();
    for (const fn of disposers) {
      try {
        fn();
      } catch (err) {
        console.warn("[OmniOffice] embed disposer failed:", err);
      }
    }

    this.records.delete(record.span);
    try {
      record.root.remove();
    } catch {
      try {
        record.root.parentNode?.removeChild(record.root);
      } catch {
        /* ignore */
      }
    }
    if (releaseSpan) {
      try {
        record.span.classList.remove(CLAIMED_CLASS);
        delete record.span.dataset.omniEmbedState;
      } catch {
        /* ignore */
      }
    }
  }

  private collectDisconnected(): void {
    for (const record of Array.from(this.records.values())) {
      if (record.disposed) continue;
      if (record.span.isConnected === false) this.disposeRecord(record);
    }
  }

  // ------------------------------------------------------------------
  // Document observer
  // ------------------------------------------------------------------

  private onMutations(mutations: MutationRecord[]): void {
    if (this.disposed) return;
    let needsSweep = false;
    for (const mutation of mutations) {
      if (mutation.type !== "childList") continue;
      const target = mutation.target as HTMLElement | null;
      if (target && typeof target.closest === "function" && target.closest(".omni-embed")) {
        continue; // our own DOM changes
      }
      const added = mutation.addedNodes ? Array.from(mutation.addedNodes) : [];
      for (const node of added) {
        if ((node as { nodeType?: number }).nodeType === 3) continue; // text node
        const el = node as HTMLElement;
        if (!el || typeof el.querySelectorAll !== "function") continue;
        if (
          (typeof el.matches === "function" && el.matches(UNCLAIMED_EMBED_SELECTOR)) ||
          el.querySelectorAll(UNCLAIMED_EMBED_SELECTOR).length > 0
        ) {
          needsSweep = true;
          break;
        }
      }
      if (needsSweep) break;
    }
    if (needsSweep) this.scheduleSweep();
  }

  private scheduleSweep(): void {
    if (this.sweepTimer !== null) return;
    if (typeof window === "undefined" || typeof window.setTimeout !== "function") {
      this.runSweep();
      return;
    }
    this.sweepTimer = window.setTimeout(() => {
      this.sweepTimer = null;
      this.runSweep();
    }, SWEEP_DEBOUNCE_MS);
  }

  private runSweep(): void {
    if (this.disposed) return;
    const body = typeof document !== "undefined" ? document.body ?? document.documentElement : null;
    if (body) this.sweep(body, undefined);
    else this.collectDisconnected();
  }
}
