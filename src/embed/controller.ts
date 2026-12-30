import { Notice, setIcon, type EventRef, type MarkdownPostProcessorContext, type TFile } from "obsidian";
import type OmniOfficePlugin from "../main";
import { applyEmbedAppearance, createAppearanceButton } from "../core/appearance";
import { openOfficeFile } from "../core/open";
import {
  clearBasenameMissCache,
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

/** Unclaimed Obsidian embed spans that may belong to Omni Office. */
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
/** Rewrites further apart than this are treated as new settle cycles, not a fight. */
const TAKEOVER_STABLE_MS = 2000;
/** Max wait before claiming a Live Preview PDF span when native mount never settles. */
const NATIVE_PDF_READY_TIMEOUT_MS = 500;

function isLivePreviewEmbed(span: HTMLElement): boolean {
  if (typeof span.closest !== "function") return false;
  return Boolean(span.closest(".cm-embed-block, .cm-content, .markdown-source-view"));
}

/** True when Obsidian's native PDF embed has already mounted DOM inside the span. */
function isNativePdfMounted(span: HTMLElement): boolean {
  if (typeof span.querySelectorAll !== "function") return false;
  const found = span.querySelectorAll(
    ".pdf-embed, .pdf-viewer, .pdf-container, .pdf-embed-canvas, canvas, .view-content",
  );
  for (const el of Array.from(found)) {
    if (!(el as HTMLElement).closest?.(".omni-embed")) return true;
  }
  return false;
}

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
  lastTakeoverAt: number;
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
      // PDF embeds are only ours while Omni Office owns the PDF extension; when
      // ownership is handed back, Obsidian's native embed must take over.
      return embeds.enablePdf && Boolean(plugin.settings.pdfOwned);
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
  private readonly observers = new Map<Document, MutationObserver>();
  private mutationObserver: MutationObserver | null = null;
  private sweepTimer: number | null = null;
  private readonly pendingNativePdf = new Map<HTMLElement, () => void>();
  private nativePdfReadyTimeoutMs = NATIVE_PDF_READY_TIMEOUT_MS;
  private conflictNotified = false;
  private disposed = false;
  private manualWorkspaceRefs: Array<{ offref?: (ref: EventRef) => void; ref: EventRef }> = [];
  private manualVaultRefs: Array<{ offref?: (ref: EventRef) => void; ref: EventRef }> = [];
  private lastSweepDoc: Document | null = null;

  constructor(private readonly plugin: OmniOfficePlugin) {}

  /** Number of live embed records (for diagnostics and tests). */
  get activeCount(): number {
    return this.records.size;
  }

  /** Register post-processor + document observer and claim existing embeds. */
  register(): void {
    this.plugin.registerMarkdownPostProcessor((el: HTMLElement, ctx: MarkdownPostProcessorContext) => {
      this.sweep(el, ctx?.sourcePath);
    });

    // Live Preview does not always route embeds through post processors, so a
    // document-level observer catches spans inserted by the editor. Popout
    // windows get their own observer created on demand for their document.
    if (typeof MutationObserver !== "undefined" && typeof document !== "undefined") {
      this.mutationObserver = this.ensureDocumentObserver(document);
    }

    // Closing a note tab only removes ancestors; no child mutation fires on the
    // embed spans themselves, so workspace layout events must also drain
    // disconnected records.
    this.registerWorkspaceEvents();
    this.registerVaultEvents();

    const body = typeof document !== "undefined" ? document.body ?? document.documentElement : null;
    if (body) this.sweep(body, undefined);
  }

  /** Observe a document (main window or popout window) once. */
  private ensureDocumentObserver(doc: Document): MutationObserver | null {
    if (this.disposed || typeof MutationObserver === "undefined" || !doc) return null;
    try {
      if ((doc as { defaultView?: { closed?: boolean } | null }).defaultView?.closed === true) {
        const stale = this.observers.get(doc);
        if (stale) {
          try {
            stale.disconnect();
          } catch {
            /* ignore */
          }
          this.observers.delete(doc);
        }
        return null;
      }
    } catch {
      /* ignore */
    }
    const existing = this.observers.get(doc);
    if (existing) return existing;
    const observer = new MutationObserver((mutations) => this.onMutations(mutations));
    const target = doc.body ?? doc.documentElement;
    if (target && typeof observer.observe === "function") {
      observer.observe(target, { childList: true, subtree: true });
      this.observers.set(doc, observer);
      return observer;
    }
    return null;
  }

  private registerVaultEvents(): void {
    const app = this.plugin.app;
    const resync = (): void => {
      // A new file may resolve a previously unresolved embed (or vice versa).
      clearBasenameMissCache();
      this.scheduleSweep();
    };
    const bind = (name: string, host: unknown): void => {
      const emitter = host as
        | { on?: (n: string, cb: () => void) => EventRef; offref?: (r: EventRef) => void }
        | undefined;
      if (!emitter || typeof emitter.on !== "function") return;
      try {
        const ref = emitter.on(name, resync);
        if (ref) {
          if (typeof this.plugin.registerEvent === "function") this.plugin.registerEvent(ref);
          else this.manualVaultRefs.push({ ref, offref: emitter.offref?.bind(emitter) });
        }
      } catch {
        /* optional event surface */
      }
    };
    bind("resolved", app?.metadataCache);
    bind("create", app?.vault);
    bind("delete", app?.vault);
    bind("rename", app?.vault);
  }

  /**
   * Resolve which note an embed container belongs to. A post-processor passes
   * `sourcePath` explicitly; for Live Preview sweeps we locate the owning
   * workspace leaf, so a split view showing two notes with the same relative
   * link resolves each embed against its own note rather than the active pane.
   */
  private resolveSourcePath(container: ParentNode, explicit?: string): string {
    if (explicit && explicit.trim()) return explicit.trim();
    const el =
      (container as Node).nodeType === 1
        ? (container as unknown as HTMLElement)
        : container.parentElement;
    if (!el) return "";
    const workspace = this.plugin.app?.workspace as
      | {
          iterateAllLeaves?: (cb: (leaf: unknown) => void) => void;
          getActiveFile?: () => { path?: string } | null;
          activeLeaf?: { view?: { file?: { path?: string } } } | null;
        }
      | undefined;
    let found = "";
    if (workspace && typeof workspace.iterateAllLeaves === "function") {
      try {
        workspace.iterateAllLeaves((leaf) => {
          if (found) return;
          const view = (leaf as { view?: { containerEl?: HTMLElement; contentEl?: HTMLElement; file?: { path?: string }; getViewData?: () => string } })?.view;
          if (!view) return;
          const root = view.containerEl ?? view.contentEl;
          if (!root || typeof root.contains !== "function") return;
          if (root.contains(el)) {
            const path = view.file?.path ?? (typeof view.getViewData === "function" ? view.getViewData() : "");
            if (typeof path === "string" && path) found = path;
          }
        });
      } catch {
        /* iterateAllLeaves unavailable */
      }
    }
    if (!found) {
      // Detached / Live Preview DOM: the enclosing leaf cannot be located by
      // containment, so fall back to the active note (the old behaviour).
      try {
        found = workspace?.getActiveFile?.()?.path ?? workspace?.activeLeaf?.view?.file?.path ?? "";
      } catch {
        /* optional workspace helpers */
      }
    }
    return found;
  }

  /** Re-claim or release embeds after embed settings change. */
  refreshSettings(): void {
    if (this.disposed) return;
    // Release every record without touching non-Omni Office content, then let
    // the normal sweep re-create records from the current settings (headers,
    // height token, row/col caps, per-format toggles, native PDF fallback).
    let released = false;
    const releasedSpans: HTMLElement[] = [];
    for (const record of Array.from(this.records.values())) {
      const span = record.span;
      this.disposeRecord(record, true);
      this.resetSpanForReclaim(span);
      releasedSpans.push(span);
      released = true;
    }
    if (released) this.requestNativeRebuild(releasedSpans);
    this.runSweep();
  }

  /** Ask Obsidian to rebuild reset embeds with its native renderers. */
  private requestNativeRebuild(spans: HTMLElement[] = []): void {
    const workspace = this.plugin.app?.workspace as
      | {
          trigger?: (name: string) => void;
          iterateAllLeaves?: (cb: (leaf: unknown) => void) => void;
        }
      | undefined;
    const rerendered = new Set<object>();
    const containsSpan = (view: { [key: string]: unknown }): boolean => {
      if (!spans.length) return true;
      const candidates: Array<{ contains?: (node: Node) => boolean }> = [];
      const isContainer = (value: unknown): value is { contains: (node: Node) => boolean } =>
        !!value && typeof value === "object" && typeof (value as { contains?: unknown }).contains === "function";
      const push = (value: unknown): void => {
        if (isContainer(value)) candidates.push(value);
      };
      push(view.containerEl);
      push(view.contentEl);
      const preview = view.previewMode as { containerEl?: unknown } | undefined;
      push(preview?.containerEl);
      const editor = view.editor as { cm?: { contentDOM?: unknown } } | undefined;
      push(editor?.cm?.contentDOM);
      return candidates.some((root) => spans.some((span) => root === span || root.contains?.(span)));
    };
    const rerenderView = (view: Record<string, unknown>, preferPreview: boolean): void => {
      if (!view || rerendered.has(view)) return;
      rerendered.add(view);
      const preview = view.previewMode as { rerender?: (full?: boolean) => void } | undefined;
      const editor = view.editor as { refresh?: () => void } | undefined;
      try {
        if (preferPreview && typeof preview?.rerender === "function") {
          preview.rerender(true);
        } else if (typeof editor?.refresh === "function") {
          // Live Preview embeds live in the editor; refresh re-creates widgets.
          editor.refresh();
        } else if (typeof preview?.rerender === "function") {
          preview.rerender(true);
        }
      } catch {
        /* rerender is best-effort */
      }
    };
    try {
      if (workspace && typeof workspace.iterateAllLeaves === "function") {
        workspace.iterateAllLeaves((leaf) => {
          const view = (leaf as { view?: Record<string, unknown> } | null)?.view;
          if (!view || !containsSpan(view)) return;
          const preview = (view as { previewMode?: unknown }).previewMode;
          const getMode = (view as { getMode?: () => string }).getMode;
          const mode =
            typeof getMode === "function"
              ? getMode.call(view)
              : (view as { currentMode?: unknown }).currentMode === preview
                ? "preview"
                : "source";
          rerenderView(view, mode === "preview");
        });
      }
    } catch {
      /* optional workspace iteration */
    }
    try {
      workspace?.trigger?.("layout-change");
    } catch {
      /* ignore */
    }
    this.scheduleSweep();
  }

  /**
   * Release claims of one kind and ask Obsidian to rebuild those embeds so
   * native rendering (e.g. Obsidian's PDF embed) can take over.
   */
  releaseKind(kind: OmniFragmentKind): void {
    if (this.disposed) return;
    if (kind === "pdf") this.cancelPendingNativePdfWaits();
    let released = false;
    const releasedSpans: HTMLElement[] = [];
    for (const record of Array.from(this.records.values())) {
      if (record.kind !== kind) continue;
      const span = record.span;
      this.disposeRecord(record, true);
      this.resetSpanForReclaim(span);
      releasedSpans.push(span);
      released = true;
    }
    if (released) {
      // Obsidian's native embed loader picks up `.internal-embed:not(.is-loaded)`
      // on layout changes; removing `is-loaded` lets it rebuild the embed.
      this.sweepTimer = null;
      this.requestNativeRebuild(releasedSpans);
    }
  }

  /**
   * Clear everything Omni Office added to a span so it looks unclaimed again
   * and Obsidian's native embed pipeline can load it.
   */
  private resetSpanForReclaim(span: HTMLElement): void {
    try {
      span.classList.remove(CLAIMED_CLASS);
      span.classList.remove(SKIP_CLASS);
      span.classList.remove("is-loaded");
      delete span.dataset.omniEmbedState;
      delete span.dataset.omniEmbedPending;
      // The root was already removed by disposeRecord. Native Obsidian content
      // was destroyed when Omni Office claimed the span, so request a rebuild.
    } catch {
      /* detached node */
    }
  }

  private registerWorkspaceEvents(): void {
    const workspace = this.plugin.app?.workspace as
      | { on?: (name: string, cb: () => void) => EventRef; offref?: (ref: EventRef) => void }
      | undefined;
    if (!workspace || typeof workspace.on !== "function") return;
    const resweep = (): void => this.scheduleSweep();
    for (const name of ["layout-change", "active-leaf-change"]) {
      const ref = workspace.on(name, resweep);
      if (typeof this.plugin.registerEvent === "function" && ref) {
        this.plugin.registerEvent(ref);
      } else {
        this.manualWorkspaceRefs.push({ ref, offref: workspace.offref?.bind(workspace) });
      }
    }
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
    for (const [span, cancel] of Array.from(this.pendingNativePdf.entries())) {
      if (span.isConnected === false) cancel();
    }
    this.collectDisconnected();
  }

  private cancelPendingNativePdfWaits(): void {
    for (const cancel of Array.from(this.pendingNativePdf.values())) cancel();
    this.pendingNativePdf.clear();
  }

  /**
   * Live Preview PDF spans can be picked up by Obsidian's native embed loader
   * after our post-processor runs. Wait (bounded, deduplicated per span, with a
   * childList/attribute observer on the span) for native mount to settle before
   * claiming, so our first claim never fights a pending native mount or burns
   * the per-span takeover budget. No span classes/DOM are touched while waiting.
   */
  private deferPdfClaimForNativeReadiness(span: HTMLElement, sourcePath?: string): void {
    if (this.pendingNativePdf.has(span)) return;
    let settled = false;
    let observer: MutationObserver | null = null;
    let timer: number | null = null;

    const cleanup = (): void => {
      if (observer) {
        try {
          observer.disconnect();
        } catch {
          /* ignore */
        }
        observer = null;
      }
      if (timer !== null) {
        window.clearTimeout(timer);
        timer = null;
      }
      this.pendingNativePdf.delete(span);
    };
    const cancel = (): void => {
      if (settled) return;
      settled = true;
      cleanup();
    };
    const finish = (): void => {
      if (settled) return;
      settled = true;
      cleanup();
      if (this.disposed || span.isConnected === false) return;
      this.tryClaim(span, sourcePath, { afterNativeWait: true });
    };

    this.pendingNativePdf.set(span, cancel);

    const ownerDoc: Document = span.ownerDocument ?? document;
    const MO =
      (ownerDoc.defaultView as { MutationObserver?: typeof MutationObserver } | null | undefined)
        ?.MutationObserver ??
      (typeof MutationObserver !== "undefined" ? MutationObserver : null);
    if (MO) {
      try {
        observer = new MO(() => {
          if (isNativePdfMounted(span)) finish();
        });
        observer.observe(span, {
          childList: true,
          subtree: true,
          attributes: true,
          attributeFilter: ["class"],
        });
      } catch {
        observer = null;
      }
    }
    timer = window.setTimeout(finish, this.nativePdfReadyTimeoutMs);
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
    this.cancelPendingNativePdfWaits();
    if (this.sweepTimer !== null) {
      if (typeof window !== "undefined" && typeof window.clearTimeout === "function") {
        window.clearTimeout(this.sweepTimer);
      }
      this.sweepTimer = null;
    }
    for (const { ref, offref } of this.manualWorkspaceRefs) {
      try {
        offref?.(ref);
      } catch {
        /* ignore */
      }
    }
    this.manualWorkspaceRefs = [];
    for (const { ref, offref } of this.manualVaultRefs) {
      try {
        offref?.(ref);
      } catch {
        /* ignore */
      }
    }
    this.manualVaultRefs = [];
    for (const observer of this.observers.values()) {
      try {
        observer.disconnect();
      } catch {
        /* ignore */
      }
    }
    this.observers.clear();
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

  private tryClaim(
    span: HTMLElement,
    sourcePath?: string,
    opts?: { afterNativeWait?: boolean },
  ): void {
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
    // When Omni Office's PDF preview is disabled, leave `.pdf` embeds entirely
    // to Obsidian's native PDF embed instead of replacing them with a card.
    if (kind === "pdf" && !isKindEnabled(this.plugin, "pdf")) return;
    if (
      kind === "pdf" &&
      !opts?.afterNativeWait &&
      isLivePreviewEmbed(span) &&
      !isNativePdfMounted(span)
    ) {
      this.deferPdfClaimForNativeReadiness(span, sourcePath);
      return;
    }

    let linkpath = src;
    let fragmentRaw = "";
    const split = splitLinkFragment(src);
    if (split) {
      linkpath = split.path;
      fragmentRaw = split.fragmentRaw;
    }

    // Resolve relative to the note that actually owns this span (per leaf),
    // never blindly to the active file of another split pane.
    const effectiveSource = this.resolveSourcePath(span, sourcePath);
    const file = resolveOfficeFile(this.plugin.app, linkpath, effectiveSource);
    if (!file) {
      // Unresolved links stay claimable: a later metadata / vault / layout
      // event retries them, and an unresolved relative link must never be
      // permanently skipped just because the note context wasn't ready yet.
      try {
        span.dataset.omniEmbedPending = "1";
      } catch {
        /* detached */
      }
      return;
    }
    try {
      delete span.dataset.omniEmbedPending;
    } catch {
      /* ignored */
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

    const ownerDoc: Document = span.ownerDocument ?? document;
    const root = ownerDoc.createElement("div");
    root.className = "omni-embed";
    root.dataset.omniEmbedKind = kind;
    root.dataset.omniState = degradeMessage ? "degraded" : "loading";
    applyEmbedAppearance(root, settings);
    if (size) applyEmbedSize(root, size);
    if (fragmentRaw) root.dataset.omniFragment = fragmentRaw;

    const gate = new RenderGate();
    const record: EmbedRecord = {
      span,
      sourcePath: effectiveSource,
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
      lastTakeoverAt: 0,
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
      const guard = new (ownerDoc.defaultView?.MutationObserver ?? MutationObserver)(() =>
        this.onSpanMutated(record),
      );
      if (typeof guard.observe === "function") {
        guard.observe(span, { childList: true });
        record.guard = guard;
      }
      this.ensureDocumentObserver(ownerDoc);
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
      console.warn("[Omni Office] embed render failed:", err);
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
    if (
      record.root.parentNode === record.span &&
      (record.span.childNodes?.length ?? 1) === 1
    ) {
      return;
    }

    // Another plugin (or Obsidian) took ownership of the span while we were
    // detached: yield immediately instead of rewriting over their marker.
    if (isForeignClaimed(record.span)) {
      this.disposeRecord(record, true);
      try {
        record.span.classList.remove(CLAIMED_CLASS);
        record.span.dataset.omniEmbedState = "yielded";
      } catch {
        /* detached */
      }
      return;
    }

    // Obsidian or another plugin rewrote the span content. Consecutive
    // rewrites inside the settle window count as a fight; a quiet period resets
    // the budget so a normal reload cycle never exhausts it.
    const now = Date.now();
    if (now - record.lastTakeoverAt > TAKEOVER_STABLE_MS) {
      this.budget.reset(record.span);
    }
    record.lastTakeoverAt = now;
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
    this.disposeRecord(record, true);
    try {
      this.resetSpanForReclaim(span);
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
        console.warn("[Omni Office] embed disposer failed:", err);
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
    let sawRemoval = false;
    for (const mutation of mutations) {
      if (mutation.type !== "childList") continue;
      const target = mutation.target as HTMLElement | null;
      if (target && typeof target.closest === "function" && target.closest(".omni-embed")) {
        continue; // our own DOM changes
      }
      if (target && this.records.has(target)) continue; // our own span rewrites
      if (mutation.removedNodes && mutation.removedNodes.length > 0) sawRemoval = true;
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
    if (needsSweep || (sawRemoval && this.records.size > 0)) this.scheduleSweep();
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

  /** Disconnect observers whose popout window/document has been closed. */
  private pruneClosedObservers(): void {
    for (const [doc, observer] of Array.from(this.observers.entries())) {
      let closed = false;
      try {
        const win = (doc as { defaultView?: { closed?: boolean } | null }).defaultView;
        closed = win?.closed === true;
      } catch {
        closed = true;
      }
      if (!closed) continue;
      try {
        observer.disconnect();
      } catch {
        /* ignore */
      }
      this.observers.delete(doc);
    }
  }

  private runSweep(): void {
    if (this.disposed) return;
    this.pruneClosedObservers();
    const docs = new Set<Document>(this.observers.keys());
    if (typeof document !== "undefined") docs.add(document);
    let swept = false;
    for (const doc of docs) {
      const body = doc?.body ?? doc?.documentElement ?? null;
      if (body) {
        this.sweep(body, undefined);
        swept = true;
      }
    }
    if (!swept) this.collectDisconnected();
  }
}
