import { loadPdfJs } from "obsidian";
import { buildPdfDocumentOptions, isCMapLoadError } from "../../pdf/cmaps";
import { OPEN_END, type ParsedFragment } from "../fragment";
import type { EmbedRenderContext } from "../types";
import { t } from "../../i18n";

export interface PdfPageRange {
  start: number;
  end: number;
  fromFragment: boolean;
}

/**
 * Page window for a read-only PDF embed. `#page=N` / `#page=N~M` restricts the
 * pager to that range; without a fragment only the first page is rendered
 * while the pager may still step through the rest of the document.
 */
export function computePdfPageRange(total: number, fragment?: ParsedFragment): PdfPageRange {
  if (total <= 0) return { start: 1, end: 1, fromFragment: false };
  if (fragment && fragment.type === "pages") {
    const start = Math.max(1, Math.min(total, Math.floor(fragment.start)));
    const rawEnd = fragment.end === OPEN_END ? total : Math.floor(fragment.end);
    const end = Math.max(start, Math.min(total, rawEnd));
    return { start, end, fromFragment: true };
  }
  return { start: 1, end: total, fromFragment: false };
}

type PdfJsLib = {
  getDocument: (options: Record<string, unknown>) => PdfLoadingTask;
};

interface PdfLoadingTask {
  promise: Promise<PdfJsDocument>;
  destroy?: () => Promise<void> | void;
}

interface PdfJsDocument {
  numPages: number;
  getPage: (n: number) => Promise<PdfJsPage>;
  destroy: () => Promise<void>;
}

interface PdfJsPage {
  getViewport: (opts: { scale: number }) => { width: number; height: number };
  render: (opts: { canvasContext: CanvasRenderingContext2D; viewport: unknown }) => {
    promise: Promise<void>;
    cancel: () => void;
  };
  cleanup: () => void;
}

function releaseSafely(action: () => unknown): void {
  try {
    const res = action();
    if (res && typeof (res as Promise<unknown>).catch === "function") {
      (res as Promise<unknown>).catch(() => undefined);
    }
  } catch {
    /* teardown must never throw */
  }
}

async function getPdfLibrary(): Promise<PdfJsLib> {
  if (typeof loadPdfJs === "function") {
    try {
      const lib = (await loadPdfJs()) as PdfJsLib | null | undefined;
      if (lib && typeof lib.getDocument === "function") return lib;
    } catch (err) {
      console.warn("[Omni Office] loadPdfJs failed, trying window.pdfjsLib:", err);
    }
  }
  const globalLib = (window as unknown as { pdfjsLib?: PdfJsLib }).pdfjsLib;
  if (globalLib && typeof globalLib.getDocument === "function") return globalLib;
  throw new Error("pdf.js is not available");
}

/**
 * Lightweight read-only PDF embed (pdfjs-only): never touches pdf-lib or the
 * editable PdfDocumentAdapter. Renders one page into a <canvas> with the
 * device pixel ratio capped at 2.
 *
 * Concurrency contract:
 *  - one serialized render pipeline owns `renderTask`, `currentPage`, `doc`,
 *    `loadingTask` and every timer;
 *  - every render request gets a sequence number; only the newest request may
 *    write to the canvas, stale `getPage()` completions are discarded;
 *  - close / failure / page switch all funnel through the same cleanup path;
 *  - a pdf.js loading task is always retained and destroyed on failure/unload.
 */
export async function renderPdfEmbed(ctx: EmbedRenderContext): Promise<void> {
  const bytes = await ctx.plugin.app.vault.readBinary(ctx.file);
  if (ctx.isStale()) return;

  const lib = await getPdfLibrary();
  if (ctx.isStale()) return;

  const copyBytes = (): Uint8Array => new Uint8Array(bytes.slice(0));
  let loadingTask: PdfLoadingTask | null = null;
  let doc: PdfJsDocument | null = null;
  let disposed = false;
  let cmapDegraded = false;
  let cmapFallbackTried = false;
  let cmapFailureReason: string | null = null;
  let cmapFailureFlag = false;

  const onFactoryFailure = (reason: string): void => {
    cmapFailureFlag = true;
    cmapFailureReason = reason;
    ctx.plugin.onPdfCmapFallback(reason);
  };

  const buildOptions = (plain: boolean): Record<string, unknown> => {
    if (plain) return {};
    return buildPdfDocumentOptions(ctx.plugin.settings.pdfCmapUrl, onFactoryFailure);
  };

  const destroyedTasks = new WeakSet<PdfLoadingTask>();
  const destroyedDocs = new WeakSet<PdfJsDocument>();
  const destroyLoadingTask = (task: PdfLoadingTask | null): void => {
    if (!task || destroyedTasks.has(task)) return;
    destroyedTasks.add(task);
    releaseSafely(() => task.destroy?.());
  };

  const destroyDocument = (target: PdfJsDocument | null): void => {
    if (!target || destroyedDocs.has(target)) return;
    destroyedDocs.add(target);
    releaseSafely(() => target.destroy());
  };

  // Register teardown before starting the loading task: closing the embed
  // while pdf.js is still opening must destroy the in-flight task immediately
  // instead of waiting for its promise to settle.
  let disposeImpl: (() => void) | null = null;
  const disposeEarly = (): void => {
    disposed = true;
    const task = loadingTask;
    loadingTask = null;
    destroyLoadingTask(task);
  };
  disposeImpl = disposeEarly;
  ctx.registerDispose(() => {
    disposeImpl?.();
  });
  if (ctx.isStale() || disposed) {
    disposeImpl = null;
    disposeEarly();
    return;
  }

  const openDocument = async (plain: boolean): Promise<PdfJsDocument> => {
    const task = lib.getDocument({ data: copyBytes(), ...buildOptions(plain) });
    loadingTask = task;
    try {
      const opened = await task.promise;
      if (loadingTask === task) loadingTask = null;
      return opened;
    } catch (err) {
      if (loadingTask === task) loadingTask = null;
      destroyLoadingTask(task);
      throw err;
    }
  };

  try {
    doc = await openDocument(false);
  } catch (err) {
    if (ctx.isStale() || disposed) {
      destroyDocument(doc);
      return;
    }
    // Initial getDocument failure (e.g. invalid cMapUrl rejected by 5.x) —
    // retry once without CMap options, then surface the real error.
    try {
      doc = await openDocument(true);
      cmapDegraded = true;
      cmapFallbackTried = true;
      ctx.plugin.onPdfCmapFallback(String((err as Error)?.message ?? err));
    } catch (retryErr) {
      if (ctx.isStale() || disposed) return;
      throw retryErr;
    }
  }
  if (ctx.isStale() || disposed || !doc) {
    destroyDocument(doc);
    const pendingTask = loadingTask;
    loadingTask = null;
    destroyLoadingTask(pendingTask);
    return;
  }

  // Keep the document reference in the closure; `activeDoc` is swapped on fallback.
  let activeDoc: PdfJsDocument = doc;
  const total = Math.max(1, activeDoc.numPages || 1);
  const range = computePdfPageRange(total, ctx.fragment);
  let current = range.start;

  const viewportEl = document.createElement("div");
  viewportEl.className = "omni-pdf-viewport";
  const canvas = document.createElement("canvas");
  canvas.className = "omni-pdf-canvas";
  viewportEl.appendChild(canvas);
  ctx.stage.appendChild(viewportEl);

  const noteEl = document.createElement("div");
  noteEl.className = "omni-embed-note omni-pdf-note is-hidden";

  let pager: HTMLElement | null = null;
  let counterEl: HTMLElement | null = null;
  let prevBtn: HTMLButtonElement | null = null;
  let nextBtn: HTMLButtonElement | null = null;

  const updatePager = (): void => {
    if (counterEl) {
      counterEl.textContent = t("embedPageCounter", current - range.start + 1, range.end - range.start + 1);
    }
    if (prevBtn) prevBtn.disabled = current <= range.start;
    if (nextBtn) nextBtn.disabled = current >= range.end;
  };

  const showDegradedNote = (): void => {
    if (cmapDegraded) return;
    cmapDegraded = true;
    noteEl.textContent = t("embedPdfOfflineNote");
    noteEl.classList.remove("is-hidden");
    if (!noteEl.parentNode) ctx.stage.appendChild(noteEl);
  };

  let renderTask: ReturnType<PdfJsPage["render"]> | null = null;
  let currentPage: PdfJsPage | null = null;
  let renderChain: Promise<void> = Promise.resolve();
  let requestSeq = 0;
  let appliedSeq = 0;

  /** Cancel the active pdf.js render and wait for its promise to settle. */
  const cancelActiveRender = async (): Promise<void> => {
    const task = renderTask;
    renderTask = null;
    if (task) {
      try {
        task.cancel();
      } catch {
        /* already finished */
      }
      try {
        await task.promise;
      } catch {
        /* cancellation is expected */
      }
    }
    if (currentPage) {
      const page = currentPage;
      currentPage = null;
      releaseSafely(() => page.cleanup());
    }
  };

  const renderPage = async (seq: number, targetDoc: PdfJsDocument): Promise<void> => {
    await cancelActiveRender();
    if (disposed || ctx.isStale() || seq !== requestSeq) return;

    let page: PdfJsPage | null = null;
    try {
      page = await targetDoc.getPage(current);
      if (disposed || ctx.isStale() || seq !== requestSeq) {
        releaseSafely(() => page?.cleanup());
        return;
      }
      currentPage = page;
      const base = page.getViewport({ scale: 1 });
      const layoutWidth = viewportEl.clientWidth || ctx.root.clientWidth || 640;
      lastLayoutWidth = layoutWidth;
      const available = Math.max(1, layoutWidth - 24); // 12px viewport padding per side
      const scale = Math.min(available / Math.max(1, base.width), 2);
      const dpr = Math.min(
        2,
        Math.max(1, (typeof window !== "undefined" && window.devicePixelRatio) || 1),
      );
      const viewport = page.getViewport({ scale: scale * dpr });
      canvas.width = Math.max(1, Math.floor(viewport.width));
      canvas.height = Math.max(1, Math.floor(viewport.height));
      canvas.style.width = `${Math.max(1, Math.floor(base.width * scale))}px`;
      canvas.style.height = `${Math.max(1, Math.floor(base.height * scale))}px`;

      const context = canvas.getContext("2d");
      if (!context) throw new Error("Canvas 2D context unavailable");
      const task = page.render({ canvasContext: context, viewport });
      renderTask = task;
      await task.promise;
      if (renderTask === task) renderTask = null;
      if (disposed || ctx.isStale() || seq !== requestSeq) return;
      if (cmapFailureFlag) showDegradedNote();
    } catch (err) {
      if ((err as { name?: string } | null)?.name === "RenderingCancelledException") return;
      if (disposed || ctx.isStale() || seq !== requestSeq) return;
      // CMap tables are fetched lazily during page rendering. If the factory
      // reported a miss (3.x swallows it into ErrorFont) or the render threw a
      // CMap error, mark the document degraded with a visible note.
      if (cmapFailureFlag || isCMapLoadError(err)) {
        showDegradedNote();
      }
      throw err;
    }
    if (seq === requestSeq) {
      appliedSeq = seq;
      updatePager();
    }
  };

  /** Latest-wins render request; serialized behind any active render. */
  const requestRender = (): Promise<void> => {
    if (disposed || ctx.isStale()) return Promise.resolve();
    const seq = ++requestSeq;
    const docRef = activeDoc;
    renderChain = renderChain
      .catch(() => undefined)
      .then(async () => {
        if (disposed || ctx.isStale() || seq !== requestSeq) return;
        try {
          await renderPage(seq, docRef);
        } catch (err) {
          if (seq === requestSeq && !disposed && !ctx.isStale()) {
            if (!cmapFallbackTried && (cmapFailureFlag || isCMapLoadError(err))) {
              cmapFallbackTried = true;
              try {
                await cancelActiveRender();
                const plainDoc = await openDocument(true);
                if (disposed || ctx.isStale() || seq !== requestSeq) {
                  destroyDocument(plainDoc);
                  return;
                }
                // Swap the active document for subsequent renders as well.
                if (activeDoc !== plainDoc) destroyDocument(activeDoc);
                activeDoc = plainDoc;
                doc = plainDoc;
                if (cmapFailureReason) ctx.plugin.onPdfCmapFallback(cmapFailureReason);
                showDegradedNote();
                await renderPage(seq, plainDoc);
                return;
              } catch (retryErr) {
                if (seq === requestSeq) throw retryErr;
                return;
              }
            }
            throw err;
          }
        }
      });
    return renderChain;
  };

  if (range.end > range.start) {
    pager = document.createElement("div");
    pager.className = "omni-embed-pager";
    prevBtn = document.createElement("button");
    prevBtn.type = "button";
    prevBtn.className = "omni-embed-pager-btn";
    prevBtn.textContent = t("embedPrevPage");
    counterEl = document.createElement("span");
    counterEl.className = "omni-embed-pager-counter";
    nextBtn = document.createElement("button");
    nextBtn.type = "button";
    nextBtn.className = "omni-embed-pager-btn";
    nextBtn.textContent = t("embedNextPage");
    prevBtn.addEventListener("click", (ev) => {
      ev.preventDefault();
      ev.stopPropagation();
      if (current > range.start) {
        current--;
        updatePager();
        void requestRender().catch((err) => console.warn("[Omni Office] PDF embed page render failed:", err));
      }
    });
    nextBtn.addEventListener("click", (ev) => {
      ev.preventDefault();
      ev.stopPropagation();
      if (current < range.end) {
        current++;
        updatePager();
        void requestRender().catch((err) => console.warn("[Omni Office] PDF embed page render failed:", err));
      }
    });
    pager.appendChild(prevBtn);
    pager.appendChild(counterEl);
    pager.appendChild(nextBtn);
    ctx.stage.appendChild(pager);
    updatePager();
  }

  let lastLayoutWidth = -1;
  let resizeObserver: ResizeObserver | null = null;
  let resizeTimer: number | null = null;
  if (typeof ResizeObserver !== "undefined") {
    resizeObserver = new ResizeObserver(() => {
      if (disposed || ctx.isStale()) return;
      if (lastLayoutWidth < 0) return;
      const width = viewportEl.clientWidth || ctx.root.clientWidth || 0;
      if (width <= 0 || Math.abs(width - lastLayoutWidth) < 1) return;
      if (resizeTimer !== null) {
        window.clearTimeout(resizeTimer);
        resizeTimer = null;
      }
      resizeTimer = window.setTimeout(() => {
        resizeTimer = null;
        if (disposed || ctx.isStale()) return;
        void requestRender().catch((err) => console.warn("[Omni Office] PDF embed resize render failed:", err));
      }, 80);
    });
    resizeObserver.observe(viewportEl);
  }

  disposeImpl = () => {
    disposed = true;
    requestSeq++;
    resizeObserver?.disconnect();
    resizeObserver = null;
    if (resizeTimer !== null) {
      window.clearTimeout(resizeTimer);
      resizeTimer = null;
    }
    const docToDestroy = activeDoc;
    const taskToDestroy = loadingTask;
    const task = renderTask;
    const page = currentPage;
    renderTask = null;
    currentPage = null;
    doc = null;
    loadingTask = null;
    if (task) {
      try {
        task.cancel();
      } catch {
        /* ignore */
      }
    }
    void Promise.resolve(task?.promise)
      .catch(() => undefined)
      .then(() => {
        if (page) releaseSafely(() => page.cleanup());
        destroyDocument(docToDestroy);
        destroyLoadingTask(taskToDestroy);
      });
    canvas.width = 0;
    canvas.height = 0;
    viewportEl.replaceChildren();
  };
  if (disposed || ctx.isStale()) {
    disposeImpl();
    return;
  }

  // First render must fail loudly (controller shows the error card and never
  // marks a failed embed as ready).
  await requestRender();
  void appliedSeq;
}
