import { loadPdfJs } from "obsidian";
import { buildPdfDocumentOptions } from "../../pdf/cmaps";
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
  getDocument: (options: Record<string, unknown>) => { promise: Promise<PdfJsDocument> };
};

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
      console.warn("[OmniOffice] loadPdfJs failed, trying window.pdfjsLib:", err);
    }
  }
  const globalLib = (window as unknown as { pdfjsLib?: PdfJsLib }).pdfjsLib;
  if (globalLib && typeof globalLib.getDocument === "function") return globalLib;
  throw new Error("pdf.js is not available");
}

/**
 * Lightweight read-only PDF embed (pdfjs-only): never touches pdf-lib or the
 * editable PdfDocumentAdapter. Renders a single page into a <canvas> with the
 * device pixel ratio capped at 2, and tears everything down on dispose
 * (renderTask.cancel → page.cleanup → pdfDoc.destroy → canvas cleared).
 */
export async function renderPdfEmbed(ctx: EmbedRenderContext): Promise<void> {
  const bytes = await ctx.plugin.app.vault.readBinary(ctx.file);
  if (ctx.isStale()) return;

  const lib = await getPdfLibrary();
  if (ctx.isStale()) return;

  const cmapOptions = buildPdfDocumentOptions(ctx.plugin.settings.pdfCmapUrl);
  let pdfDoc: PdfJsDocument | null = null;
  try {
    pdfDoc = await lib.getDocument({ data: new Uint8Array(bytes), ...cmapOptions }).promise;
  } catch (err) {
    if (ctx.isStale()) return;
    if (Object.keys(cmapOptions).length === 0) throw err;
    try {
      pdfDoc = await lib.getDocument({ data: new Uint8Array(bytes) }).promise;
      ctx.plugin.onPdfCmapFallback(String((err as Error)?.message ?? err));
    } catch (retryErr) {
      if (ctx.isStale()) return;
      throw retryErr;
    }
  }
  if (ctx.isStale() || !pdfDoc) {
    if (pdfDoc) releaseSafely(() => pdfDoc?.destroy());
    return;
  }

  const doc = pdfDoc;
  const total = Math.max(1, doc.numPages || 1);
  const range = computePdfPageRange(total, ctx.fragment);
  let current = range.start;
  let disposed = false;
  let renderTask: ReturnType<PdfJsPage["render"]> | null = null;
  let currentPage: PdfJsPage | null = null;

  const viewportEl = document.createElement("div");
  viewportEl.className = "omni-pdf-viewport";
  const canvas = document.createElement("canvas");
  canvas.className = "omni-pdf-canvas";
  viewportEl.appendChild(canvas);
  ctx.stage.appendChild(viewportEl);

  let pager: HTMLElement | null = null;
  let counterEl: HTMLElement | null = null;
  let prevBtn: HTMLButtonElement | null = null;
  let nextBtn: HTMLButtonElement | null = null;

  const updatePager = (): void => {
    if (counterEl) {
      counterEl.textContent = t("embedPageCounter", current, range.end - range.start + 1);
    }
    if (prevBtn) prevBtn.disabled = current <= range.start;
    if (nextBtn) nextBtn.disabled = current >= range.end;
  };

  const cancelCurrent = async (): Promise<void> => {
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

  const renderCurrent = async (): Promise<void> => {
    if (disposed || ctx.isStale()) return;
    await cancelCurrent();
    if (disposed || ctx.isStale()) return;

    let page: PdfJsPage | null = null;
    try {
      page = await doc.getPage(current);
      if (disposed || ctx.isStale()) {
        releaseSafely(() => page?.cleanup());
        return;
      }
      currentPage = page;
      const base = page.getViewport({ scale: 1 });
      const available = Math.max(
        160,
        (viewportEl.clientWidth || ctx.root.clientWidth || 640) - 2,
      );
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
    } catch (err) {
      if ((err as { name?: string } | null)?.name === "RenderingCancelledException") return;
      if (disposed || ctx.isStale()) return;
      throw err;
    }
    updatePager();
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
        renderCurrent().catch((err) => console.warn("[OmniOffice] PDF embed page render failed:", err));
      }
    });
    nextBtn.addEventListener("click", (ev) => {
      ev.preventDefault();
      ev.stopPropagation();
      if (current < range.end) {
        current++;
        updatePager();
        renderCurrent().catch((err) => console.warn("[OmniOffice] PDF embed page render failed:", err));
      }
    });
    pager.appendChild(prevBtn);
    pager.appendChild(counterEl);
    pager.appendChild(nextBtn);
    ctx.stage.appendChild(pager);
    updatePager();
  }

  ctx.registerDispose(() => {
    disposed = true;
    const task = renderTask;
    renderTask = null;
    if (task) {
      try {
        task.cancel();
      } catch {
        /* ignore */
      }
    }
    const page = currentPage;
    currentPage = null;
    if (page) {
      // Defer cleanup until the cancelled render promise settles so pdf.js
      // never cleans a page while a render is still writing to the canvas.
      if (task) {
        void Promise.resolve(task.promise)
          .catch(() => undefined)
          .then(() => {
            releaseSafely(() => page.cleanup());
          });
      } else {
        releaseSafely(() => page.cleanup());
      }
    }
    if (task) {
      void Promise.resolve(task.promise)
        .catch(() => undefined)
        .then(() => {
          releaseSafely(() => doc.destroy());
        });
    } else {
      releaseSafely(() => doc.destroy());
    }
    canvas.width = 0;
    canvas.height = 0;
    viewportEl.replaceChildren();
    pdfDoc = null;
  });

  await renderCurrent();
}
