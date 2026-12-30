import { PptxDocument } from "../../../vendor/office-suite/src/infrastructure/pptx/pptx-document";
import { PptxRenderer } from "../../../vendor/office-suite/src/domain/pptx";
import { OPEN_END, type ParsedFragment } from "../fragment";
import type { EmbedRenderContext } from "../types";
import { t } from "../../i18n";

export interface SlideRange {
  start: number;
  end: number;
  fromFragment: boolean;
}

export function computeSlideRange(
  total: number,
  fragment: ParsedFragment | undefined,
): SlideRange {
  if (total <= 0) return { start: 1, end: 1, fromFragment: false };
  if (fragment && fragment.type === "pages") {
    const start = Math.max(1, Math.min(total, Math.floor(fragment.start)));
    const rawEnd = fragment.end === OPEN_END ? total : Math.floor(fragment.end);
    const end = Math.max(start, Math.min(total, rawEnd));
    return { start, end, fromFragment: true };
  }
  return { start: 1, end: total, fromFragment: false };
}

/**
 * Read-only PPTX embed: renders compact slides with the shared renderer,
 * no toolbar / sidebar / slideshow, and a minimal pager for multi-slide ranges.
 */
export async function renderPptxEmbed(ctx: EmbedRenderContext): Promise<void> {
  const bytes = await ctx.plugin.app.vault.readBinary(ctx.file);
  if (ctx.isStale()) return;

  let doc: PptxDocument | null = await PptxDocument.load(bytes);
  if (ctx.isStale()) {
    doc = null;
    return;
  }
  const pres = doc.getPresentation();
  const total = pres.slides.length;
  if (total === 0) {
    ctx.stage.appendChild(note(t("embedSlideMissing")));
    return;
  }

  const range = computeSlideRange(total, ctx.fragment);
  let current = range.start;
  const width = pres.width || 960;
  const height = pres.height || 540;

  const viewport = document.createElement("div");
  viewport.className = "omni-pptx-viewport";
  ctx.stage.appendChild(viewport);

  let pager: HTMLElement | null = null;
  let counterEl: HTMLElement | null = null;
  let prevBtn: HTMLButtonElement | null = null;
  let nextBtn: HTMLButtonElement | null = null;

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
        renderCurrent();
      }
    });
    nextBtn.addEventListener("click", (ev) => {
      ev.preventDefault();
      ev.stopPropagation();
      if (current < range.end) {
        current++;
        renderCurrent();
      }
    });
    pager.appendChild(prevBtn);
    pager.appendChild(counterEl);
    pager.appendChild(nextBtn);
    ctx.stage.appendChild(pager);
  }

  let currentFrame: HTMLElement | null = null;
  let currentSlide: HTMLElement | null = null;

  const fit = (): void => {
    if (!currentFrame || !currentSlide) return;
    const available = Math.max(160, (viewport.clientWidth || 680) - 2);
    const scale = Math.min(1, available / width);
    currentSlide.style.setProperty("transform", `scale(${scale})`);
    currentFrame.style.setProperty("width", `${Math.round(width * scale)}px`);
    currentFrame.style.setProperty("height", `${Math.round(height * scale)}px`);
  };

  const renderCurrent = (): void => {
    if (ctx.isStale()) return;
    viewport.replaceChildren();
    const slide = pres.slides[current - 1];
    if (!slide) {
      viewport.appendChild(note(t("embedSlideMissing")));
      return;
    }
    const frame = document.createElement("div");
    frame.className = "omni-pptx-frame";
    const slideEl = PptxRenderer.renderSlide(slide, pres, {
      showSlideNumberBadge: false,
      totalSlides: total,
    });
    frame.appendChild(slideEl);
    viewport.appendChild(frame);
    currentFrame = frame;
    currentSlide = slideEl;
    fit();
    if (counterEl) {
      counterEl.textContent = t("embedPageCounter", current - range.start + 1, range.end - range.start + 1);
    }
    if (prevBtn) prevBtn.disabled = current <= range.start;
    if (nextBtn) nextBtn.disabled = current >= range.end;
  };

  renderCurrent();

  let resizeObserver: ResizeObserver | null = null;
  if (typeof ResizeObserver !== "undefined") {
    resizeObserver = new ResizeObserver(() => fit());
    resizeObserver.observe(viewport);
  }

  ctx.registerDispose(() => {
    resizeObserver?.disconnect();
    resizeObserver = null;
    viewport.replaceChildren();
    currentFrame = null;
    currentSlide = null;
    const media = (doc as unknown as { mediaDataUrls?: Map<string, string> } | null)?.mediaDataUrls;
    if (media && typeof media.clear === "function") media.clear();
    doc = null;
  });
}

function note(text: string): HTMLElement {
  const el = document.createElement("div");
  el.className = "omni-embed-note";
  el.textContent = text;
  return el;
}
