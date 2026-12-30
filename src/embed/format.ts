/**
 * Pure formatting helpers shared by the embed controller: display-size alias
 * parsing and fragment badges. Kept free of DOM / Obsidian runtime imports so
 * they can be unit-tested and reused by cards.
 */
import { t } from "../i18n";
import {
  OPEN_END,
  formatCellRange,
  parseCssSizeDecls,
  type OmniFragmentKind,
  type ParsedFragment,
} from "./fragment";

export interface EmbedSizeStyle {
  width?: string;
  height?: string;
  minWidth?: string;
  maxWidth?: string;
  minHeight?: string;
  maxHeight?: string;
}

/**
 * Parse the display-syntax alias of an embed: `|300`, `|300x200`, `|x200` or
 * CSS declarations like `|width:50%;max-height:240px`.
 */
export function parseEmbedSize(alias: string | null | undefined): EmbedSizeStyle | null {
  const raw = (alias ?? "").trim();
  if (!raw) return null;

  const px = /^(\d+)?(?:x(\d+))?$/i.exec(raw);
  if (px && (px[1] || px[2])) {
    const out: EmbedSizeStyle = {};
    if (px[1]) out.width = `${px[1]}px`;
    if (px[2]) out.height = `${px[2]}px`;
    return out;
  }

  const css = parseCssSizeDecls(raw);
  if (!css) return null;
  const out: EmbedSizeStyle = {};
  for (const decl of css.decls) {
    switch (decl.prop) {
      case "width":
        out.width = decl.value;
        break;
      case "height":
        out.height = decl.value;
        break;
      case "min-width":
        out.minWidth = decl.value;
        break;
      case "max-width":
        out.maxWidth = decl.value;
        break;
      case "min-height":
        out.minHeight = decl.value;
        break;
      case "max-height":
        out.maxHeight = decl.value;
        break;
      default:
        break;
    }
  }
  return Object.keys(out).length > 0 ? out : null;
}

/** Short human-readable badge describing the fragment being shown. */
export function fragmentBadge(kind: OmniFragmentKind, fragment?: ParsedFragment): string | null {
  if (!fragment) return null;
  switch (fragment.type) {
    case "pages": {
      const slide = kind === "pptx";
      if (fragment.end === fragment.start) {
        return t(slide ? "embedBadgeSlide" : "embedBadgePage", fragment.start);
      }
      const end = fragment.end === OPEN_END ? `${fragment.start}+` : fragment.end;
      return t(slide ? "embedBadgeSlides" : "embedBadgePages", fragment.start, end);
    }
    case "heading": {
      const label = fragment.text.length > 24 ? `${fragment.text.slice(0, 23)}…` : fragment.text;
      return t("embedBadgeHeading", label);
    }
    case "sheet":
      return t("embedBadgeSheet", fragment.name);
    case "sheetRange": {
      if (fragment.isRowForm) {
        return t("embedBadgeRows", fragment.range.sr, fragment.range.er);
      }
      const prefix = fragment.sheet ? `${fragment.sheet}!` : "";
      return t("embedBadgeRange", prefix, formatCellRange(fragment.range));
    }
  }
}
