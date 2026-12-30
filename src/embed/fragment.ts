/**
 * Fragment (display-syntax) parser for `![[file#fragment]]` embeds.
 *
 * Grammar by Omni Office renderer kind — case-insensitive, `~` canonical for
 * ranges (`-` accepted), fragments must precede the `|alias` (Obsidian grammar):
 *   docx  : `page=N` / `N` / `page=N~M` / `N~M`, or any other text = heading
 *           fragment (`#章节标题`, matched case-insensitively);
 *   pptx  : `slide=N` / `page=N` / `N` (1-based slides; the PPTX Markdown
 *           export emits `#slide=N`), plus `N~M` / `page=N~M` ranges;
 *   pdf   : `page=N` / `N` / `page=N~M` / `N~M` (1-based pages);
 *   sheet : `SheetName`, `A1:D10`, `5:20` (rows), `SheetName!A1:D10`,
 *           `SheetName!5:20` — split at the LAST `!` so names may contain
 *           spaces/unicode; csv/tsv map to the `sheet` kind at the ext layer.
 *
 * Anything unparsed → null → callers render the whole file (silent fallback).
 */

export type OmniFragmentKind = "docx" | "sheet" | "pptx" | "pdf";

/** Inclusive 1-based page range; `end` may be POSITIVE_INFINITY ("3~"). */
export interface PageRange {
  start: number;
  end: number;
}

/** Inclusive 1-based cell range; `ec === 0` means "to the last column" (row form `5:20`). */
export interface CellRange {
  sc: number;
  sr: number;
  ec: number;
  er: number;
}

export type ParsedFragment =
  | { type: "pages"; start: number; end: number; raw: string }
  | { type: "heading"; text: string; raw: string }
  | { type: "sheet"; name: string; raw: string }
  | { type: "sheetRange"; sheet?: string; range: CellRange; isRowForm: boolean; raw: string };

export const OPEN_END = Number.POSITIVE_INFINITY;

const PAGE_WITH_PREFIX = /^page=(\d+)(?:[~-](\d*))?$/i;
const SLIDE_WITH_PREFIX = /^slide=(\d+)(?:[~-](\d*))?$/i;
const PAGE_BARE = /^(\d+)(?:[~-](\d*))?$/;
const CELL_RANGE = /^([A-Za-z]{1,3})(\d+):([A-Za-z]{1,3})(\d+)$/;
const ROW_RANGE = /^(\d+):(\d+)$/;

/** Map a file extension to its Omni Office fragment/renderer kind. */
export function kindForExtension(ext: string): OmniFragmentKind | null {
  switch (ext.toLowerCase()) {
    case "docx":
      return "docx";
    case "xlsx":
    case "csv":
    case "tsv":
      return "sheet";
    case "pptx":
      return "pptx";
    case "pdf":
      return "pdf";
    default:
      return null;
  }
}

export function colToLetter(n: number): string {
  let s = "";
  let v = n;
  while (v > 0) {
    const rem = (v - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    v = Math.floor((v - 1) / 26);
  }
  return s;
}

export function colToIndex(col: string): number {
  let n = 0;
  for (const ch of col.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n;
}

/** Human-readable normalized form ("A1:D10"), for badges. */
export function formatCellRange(range: CellRange): string {
  const from = `${colToLetter(range.sc)}${range.sr}`;
  const to = range.ec > 0 ? `${colToLetter(range.ec)}${range.er}` : `${range.er}`;
  return `${from}:${to}`;
}

function parsePageForm(m: RegExpExecArray): { start: number; end: number } | null {
  const start = parseInt(m[1], 10);
  if (!Number.isFinite(start) || start < 1) return null;
  let end: number;
  if (m[2] === undefined) {
    end = start; // "page=3" ≡ "3~3"
  } else if (m[2] === "") {
    end = OPEN_END; // "page=3~" → to the last page
  } else {
    end = parseInt(m[2], 10);
    if (!Number.isFinite(end) || end < 1) return null;
  }
  // "8~3" is a typo for "3~8" — normalize instead of failing.
  if (end !== OPEN_END && start > end) return { start: end, end: start };
  return { start, end };
}

function parseCellRangeForm(text: string): CellRange | null {
  const m = CELL_RANGE.exec(text.trim());
  if (!m) return null;
  let sc = colToIndex(m[1]);
  let sr = parseInt(m[2], 10);
  let ec = colToIndex(m[3]);
  let er = parseInt(m[4], 10);
  if (!sc || !ec || !sr || !er) return null;
  if (sc > ec) [sc, ec] = [ec, sc];
  if (sr > er) [sr, er] = [er, sr];
  return { sc, sr, ec, er };
}

function parseRowRangeForm(text: string): CellRange | null {
  const m = ROW_RANGE.exec(text.trim());
  if (!m) return null;
  let sr = parseInt(m[1], 10);
  let er = parseInt(m[2], 10);
  if (!sr || !er) return null;
  if (sr > er) [sr, er] = [er, sr];
  return { sc: 1, sr, ec: 0, er };
}

/**
 * Split a link's `path#fragment` across both link channels. Splits at the
 * FIRST "#"; returns null for fragmentless links.
 */
export function splitLinkFragment(linktext: string): { path: string; fragmentRaw: string } | null {
  const hash = linktext.indexOf("#");
  if (hash < 0) return null;
  const rawPath = linktext.slice(0, hash).trim();
  if (!rawPath) return null;
  let path = rawPath;
  let fragmentRaw = linktext.slice(hash + 1).trim();
  try {
    path = decodeURIComponent(rawPath);
  } catch {
    /* keep raw */
  }
  try {
    fragmentRaw = decodeURIComponent(fragmentRaw);
  } catch {
    /* keep raw */
  }
  return { path, fragmentRaw };
}

/** Parse `fragmentRaw` for `kind`; returns null when it matches no form. */
export function parseFragment(raw: string, kind: OmniFragmentKind): ParsedFragment | null {
  const text = raw.trim();
  if (!text) return null;

  if (kind === "pptx" || kind === "pdf" || kind === "docx") {
    if (kind === "pptx" && /^slide=/i.test(text)) {
      const slideMatch = SLIDE_WITH_PREFIX.exec(text);
      const slides = slideMatch ? parsePageForm(slideMatch) : null;
      return slides ? { type: "pages", ...slides, raw: text } : null;
    }
    const m = PAGE_WITH_PREFIX.exec(text) ?? PAGE_BARE.exec(text);
    if (m) {
      const pages = parsePageForm(m);
      if (pages) return { type: "pages", ...pages, raw: text };
      // A malformed explicit "page=..." is unambiguous page syntax; do not
      // reinterpret it as a docx heading lookup.
      if (/^page=/i.test(text)) return null;
    } else if (/^page=/i.test(text)) {
      return null;
    }
    if (kind === "docx") return { type: "heading", text, raw: text };
    return null;
  }

  // sheet
  const bang = text.lastIndexOf("!");
  if (bang > 0) {
    const left = text.slice(0, bang).trim();
    const right = text.slice(bang + 1).trim();
    const range = parseCellRangeForm(right) ?? parseRowRangeForm(right);
    if (range && left) {
      return { type: "sheetRange", sheet: left, range, isRowForm: ROW_RANGE.test(right), raw: text };
    }
  }
  const range = parseCellRangeForm(text) ?? parseRowRangeForm(text);
  if (range) {
    return { type: "sheetRange", range, isRowForm: ROW_RANGE.test(text), raw: text };
  }
  return { type: "sheet", name: text, raw: text };
}

// ---------------------------------------------------------------------------
// CSS declaration size syntax (`|width:50%;min-width:300px`)
// ---------------------------------------------------------------------------

const CSS_SIZE_PROPS = new Set(["width", "min-width", "max-width", "height", "min-height", "max-height"]);
const CSS_VALUE_SAFE = /^[-\d.,%\s()+*/a-z]*$/i;
const CSS_VALUE_BANNED = /(url|expression|var|attr|calc|image|element|image-set)\s*\(|[{}"'@!;]|\/\*|<|>/i;

export interface CssSizeDecls {
  decls: Array<{ prop: string; value: string }>;
}

/**
 * Parse a size-alias string like `width:50%;min-width:300px`. NOT part of the
 * `#fragment` grammar — this is the alias/size layer for `![[file|…]]`.
 */
export function parseCssSizeDecls(alias: string): CssSizeDecls | null {
  const raw = alias.trim();
  if (!raw || !raw.includes(":")) return null;
  const decls: Array<{ prop: string; value: string }> = [];
  for (const part of raw.split(";")) {
    const chunk = part.trim();
    if (!chunk) continue;
    const colon = chunk.indexOf(":");
    if (colon <= 0) return null;
    const prop = chunk.slice(0, colon).trim().toLowerCase();
    const value = chunk.slice(colon + 1).trim();
    if (!CSS_SIZE_PROPS.has(prop)) return null;
    if (!value || value.length > 64) return null;
    if (!CSS_VALUE_SAFE.test(value) || CSS_VALUE_BANNED.test(value)) return null;
    if (/^-?\d+(\.\d+)?$/.test(value)) return null;
    decls.push({ prop, value });
  }
  return decls.length ? { decls } : null;
}
