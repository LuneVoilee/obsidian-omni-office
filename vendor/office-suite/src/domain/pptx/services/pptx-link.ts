/**
 * Hyperlink safety for PPTX runs.
 *
 * `a:hlinkClick` carries a relationship id (`r:id`) that points either at an
 * external target (TargetMode="External", usually an absolute URL) or at an
 * internal part (slide, file, ...), plus an `action` attribute that is often a
 * `ppaction://...` command rather than a URL. Neither may be written straight
 * into an anchor's href: `javascript:`, `file:`, `pfile:` or arbitrary custom
 * schemes would become clickable in the Electron renderer.
 *
 * Only http(s) and mailto links are exposed to the UI; everything else is
 * dropped, leaving the run as plain text.
 */

const ALLOWED_PROTOCOLS = new Set(["http:", "https:", "mailto:"]);

export function sanitizeExternalHyperlinkUrl(
  raw: string | null | undefined
): string | undefined {
  if (!raw) return undefined;
  // Browsers ignore ASCII control characters and whitespace inside schemes
  // (e.g. "java\nscript:"), so strip them before parsing.
  const compact = raw.replace(/[\u0000-\u0020\u007f]+/g, "");
  if (!compact) return undefined;

  let parsed: URL;
  try {
    parsed = new URL(compact);
  } catch {
    return undefined;
  }

  if (!ALLOWED_PROTOCOLS.has(parsed.protocol.toLowerCase())) {
    return undefined;
  }
  if (parsed.protocol === "mailto:" && !parsed.pathname) {
    return undefined;
  }
  return compact;
}

export function isSafeExternalHyperlink(url: string | null | undefined): boolean {
  return sanitizeExternalHyperlinkUrl(url) !== undefined;
}
