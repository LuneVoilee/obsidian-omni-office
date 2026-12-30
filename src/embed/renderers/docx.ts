import { DOMSerializer, Fragment, type Node as PMNode } from "prosemirror-model";
import {
  docxSchema,
  docxToProseMirrorDoc,
} from "../../../vendor/office-suite/src/domain/docx";
import { DocxDocument } from "../../../vendor/office-suite/src/infrastructure/docx/docx-document";
import type { ParsedFragment } from "../fragment";
import type { EmbedRenderContext } from "../types";

/** Split top-level blocks into 1-based pages at explicit page-break nodes. */
export function splitDocxPages(blocks: PMNode[]): PMNode[][] {
  const pages: PMNode[][] = [[]];
  for (const block of blocks) {
    if (block.type.name === "page_break") {
      pages.push([]);
      continue;
    }
    pages[pages.length - 1].push(block);
  }
  return pages;
}

/**
 * Select the top-level blocks to render for a DOCX fragment:
 *  - heading: that heading plus its section until the next heading of equal or
 *    higher level (case-insensitive substring match);
 *  - pages: blocks between explicit page breaks (1-based, inclusive; when the
 *    document has no explicit page breaks Word's layout pages are unknowable
 *    from OOXML flow alone, so the whole document is returned);
 *  - otherwise: the whole document.
 */
export function selectDocxBlocks(pmDoc: PMNode, fragment?: ParsedFragment): PMNode[] {
  const all: PMNode[] = [];
  pmDoc.forEach((child) => all.push(child));

  if (fragment && fragment.type === "pages") {
    const pages = splitDocxPages(all);
    if (pages.length > 1) {
      const start = Math.max(1, Math.floor(fragment.start));
      const end = fragment.end === Number.POSITIVE_INFINITY
        ? pages.length
        : Math.min(pages.length, Math.floor(fragment.end));
      const selected: PMNode[] = [];
      for (let p = start; p <= end; p++) selected.push(...(pages[p - 1] ?? []));
      return selected.length ? selected : all;
    }
    return all;
  }

  if (!fragment || fragment.type !== "heading") return all;
  const needle = fragment.text.trim().toLowerCase();
  if (!needle) return all;
  const idx = all.findIndex(
    (node) => node.type.name === "heading" && node.textContent.toLowerCase().includes(needle),
  );
  if (idx < 0) return all;

  const level = Number(all[idx].attrs.level) || 1;
  const selected: PMNode[] = [all[idx]];
  for (let i = idx + 1; i < all.length; i++) {
    const node = all[i];
    if (node.type.name === "heading" && (Number(node.attrs.level) || 1) <= level) break;
    selected.push(node);
  }
  return selected;
}

/** Lightweight read-only DOCX embed: static ProseMirror DOM, no editor. */
export async function renderDocxEmbed(ctx: EmbedRenderContext): Promise<void> {
  const bytes = await ctx.plugin.app.vault.readBinary(ctx.file);
  if (ctx.isStale()) return;

  let doc: DocxDocument | null = await DocxDocument.load(bytes);
  if (ctx.isStale()) {
    doc = null;
    return;
  }

  let pmDoc: PMNode | null = null;
  try {
    pmDoc = await docxToProseMirrorDoc(doc);
  } finally {
    // Release the parsed document/zip references as soon as the ProseMirror
    // tree exists — the read-only renderer never saves back.
    const cache = (doc as unknown as { mediaCache?: Map<string, string> }).mediaCache;
    if (cache && typeof cache.clear === "function") {
      // Keep image data URLs (they are embedded in node attrs already).
      cache.clear();
    }
    doc = null;
  }
  if (ctx.isStale() || !pmDoc) return;

  const blocks = selectDocxBlocks(pmDoc, ctx.fragment);
  const container = document.createElement("div");
  container.className = "omni-docx-readonly";

  if (blocks.length > 0) {
    const serializer = DOMSerializer.fromSchema(docxSchema);
    const fragment = serializer.serializeFragment(Fragment.fromArray(blocks), {
      document,
    });
    container.appendChild(fragment);
  }
  ctx.stage.appendChild(container);
  // Drop the ProseMirror tree reference once the static DOM exists.
  pmDoc = null;
}
