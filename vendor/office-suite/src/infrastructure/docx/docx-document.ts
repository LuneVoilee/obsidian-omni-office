import JSZip from "jszip";
import { NS, childNS, childrenNS } from "../../core/utils/xml";
import {
  DocxStyleInfo,
  DocxPageSetup,
  HIGHLIGHT_COLOR_NAMES,
  WORD_HIGHLIGHT_COLORS,
  parseDocxPageSetup,
} from "../../domain/docx";
import { IDocxParseContext } from "../../domain/docx/services/ooxml-parser";
import { IDocxSerializeContext } from "../../domain/docx/services/ooxml-serializer";

/**
 * Structures the editor cannot round-trip: the body is regenerated from the
 * ProseMirror schema on save, so anything outside that subset (content
 * controls, bookmarks, comments, fields, tracked changes, footnotes,
 * hyperlinks, nested tables, text boxes, ...) would be silently dropped.
 * Files containing them open read-only instead of being damaged.
 */
function detectUnsupportedStructures(doc: Document): string[] {
  const reasons = new Set<string>();
  let body: Element | null = null;
  try {
    body = doc.getElementsByTagNameNS(NS.w, "body")[0] || null;
  } catch {
    return [];
  }
  if (!body) return [];

  const isW = (el: Element): boolean => el.namespaceURI === NS.w || !el.namespaceURI;
  const add = (reason: string): void => {
    if (reasons.size < 6) reasons.add(reason);
  };
  const supportedPPr = new Set([
    "pStyle",
    "jc",
    "numPr",
    "spacing",
    "ind",
    "sectPr",
    "shd",
    "pBdr",
    "pageBreakBefore",
  ]);
  const supportedRPr = new Set([
    "b",
    "i",
    "u",
    "strike",
    "vertAlign",
    "rFonts",
    "rStyle",
    "color",
    "highlight",
    "sz",
  ]);
  const attrNames = (el: Element): string[] => {
    const out: string[] = [];
    for (let i = 0; i < el.attributes.length; i++) {
      const name = el.attributes.item(i)?.name || "";
      const local = name.includes(":") ? name.split(":").pop()! : name;
      if (local !== "xmlns") out.push(local);
    }
    return out;
  };
  const attrValue = (el: Element, local: string): string | null =>
    el.getAttributeNS(NS.w, local) ?? el.getAttribute(`w:${local}`) ?? el.getAttribute(local);
  const attrsAllowed = (el: Element, allowed: string[]): string | null => {
    for (const name of attrNames(el)) {
      if (!allowed.includes(name)) return name;
    }
    return null;
  };
  const isHexColor = (value: string | null): boolean => !!value && /^[0-9A-Fa-f]{6}$/.test(value);
  // The editor models only a subset of each property; accept a property only
  // when parsing and re-serializing it reproduces the same value.
  const lineSpacingRoundTrips = (value: string): boolean => {
    if (!/^\d+$/.test(value)) return false;
    const n = parseInt(value, 10);
    let mult: string;
    if (Math.abs(n - 240) < 10) mult = "1";
    else if (Math.abs(n - 276) < 10) mult = "1.15";
    else if (Math.abs(n - 360) < 10) mult = "1.5";
    else if (Math.abs(n - 480) < 10) mult = "2";
    else mult = (n / 240).toFixed(2);
    return Math.round(parseFloat(mult) * 240) === n;
  };
  const indentRoundTrips = (value: string): boolean => {
    if (!/^\d+$/.test(value)) return false;
    const n = parseInt(value, 10);
    if (n === 0) return true;
    return n > 0 && 720 * Math.round(n / 720) === n;
  };
  const checkParagraphProps = (pPr: Element): void => {
    for (let i = 0; i < pPr.children.length; i++) {
      const child = pPr.children[i];
      const local = child.localName || "";
      if (local === "rPr") {
        add("paragraph mark formatting (w:pPr/w:rPr)");
        continue;
      }
      if (!supportedPPr.has(local)) {
        add(`unsupported paragraph property (w:${local})`);
        continue;
      }
      if (local === "spacing") {
        const extra = attrsAllowed(child, ["line", "lineRule"]);
        if (extra) {
          add(`paragraph spacing (w:spacing/@w:${extra})`);
          continue;
        }
        const rule = attrValue(child, "lineRule");
        if (rule && rule !== "auto") {
          add("paragraph spacing (w:spacing/@w:lineRule)");
          continue;
        }
        const line = attrValue(child, "line");
        if (line && !lineSpacingRoundTrips(line)) add("paragraph spacing (w:spacing/@w:line)");
      } else if (local === "ind") {
        const extra = attrsAllowed(child, ["left"]);
        if (extra) {
          add(`paragraph indent (w:ind/@w:${extra})`);
          continue;
        }
        const left = attrValue(child, "left");
        if (left && !indentRoundTrips(left)) add("paragraph indent (w:ind/@w:left)");
      } else if (local === "jc") {
        const val = attrValue(child, "val") || "";
        if (val && !["both", "left", "center", "right", "justify"].includes(val)) {
          add(`paragraph alignment (w:jc w:val="${val}")`);
        }
      } else if (local === "numPr") {
        for (let j = 0; j < child.children.length; j++) {
          const n = child.children[j].localName || "";
          if (n !== "ilvl" && n !== "numId") add(`list property (w:${n})`);
        }
      } else if (local === "shd") {
        const extra = attrsAllowed(child, ["val", "color", "fill"]);
        if (extra) {
          add(`paragraph shading (w:shd/@w:${extra})`);
          continue;
        }
        const val = attrValue(child, "val");
        if (val && val !== "clear") {
          add(`paragraph shading (w:shd w:val="${val}")`);
          continue;
        }
        const color = attrValue(child, "color");
        if (color && color !== "auto") add("paragraph shading (w:shd/@w:color)");
      } else if (local === "pBdr") {
        const sides = Array.from(child.children);
        if (sides.length !== 1) {
          add("paragraph borders (w:pBdr)");
          continue;
        }
        const b = sides[0];
        const side = b.localName || "";
        if (side !== "left" && side !== "bottom") {
          add(`paragraph border (w:pBdr/w:${side})`);
          continue;
        }
        const extra = attrsAllowed(b, ["val", "sz", "space", "color"]);
        if (extra) {
          add(`paragraph border (w:pBdr/w:${side}/@w:${extra})`);
          continue;
        }
        const bVal = attrValue(b, "val");
        const bSz = attrValue(b, "sz");
        const bSpace = attrValue(b, "space");
        const bColor = attrValue(b, "color");
        const ok =
          side === "left"
            ? bVal === "single" && bSz === "24" && bSpace === "15" && isHexColor(bColor)
            : bVal === "single" && bSz === "6" && bSpace === "1" && (bColor === null || bColor === "auto");
        if (!ok) add(`paragraph border (w:pBdr/w:${side})`);
      }
    }
  };
  const checkRunProps = (rPr: Element): void => {
    for (let i = 0; i < rPr.children.length; i++) {
      const child = rPr.children[i];
      const local = child.localName || "";
      if (!supportedRPr.has(local)) {
        add(`unsupported run property (w:${local})`);
        continue;
      }
      if (local === "b" || local === "i" || local === "strike") {
        const extra = attrsAllowed(child, ["val"]);
        if (extra) {
          add(`run property (w:${local}/@w:${extra})`);
          continue;
        }
        const val = attrValue(child, "val");
        if (val !== null && !["1", "true", "on", "0", "false", "off"].includes(val)) {
          add(`run property (w:${local} w:val="${val}")`);
        }
      } else if (local === "u") {
        const extra = attrsAllowed(child, ["val"]);
        if (extra) {
          add(`run property (w:u/@w:${extra})`);
          continue;
        }
        const val = attrValue(child, "val");
        if (val !== null && val !== "single" && val !== "none") {
          add(`run property (w:u w:val="${val}")`);
        }
      } else if (local === "vertAlign") {
        const val = attrValue(child, "val");
        if (val !== "subscript" && val !== "superscript") {
          add(`run property (w:vertAlign w:val="${val ?? ""}")`);
        }
      } else if (local === "rFonts") {
        const extra = attrsAllowed(child, ["ascii", "hAnsi"]);
        if (extra) {
          add(`run font (w:rFonts/@w:${extra})`);
          continue;
        }
        const ascii = attrValue(child, "ascii");
        const hansi = attrValue(child, "hAnsi");
        if (!ascii && !hansi) add("run font (w:rFonts)");
        else if (ascii && hansi && ascii !== hansi) add("run font (w:rFonts)");
      } else if (local === "rStyle") {
        const val = attrValue(child, "val");
        if (val !== "CodeChar") add(`run style (w:rStyle w:val="${val ?? ""}")`);
      } else if (local === "color") {
        const extra = attrsAllowed(child, ["val"]);
        if (extra) {
          add(`run color (w:color/@w:${extra})`);
          continue;
        }
        const val = attrValue(child, "val");
        if (!isHexColor(val)) add(`run color (w:color w:val="${val ?? ""}")`);
      } else if (local === "highlight") {
        const extra = attrsAllowed(child, ["val"]);
        if (extra) {
          add(`run highlight (w:highlight/@w:${extra})`);
          continue;
        }
        const val = attrValue(child, "val") || "";
        const lower = val.toLowerCase();
        if (!WORD_HIGHLIGHT_COLORS[val] && !WORD_HIGHLIGHT_COLORS[lower] && !HIGHLIGHT_COLOR_NAMES[lower]) {
          add(`run highlight (w:highlight w:val="${val}")`);
        }
      } else if (local === "sz") {
        const extra = attrsAllowed(child, ["val"]);
        if (extra) {
          add(`run size (w:sz/@w:${extra})`);
          continue;
        }
        const val = attrValue(child, "val") || "";
        if (!/^\d+$/.test(val) || parseInt(val, 10) <= 0) add(`run size (w:sz w:val="${val}")`);
      }
    }
  };
  // Tables are rebuilt from the schema when a cell is edited, so only table
  // properties the serializer reproduces exactly stay editable.
  const checkTableProps = (tbl: Element): void => {
    const tblPr = childNS(tbl, NS.w, "tblPr");
    if (tblPr) {
      for (let i = 0; i < tblPr.children.length; i++) {
        const c = tblPr.children[i];
        const local = c.localName || "";
        if (local === "tblStyle") {
          const val = attrValue(c, "val");
          if (val !== "TableGrid") add(`table style (w:tblStyle w:val="${val ?? ""}")`);
        } else if (local === "jc") {
          const val = attrValue(c, "val");
          if (val !== "left" && val !== "center" && val !== "right") add("table alignment (w:tblPr/w:jc)");
        } else if (local === "tblW") {
          if (attrValue(c, "w") !== "0" || attrValue(c, "type") !== "auto") add("table width (w:tblPr/w:tblW)");
        } else {
          add(`table property (w:tblPr/w:${local})`);
        }
      }
    }
    const tblGrid = childNS(tbl, NS.w, "tblGrid");
    if (tblGrid) {
      for (let i = 0; i < tblGrid.children.length; i++) {
        const gc = tblGrid.children[i];
        if ((gc.localName || "") !== "gridCol" || attrValue(gc, "w") !== "2000") {
          add("table grid (w:tblGrid)");
          break;
        }
      }
    }
    for (const tr of childrenNS(tbl, NS.w, "tr")) {
      const trPr = childNS(tr, NS.w, "trPr");
      if (trPr && trPr.children.length > 0) {
        add("table row properties (w:trPr)");
        break;
      }
      for (const tc of childrenNS(tr, NS.w, "tc")) {
        const tcPr = childNS(tc, NS.w, "tcPr");
        if (!tcPr) continue;
        for (let i = 0; i < tcPr.children.length; i++) {
          const c = tcPr.children[i];
          const local = c.localName || "";
          if (local === "gridSpan") continue;
          if (local === "shd") {
            const extra = attrsAllowed(c, ["val", "color", "fill"]);
            if (extra) {
              add(`table cell shading (w:shd/@w:${extra})`);
              continue;
            }
            const val = attrValue(c, "val");
            const color = attrValue(c, "color");
            if ((val && val !== "clear") || (color && color !== "auto")) add("table cell shading (w:shd)");
          } else {
            add(`table cell property (w:tcPr/w:${local})`);
          }
        }
      }
    }
  };
  const forbidden: Record<string, string> = {
    sdt: "content controls (w:sdt)",
    bookmarkStart: "bookmarks",
    bookmarkEnd: "bookmarks",
    commentRangeStart: "comments",
    commentRangeEnd: "comments",
    commentReference: "comments",
    footnoteReference: "footnotes / endnotes",
    endnoteReference: "footnotes / endnotes",
    instrText: "field codes",
    fldChar: "field codes",
    fldSimple: "fields",
    ins: "tracked changes",
    del: "tracked changes",
    moveFrom: "tracked changes",
    moveTo: "tracked changes",
    sym: "symbol runs",
    object: "embedded objects",
    pict: "legacy pictures",
    txbxContent: "text boxes",
    smartTag: "smart tags",
    hyperlink: "hyperlinks",
  };
  const walk = (el: Element, inTable: boolean, inDrawing: boolean): void => {
    for (let i = 0; i < el.children.length; i++) {
      const child = el.children[i];
      const local = child.localName || "";
      if (local === "drawing" || local === "AlternateContent") {
        if (local === "AlternateContent") add("AlternateContent (text boxes / shapes)");
        continue; // opaque XML kept verbatim as the image node's drawingXml
      }
      if (isW(child)) {
        if (local === "pPr") {
          checkParagraphProps(child);
          continue;
        }
        if (local === "rPr") {
          checkRunProps(child);
          continue;
        }
        if (local === "br") {
          const brType = attrValue(child, "type");
          if (brType && brType.toLowerCase() === "column") {
            // Column breaks are projected to page_break nodes and would be
            // written back as <w:br w:type="page"/>; open read-only instead.
            add('column breaks (w:br w:type="column")');
          } else if (attrValue(child, "clear")) {
            add("line breaks with clear attribute (w:br/@w:clear)");
          }
        }
        const label = forbidden[local];
        if (label) add(label);
        if (local === "tbl" && inTable) add("nested tables");
        if (local === "tbl") checkTableProps(child);
      }
      walk(child, inTable || (isW(child) && local === "tbl"), inDrawing);
    }
  };
  walk(body, false, false);

  for (let i = 0; i < body.children.length; i++) {
    const child = body.children[i];
    const local = child.localName || "";
    if (!isW(child)) continue;
    if (local !== "p" && local !== "tbl" && local !== "sectPr") {
      add(`unsupported block element (w:${local})`);
    }
  }
  return Array.from(reasons);
}

/**
 * Wraps a .docx file's zip contents. Keeps the *entire* document.xml DOM tree
 * around and only mutates the <w:body> subtree on save, so headers, footers,
 * sectPr, styles.xml, numbering.xml, media, theme, etc. all pass through
 * untouched even though our editor only understands a subset of Word features.
 */
export class DocxDocument implements IDocxParseContext, IDocxSerializeContext {
  zip: JSZip;
  documentXmlDoc: Document;
  relsXmlDoc: Document | null;
  stylesXmlDoc: Document | null = null;
  numberingXmlDoc: Document | null = null;
  mediaCache = new Map<string, string>(); // rId -> data URL, populated lazily
  private originalSectPr: Element | null = null;
  private styleMap = new Map<string, DocxStyleInfo>();
  private readOnlyReasons: string[] = [];
  /**
   * Parsed ProseMirror block node -> original OOXML element. ProseMirror keeps
   * node identity for untouched blocks across transactions, so unmodified
   * paragraphs/tables can be written back verbatim instead of being rebuilt
   * from the editor subset (which would drop unmodelled properties).
   */
  private blockSources = new WeakMap<object, Element>();

  private constructor(
    zip: JSZip,
    documentXmlDoc: Document,
    relsXmlDoc: Document | null,
    stylesXmlDoc: Document | null,
    numberingXmlDoc: Document | null
  ) {
    this.zip = zip;
    this.documentXmlDoc = documentXmlDoc;
    this.relsXmlDoc = relsXmlDoc;
    this.stylesXmlDoc = stylesXmlDoc;
    this.numberingXmlDoc = numberingXmlDoc;
    this.originalSectPr = this.findSectPr();
    this.parseStyles();
    this.readOnlyReasons = detectUnsupportedStructures(this.documentXmlDoc);
  }

  /** Non-empty when saving would drop structures outside the editor's subset. */
  getReadOnlyReasons(): string[] {
    return this.readOnlyReasons.slice();
  }

  isReadOnly(): boolean {
    return this.readOnlyReasons.length > 0;
  }

  static async load(data: ArrayBuffer): Promise<DocxDocument> {
    const zip = await JSZip.loadAsync(data);
    const docXmlFile = zip.file("word/document.xml");
    if (!docXmlFile) {
      throw new Error("Not a valid .docx file: word/document.xml is missing.");
    }
    const docXmlText = await docXmlFile.async("text");
    const parser = new DOMParser();
    const documentXmlDoc = parser.parseFromString(docXmlText, "application/xml");
    if (documentXmlDoc.getElementsByTagName("parsererror").length) {
      throw new Error("Failed to parse word/document.xml (file may be corrupt).");
    }

    let relsXmlDoc: Document | null = null;
    const relsFile = zip.file("word/_rels/document.xml.rels");
    if (relsFile) {
      const relsText = await relsFile.async("text");
      relsXmlDoc = parser.parseFromString(relsText, "application/xml");
    }

    let stylesXmlDoc: Document | null = null;
    const stylesFile = zip.file("word/styles.xml");
    if (stylesFile) {
      try {
        const stylesText = await stylesFile.async("text");
        stylesXmlDoc = parser.parseFromString(stylesText, "application/xml");
      } catch {
        // styles.xml optional
      }
    }

    let numberingXmlDoc: Document | null = null;
    const numberingFile = zip.file("word/numbering.xml");
    if (numberingFile) {
      try {
        const numText = await numberingFile.async("text");
        numberingXmlDoc = parser.parseFromString(numText, "application/xml");
      } catch {
        // numbering.xml optional
      }
    }

    return new DocxDocument(zip, documentXmlDoc, relsXmlDoc, stylesXmlDoc, numberingXmlDoc);
  }

  private parseStyles(): void {
    if (!this.stylesXmlDoc) return;
    const styles = this.stylesXmlDoc.getElementsByTagNameNS(NS.w, "style");
    for (let i = 0; i < styles.length; i++) {
      const styleEl = styles[i];
      const styleId = styleEl.getAttributeNS(NS.w, "styleId") || styleEl.getAttribute("w:styleId");
      if (!styleId) continue;

      const info: DocxStyleInfo = {};
      const nameEl = styleEl.getElementsByTagNameNS(NS.w, "name")[0];
      if (nameEl) {
        info.name = nameEl.getAttributeNS(NS.w, "val") || nameEl.getAttribute("w:val") || undefined;
      }

      const rPr = styleEl.getElementsByTagNameNS(NS.w, "rPr")[0];
      if (rPr) {
        const colorEl = rPr.getElementsByTagNameNS(NS.w, "color")[0];
        const colorVal = colorEl?.getAttributeNS(NS.w, "val") || colorEl?.getAttribute("w:val");
        if (colorVal && colorVal !== "auto") {
          info.color = `#${colorVal}`;
        }

        const rFonts = rPr.getElementsByTagNameNS(NS.w, "rFonts")[0];
        const font = rFonts?.getAttributeNS(NS.w, "ascii") || rFonts?.getAttribute("w:ascii");
        if (font) info.fontFamily = font;

        const szEl = rPr.getElementsByTagNameNS(NS.w, "sz")[0];
        const szVal = szEl?.getAttributeNS(NS.w, "val") || szEl?.getAttribute("w:val");
        if (szVal) info.fontSizePt = parseInt(szVal, 10) / 2;

        const bEl = rPr.getElementsByTagNameNS(NS.w, "b")[0];
        if (bEl && bEl.getAttributeNS(NS.w, "val") !== "0" && bEl.getAttribute("w:val") !== "0") {
          info.bold = true;
        }

        const iEl = rPr.getElementsByTagNameNS(NS.w, "i")[0];
        if (iEl && iEl.getAttributeNS(NS.w, "val") !== "0" && iEl.getAttribute("w:val") !== "0") {
          info.italic = true;
        }
      }

      this.styleMap.set(styleId, info);
    }
  }

  getStyle(styleId: string): DocxStyleInfo | null {
    return this.styleMap.get(styleId) ?? null;
  }

  /** Parser hook: remember the source element for a parsed ProseMirror node. */
  registerBlockSource(node: unknown, element: Element): void {
    if (!node || typeof node !== "object") return;
    try {
      this.blockSources.set(node as object, element.cloneNode(true) as Element);
    } catch {
      /* ignore un-cloneable nodes */
    }
  }

  /** Serializer hook: original XML for an untouched block, if known. */
  getOriginalBlockElement(node: unknown): Element | null {
    if (!node || typeof node !== "object") return null;
    return this.blockSources.get(node as object) ?? null;
  }

  get body(): Element {
    const body = this.documentXmlDoc.getElementsByTagNameNS(NS.w, "body")[0];
    if (!body) throw new Error("word/document.xml has no <w:body>.");
    return body;
  }

  /** Resolve a relationship id (e.g. an image rId) to its zip target path. */
  resolveRelTarget(rId: string): string | null {
    if (!this.relsXmlDoc) return null;
    const rels = this.relsXmlDoc.getElementsByTagName("Relationship");
    for (let i = 0; i < rels.length; i++) {
      if (rels[i].getAttribute("Id") === rId) {
        const target = rels[i].getAttribute("Target");
        if (!target) return null;
        return target.startsWith("/") ? target.slice(1) : `word/${target}`;
      }
    }
    return null;
  }

  /** Load an embedded media file (image) as a data URL, cached. */
  async getMediaDataUrl(rId: string): Promise<string | null> {
    if (this.mediaCache.has(rId)) return this.mediaCache.get(rId)!;
    const path = this.resolveRelTarget(rId);
    if (!path) return null;
    const file = this.zip.file(path);
    if (!file) return null;
    const base64 = await file.async("base64");
    const ext = path.split(".").pop()?.toLowerCase() ?? "png";
    const mime =
      {
        png: "image/png",
        jpg: "image/jpeg",
        jpeg: "image/jpeg",
        gif: "image/gif",
        bmp: "image/bmp",
        svg: "image/svg+xml",
      }[ext] ?? "application/octet-stream";
    const dataUrl = `data:${mime};base64,${base64}`;
    this.mediaCache.set(rId, dataUrl);
    return dataUrl;
  }

  /** Add a new media file (e.g. image) into the zip archive and register it in relationships. */
  async addMediaFile(data: ArrayBuffer | Uint8Array, ext: string): Promise<{ rId: string; dataUrl: string }> {
    if (!this.relsXmlDoc) {
      const parser = new DOMParser();
      this.relsXmlDoc = parser.parseFromString(
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>`,
        "application/xml"
      );
    }

    const rels = this.relsXmlDoc.getElementsByTagName("Relationship");
    let maxId = 0;
    for (let i = 0; i < rels.length; i++) {
      const idStr = rels[i].getAttribute("Id");
      if (idStr && idStr.startsWith("rId")) {
        const num = parseInt(idStr.slice(3), 10);
        if (!isNaN(num) && num > maxId) maxId = num;
      }
    }
    const rId = `rId${maxId + 1}`;
    const cleanExt = (ext || "png").toLowerCase().replace(".", "");
    const filename = `image_${Date.now()}_${maxId + 1}.${cleanExt}`;
    const zipPath = `word/media/${filename}`;

    this.zip.file(zipPath, data);

    const relEl = this.relsXmlDoc.createElementNS(null, "Relationship");
    relEl.setAttribute("Id", rId);
    relEl.setAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image");
    relEl.setAttribute("Target", `media/${filename}`);
    this.relsXmlDoc.documentElement.appendChild(relEl);

    const mime =
      {
        png: "image/png",
        jpg: "image/jpeg",
        jpeg: "image/jpeg",
        gif: "image/gif",
        bmp: "image/bmp",
        svg: "image/svg+xml",
        webp: "image/webp",
      }[cleanExt] ?? "image/png";

    const bytes = data instanceof Uint8Array ? data : new Uint8Array(data);
    let binary = "";
    const len = bytes.byteLength;
    for (let i = 0; i < len; i++) {
      binary += String.fromCharCode(bytes[i]);
    }
    const base64 = btoa(binary);
    const dataUrl = `data:${mime};base64,${base64}`;
    this.mediaCache.set(rId, dataUrl);

    return { rId, dataUrl };
  }

  /** Determine if a given numId is a bullet list or ordered (decimal) list */
  getListFormat(numId: string): "bullet" | "ordered" {
    if (!this.numberingXmlDoc) return numId === "2" ? "ordered" : "bullet";
    const nums = this.numberingXmlDoc.getElementsByTagNameNS(NS.w, "num");
    for (let i = 0; i < nums.length; i++) {
      const id = nums[i].getAttributeNS(NS.w, "numId") || nums[i].getAttribute("w:numId");
      if (id === numId) {
        const absEl =
          nums[i].getElementsByTagNameNS(NS.w, "abstractNumId")[0] ||
          nums[i].querySelector("abstractNumId");
        const absId = absEl?.getAttributeNS(NS.w, "val") || absEl?.getAttribute("w:val");
        if (absId) {
          const absNums = this.numberingXmlDoc.getElementsByTagNameNS(NS.w, "abstractNum");
          for (let j = 0; j < absNums.length; j++) {
            const currentAbsId =
              absNums[j].getAttributeNS(NS.w, "abstractNumId") ||
              absNums[j].getAttribute("w:abstractNumId");
            if (currentAbsId === absId) {
              const lvl = absNums[j].getElementsByTagNameNS(NS.w, "lvl")[0] || absNums[j].querySelector("lvl");
              const numFmt = lvl?.getElementsByTagNameNS(NS.w, "numFmt")[0] || lvl?.querySelector("numFmt");
              const fmtVal = numFmt?.getAttributeNS(NS.w, "val") || numFmt?.getAttribute("w:val");
              if (
                fmtVal === "decimal" ||
                fmtVal === "lowerLetter" ||
                fmtVal === "upperLetter" ||
                fmtVal === "lowerRoman" ||
                fmtVal === "upperRoman"
              ) {
                return "ordered";
              }
              return "bullet";
            }
          }
        }
      }
    }
    return numId === "2" ? "ordered" : "bullet";
  }

  /** Return the appropriate numId for bullet ("1") or ordered ("2") lists, ensuring numbering.xml exists */
  getOrCreateNumId(kind: "bullet" | "ordered"): string {
    this.ensureNumberingXml();
    return kind === "bullet" ? "1" : "2";
  }

  private ensureNumberingXml(): void {
    if (!this.numberingXmlDoc) {
      const defaultNumbering = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:abstractNum w:abstractNumId="1">
    <w:multiLevelType w:val="hybridMultilevel"/>
    <w:lvl w:ilvl="0">
      <w:start w:val="1"/>
      <w:numFmt w:val="bullet"/>
      <w:lvlText w:val=""/>
      <w:lvlJc w:val="left"/>
      <w:pPr>
        <w:ind w:left="720" w:hanging="360"/>
      </w:pPr>
      <w:rPr>
        <w:rFonts w:ascii="Symbol" w:hAnsi="Symbol" w:hint="default"/>
      </w:rPr>
    </w:lvl>
  </w:abstractNum>
  <w:abstractNum w:abstractNumId="2">
    <w:multiLevelType w:val="hybridMultilevel"/>
    <w:lvl w:ilvl="0">
      <w:start w:val="1"/>
      <w:numFmt w:val="decimal"/>
      <w:lvlText w:val="%1."/>
      <w:lvlJc w:val="left"/>
      <w:pPr>
        <w:ind w:left="720" w:hanging="360"/>
      </w:pPr>
    </w:lvl>
  </w:abstractNum>
  <w:num w:numId="1">
    <w:abstractNumId w:val="1"/>
  </w:num>
  <w:num w:numId="2">
    <w:abstractNumId w:val="2"/>
  </w:num>
</w:numbering>`;

      const parser = new DOMParser();
      this.numberingXmlDoc = parser.parseFromString(defaultNumbering, "application/xml");
    }

    // Ensure relationship for numbering.xml in document.xml.rels
    if (this.relsXmlDoc) {
      let hasRel = false;
      const rels = this.relsXmlDoc.getElementsByTagName("Relationship");
      for (let i = 0; i < rels.length; i++) {
        const target = rels[i].getAttribute("Target");
        if (target === "numbering.xml" || target === "word/numbering.xml") {
          hasRel = true;
          break;
        }
      }
      if (!hasRel) {
        let maxId = 0;
        for (let i = 0; i < rels.length; i++) {
          const idStr = rels[i].getAttribute("Id");
          if (idStr && idStr.startsWith("rId")) {
            const num = parseInt(idStr.slice(3), 10);
            if (!isNaN(num) && num > maxId) maxId = num;
          }
        }
        const relEl = this.relsXmlDoc.createElementNS(null, "Relationship");
        relEl.setAttribute("Id", `rId${maxId + 1}`);
        relEl.setAttribute(
          "Type",
          "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering"
        );
        relEl.setAttribute("Target", "numbering.xml");
        this.relsXmlDoc.documentElement.appendChild(relEl);
      }
    }
  }

  /** Replace <w:body>'s children with newly-built ones and serialize the whole docx back to bytes. */
  async save(newBodyChildren: Element[]): Promise<ArrayBuffer> {
    if (this.readOnlyReasons.length > 0) {
      throw new Error(
        `This document was opened read-only (${this.readOnlyReasons[0]}) and cannot be saved safely.`
      );
    }
    const body = this.body;
    while (body.firstChild) body.removeChild(body.firstChild);
    for (const child of newBodyChildren) body.appendChild(child);

    const serializer = new XMLSerializer();
    const xmlString = serializer.serializeToString(this.documentXmlDoc);
    this.zip.file("word/document.xml", xmlString);

    if (this.numberingXmlDoc) {
      const numString = serializer.serializeToString(this.numberingXmlDoc);
      this.zip.file("word/numbering.xml", numString);
    }

    if (this.relsXmlDoc) {
      const relsString = serializer.serializeToString(this.relsXmlDoc);
      this.zip.file("word/_rels/document.xml.rels", relsString);
    }

    return this.zip.generateAsync({ type: "arraybuffer", compression: "DEFLATE" });
  }

  private findSectPr(): Element | null {
    try {
      const body = this.body;
      for (let i = body.children.length - 1; i >= 0; i--) {
        if (body.children[i].localName === "sectPr" && body.children[i].namespaceURI === NS.w) {
          return body.children[i].cloneNode(true) as Element;
        }
      }
    } catch {
      // Body may not be available yet
    }
    return null;
  }

  /** The trailing <w:sectPr> (page setup) that must be preserved as the final body child. */
  getSectPr(): Element | null {
    if (this.originalSectPr) {
      return this.originalSectPr.cloneNode(true) as Element;
    }
    return this.findSectPr();
  }

  /** Extract page size and margin parameters matching Microsoft Word's layout. */
  getPageSetup(): DocxPageSetup {
    return parseDocxPageSetup(this.getSectPr());
  }

  createEl(localName: string): Element {
    return this.documentXmlDoc.createElementNS(NS.w, `w:${localName}`);
  }

  setAttr(el: Element, localName: string, value: string): void {
    el.setAttributeNS(NS.w, `w:${localName}`, value);
  }

  setXmlAttr(el: Element, localName: string, value: string): void {
    el.setAttributeNS(NS.xml, `xml:${localName}`, value);
  }
}
