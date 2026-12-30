import { shiftSource, moveGrid, obstruction, type Shift } from "../../../../../src/formula/structure";
import { FormulaSession } from "../../../../../src/formula/adapter";
import { readNames, expandGroups, materialize, workbookXml, preserveXml } from "../../../../../src/formula/ooxml";
import JSZip from "jszip";
import {
  WorkbookData,
  SheetData,
  CellData,
  cellKey,
  a1ToCoord,
  coordToA1,
  evaluateWorkbookFormulas,
  defaultXlsxService,
  formatCellValue,
  CellStyle,
} from "../../domain/spreadsheet";
import { XlsxStyleService } from "../../domain/spreadsheet/services/xlsx-style-service";
import { serialToDateString } from "../../domain/spreadsheet/formula/workbook-evaluator";
import { escapeXml } from "../../core/utils/xml";

const MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PKG_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

/** Format static date cells (no formula) once the workbook is known. */
function refreshStaticDateFormats(workbook: WorkbookData): void {
  const date1904 = workbook.date1904 === true;
  for (const sheet of workbook.sheets) {
    for (const key in sheet.cells) {
      const cell = sheet.cells[key];
      if (!cell || cell.formula) continue;
      if (cell.style?.numberFormat === "date" && typeof cell.value === "number") {
        cell.formatted = serialToDateString(cell.value, date1904);
      }
    }
  }
}

function getParser(): DOMParser {
  return typeof DOMParser !== "undefined"
    ? new DOMParser()
    : new (globalThis as any).DOMParser();
}

function getSerializer(): XMLSerializer {
  return typeof XMLSerializer !== "undefined"
    ? new XMLSerializer()
    : new (globalThis as any).XMLSerializer();
}

function serializeXml(doc: Document): string {
  let out = getSerializer().serializeToString(doc);
  if (!out.startsWith("<?xml")) {
    out = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + out;
  }
  return out;
}

/** Resolve a relationship target relative to the `xl/` workbook part. */
function normalizePartTarget(target: string): string {
  let t = target.replace(/\\/g, "/");
  if (t.startsWith("/")) return t.slice(1);
  const parts = `xl/${t}`.split("/");
  const out: string[] = [];
  for (const part of parts) {
    if (!part || part === ".") continue;
    if (part === "..") out.pop();
    else out.push(part);
  }
  return out.join("/");
}

function copyAttributes(target: Element, source: Element | null, skip: Set<string>): void {
  if (!source || !source.attributes) return;
  for (let i = 0; i < source.attributes.length; i++) {
    const attr = source.attributes.item(i);
    if (!attr || skip.has(attr.name)) continue;
    try {
      target.setAttribute(attr.name, attr.value);
    } catch {
      /* skip namespace-declaring attributes */
    }
  }
}

function localNameOf(el: Element): string {
  return el.localName || (el.nodeName || "").split(":").pop() || "";
}

/** True when a formula-result string is an Excel error code (#REF!, #N/A, ...). */
function isErrorLiteral(value: string): boolean {
  return /^#[A-Z0-9\/]+[!?]$/.test(value);
}

/** Deep-enough clone of a cell for edit-baseline comparisons. */
function cloneCell(cell: CellData): CellData {
  return {
    ...cell,
    ...(cell.style ? { style: { ...cell.style } } : {}),
  };
}

function cloneSheet(sheet: SheetData): SheetData {
  const cells: Record<string, CellData> = {};
  for (const key in sheet.cells) {
    const cell = sheet.cells[key];
    if (cell) cells[key] = cloneCell(cell);
  }
  return {
    ...sheet,
    cells,
    colWidths: { ...sheet.colWidths },
    rowHeights: { ...sheet.rowHeights },
    ...(sheet.merges ? { merges: sheet.merges.map((m) => ({ ...m })) } : {}),
  };
}

/** Stable signature of the editable fields of a cell (formatted is derived). */
function cellSignature(cell: CellData | undefined): string {
  if (!cell) return "";
  return JSON.stringify([cell.value, !!cell.error, cell.shared, cell.formula ?? null, cell.style ?? null, cell.rawStyleIndex ?? null]);
}

function cellUnchanged(current: CellData | undefined, baseline: CellData | undefined): boolean {
  if (!current && !baseline) return true;
  if (!current || !baseline) return false;
  return cellSignature(current) === cellSignature(baseline);
}

interface SheetMeta {
  name: string;
  rId: string;
  sheetId: number;
  path: string;
  kind: "worksheet" | "unsupported";
  root: Element | null;
}

/** Appends new shared strings while keeping original rich-text `<si>` entries intact. */
class SharedStringsPatcher {
  private doc: Document | null;
  private root: Element | null;
  private texts: string[] = [];
  private indexByText = new Map<string, number>();
  private changed = false;

  constructor(doc: Document | null, texts: string[]) {
    this.doc = doc;
    this.root = doc ? doc.documentElement : null;
    this.texts = texts.slice();
    for (let i = 0; i < texts.length; i++) {
      if (!this.indexByText.has(texts[i])) this.indexByText.set(texts[i], i);
    }
  }

  getDocument(): Document | null {
    return this.doc;
  }

  getTexts(): string[] {
    return this.texts;
  }

  getIndex(text: string): number {
    const existing = this.indexByText.get(text);
    if (existing !== undefined) return existing;
    if (!this.doc) {
      this.doc = getParser().parseFromString(
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<sst xmlns="${MAIN_NS}" count="0" uniqueCount="0"/>`,
        "application/xml"
      );
      this.root = this.doc.documentElement;
    }
    const si = this.doc.createElementNS(MAIN_NS, "si");
    const t = this.doc.createElementNS(MAIN_NS, "t");
    if (/^\s|\s$|\n/.test(text)) t.setAttribute("xml:space", "preserve");
    t.appendChild(this.doc.createTextNode(text));
    si.appendChild(t);
    this.root!.appendChild(si);
    const idx = this.texts.length;
    this.texts.push(text);
    this.indexByText.set(text, idx);
    this.changed = true;
    return idx;
  }

  /** True when the shared-strings part must be written back to the zip. */
  needsWrite(totalRefs: number): boolean {
    return this.root !== null && (this.changed || this.root.getAttribute("count") !== String(totalRefs));
  }

  serialize(totalRefs: number): string {
    if (this.root) {
      const siNodes =
        typeof this.root.getElementsByTagNameNS === "function"
          ? this.root.getElementsByTagNameNS(MAIN_NS, "si")
          : this.root.getElementsByTagName("si");
      const unique = siNodes.length || this.texts.length;
      this.root.setAttribute("count", String(totalRefs));
      this.root.setAttribute("uniqueCount", String(unique));
    }
    return this.doc ? serializeXml(this.doc) : "";
  }
}

export class XlsxDocument {
  private sourceBytes?:ArrayBuffer|Uint8Array;
  checkShift(op:Shift):string|undefined {
    return obstruction(this.workbookData,op,Array.from(this.originalWsDocs.values()),Object.keys(this.zip.files));
  }
  visible(id:string):boolean {
    const node=Array.from(this.wbDoc?.getElementsByTagName('sheet')??[])[Number(id.replace('sheet_',''))-1];
    return !['hidden','veryHidden'].includes(node?.getAttribute('state')??'');
  }
  private pendingBaseline?:Map<string,SheetData>;
  commitSave():void { if(this.pendingBaseline)this.baselineById=this.pendingBaseline; this.pendingBaseline=undefined; }
  private rawWorkbook = "";
  private rawSheets = new Map<string,string>();
  private imported = new Map<string,SheetData>();
  formulas?: FormulaSession;
  destroy(): void { this.formulas?.destroy(); this.formulas=undefined; }
  private zip: JSZip;
  private workbookData: WorkbookData;
  private styleService: XlsxStyleService;
  private originalWsDocs: Map<string, Document>;
  private sheetsMeta: SheetMeta[] = [];
  /** Loaded state per sheet id: cells whose content still matches are written verbatim. */
  private readonly loadedSheetIds = new Set<string>();
  private baselineById = new Map<string, SheetData>();
  private wbDoc: Document | null = null;
  private wbRelsDoc: Document | null = null;
  private sstDoc: Document | null = null;
  private sstTexts: string[] = [];
  private stylesDoc: Document | null = null;
  private contentTypesDoc: Document | null = null;
  private readOnlyReasons: string[] = [];

  private constructor(
    zip: JSZip,
    workbookData: WorkbookData,
    styleService: XlsxStyleService,
    originalWsDocs: Map<string, Document>
  ) {
    this.zip = zip;
    this.workbookData = workbookData;
    this.styleService = styleService;
    this.originalWsDocs = originalWsDocs;
  }

  static async load(bytes: ArrayBuffer | Uint8Array, live=false, sourceOnly=false): Promise<XlsxDocument> {
    const zip = await JSZip.loadAsync(bytes);
    const parser = getParser();

    // 0. Styles Table
    let styleService = new XlsxStyleService();
    let stylesDoc: Document | null = null;
    const stylesFile = zip.file("xl/styles.xml");
    if (stylesFile) {
      const stylesXml = await stylesFile.async("text");
      stylesDoc = parser.parseFromString(stylesXml, "application/xml");
      styleService = new XlsxStyleService(stylesXml);
    }

    // 1. Shared Strings Table
    const sharedStrings: string[] = [];
    let sstDoc: Document | null = null;
    const sstFile = zip.file("xl/sharedStrings.xml");
    if (sstFile) {
      const sstXml = await sstFile.async("text");
      sstDoc = parser.parseFromString(sstXml, "application/xml");
      const siNodes = sstDoc.getElementsByTagName("si");
      for (let i = 0; i < siNodes.length; i++) {
        const tNodes = siNodes[i].getElementsByTagName("t");
        let text = "";
        for (let j = 0; j < tNodes.length; j++) {
          text += tNodes[j].textContent || "";
        }
        sharedStrings.push(text);
      }
    }

    // 2. Workbook.xml: Sheets & Relationships
    const wbFile = zip.file("xl/workbook.xml");
    if (!wbFile) {
      throw new Error("Invalid .xlsx: xl/workbook.xml not found.");
    }
    const wbXml = await wbFile.async("text");
    const wbDoc = parser.parseFromString(wbXml, "application/xml");

    const relsFile = zip.file("xl/_rels/workbook.xml.rels");
    let wbRelsDoc: Document | null = null;
    const relByPath: Record<string, string> = {};
    if (relsFile) {
      const relsXml = await relsFile.async("text");
      wbRelsDoc = parser.parseFromString(relsXml, "application/xml");
      const relNodes = wbRelsDoc.getElementsByTagName("Relationship");
      for (let i = 0; i < relNodes.length; i++) {
        const id = relNodes[i].getAttribute("Id");
        const target = relNodes[i].getAttribute("Target");
        if (id && target) {
          relByPath[id] = normalizePartTarget(target);
        }
      }
    }

    const workbookPr = wbDoc.getElementsByTagName("workbookPr")[0];
    const date1904Attr = workbookPr?.getAttribute("date1904");
    const date1904 = date1904Attr === "1" || date1904Attr === "true";

    let activeSheetIndex = 0;
    const wbView = wbDoc.getElementsByTagName("workbookView")[0];
    if (wbView) {
      const activeTab = parseInt(wbView.getAttribute("activeTab") || "0", 10);
      if (Number.isFinite(activeTab) && activeTab >= 0) activeSheetIndex = activeTab;
    }

    const sheetNodes = wbDoc.getElementsByTagName("sheet");
    const sheets: SheetData[] = [];
    const rawSheets=new Map<string,string>();
    const sheetMetas: SheetMeta[] = [];
    const originalWsDocs = new Map<string, Document>();
    const readOnlyReasons: string[] = [];

    for (let i = 0; i < sheetNodes.length; i++) {
      const sNode = sheetNodes[i];
      const name = sNode.getAttribute("name") || `Sheet${i + 1}`;
      const rId = sNode.getAttributeNS(REL_NS, "id") || sNode.getAttribute("r:id") || sNode.getAttribute("id") || `rId${i + 1}`;
      let targetPath = relByPath[rId] || `xl/worksheets/sheet${i + 1}.xml`;
      if (!targetPath.startsWith("xl/")) targetPath = `xl/${targetPath}`;
      const sheetIdAttr = parseInt(sNode.getAttribute("sheetId") || String(i + 1), 10);

      const sheetData: SheetData = {
        id: `sheet_${i + 1}`,
        name,
        cells: {},
        rowCount: 40,
        colCount: 26,
        colWidths: {},
        rowHeights: {},
        merges: [],
      };

      const wsFile = zip.file(targetPath);
      if (!wsFile) {
        readOnlyReasons.push(`工作表“${name}”的数据文件缺失`);
        sheetMetas.push({
          name,
          rId,
          sheetId: Number.isFinite(sheetIdAttr) ? sheetIdAttr : i + 1,
          path: targetPath,
          kind: "unsupported",
          root: null,
        });
        sheets.push(sheetData);
        continue;
      }

      const wsXml = await wsFile.async("text");
      rawSheets.set(sheetData.id,wsXml);
      const wsDoc = parser.parseFromString(wsXml, "application/xml");
      const root = wsDoc.documentElement;
      const rootKind = localNameOf(root);
      const isWorksheet = rootKind === "worksheet";
      if (!isWorksheet) {
        // chartsheet / dialogsheet / macrosheet: our editor only understands
        // cell grids and would destroy the part, so the workbook stays read-only.
        readOnlyReasons.push(`工作表“${name}”不是普通单元格工作表 (${rootKind})`);
      } else {
        originalWsDocs.set(targetPath, wsDoc);
      }

      sheetMetas.push({
        name,
        rId,
        sheetId: Number.isFinite(sheetIdAttr) ? sheetIdAttr : i + 1,
        path: targetPath,
        kind: isWorksheet ? "worksheet" : "unsupported",
        root: isWorksheet ? root : null,
      });

      if (!isWorksheet) {
        sheets.push(sheetData);
        continue;
      }

      // Col widths
      const colNodes = wsDoc.getElementsByTagName("col");
      for (let c = 0; c < colNodes.length; c++) {
        const col = colNodes[c];
        const min = parseInt(col.getAttribute("min") || "1", 10) - 1;
        const max = parseInt(col.getAttribute("max") || "1", 10) - 1;
        const width = parseFloat(col.getAttribute("width") || "10");
        const pxWidth = Math.round(width * 8.5);
        for (let idx = min; idx <= max; idx++) {
          sheetData.colWidths[idx] = pxWidth;
        }
      }

      // Rows & Cells
      const rowNodes = wsDoc.getElementsByTagName("row");
      let maxRow = 0;
      let maxCol = 0;

      for (let r = 0; r < rowNodes.length; r++) {
        const rowEl = rowNodes[r];
        const rowIdx = parseInt(rowEl.getAttribute("r") || String(r + 1), 10) - 1;
        if (rowIdx > maxRow) maxRow = rowIdx;

        const ht = rowEl.getAttribute("ht");
        if (ht) {
          sheetData.rowHeights[rowIdx] = Math.round(parseFloat(ht) * 1.33);
        }

        const cNodes = rowEl.getElementsByTagName("c");
        for (let j = 0; j < cNodes.length; j++) {
          const cEl = cNodes[j];
          const a1Ref = cEl.getAttribute("r");
          if (!a1Ref) continue;
          const coord = a1ToCoord(a1Ref);
          if (!coord) continue;

          if (coord.col > maxCol) maxCol = coord.col;

          const cellType = cEl.getAttribute("t"); // "s", "b", "str", "e", "inlineStr", ...
          const sAttr = cEl.getAttribute("s");
          let style: CellStyle | undefined;
          let rawStyleIndex: number | undefined;

          if (sAttr !== null) {
            rawStyleIndex = parseInt(sAttr, 10);
            const resolved = styleService.getStyle(rawStyleIndex);
            if (resolved && Object.keys(resolved).length > 0) {
              style = resolved;
            }
          }

          const fEl = cEl.getElementsByTagName("f")[0];
          const vEl = cEl.getElementsByTagName("v")[0];

          let formula: string | undefined;
          let value: string | number | boolean | null = null;

          if (fEl) {
            const fType = fEl.getAttribute("t");
            if (fType === "dataTable") {
              readOnlyReasons.push(`工作表“${name}”包含数据表公式 / data table`);
            }
            if (fEl.textContent) {
              formula = `=${fEl.textContent.trim()}`;
            }
          }

          if (vEl && vEl.textContent !== null) {
            const rawVal = vEl.textContent;
            if (cellType === "s") {
              const strIdx = parseInt(rawVal, 10);
              value = sharedStrings[strIdx] ?? "";
            } else if (cellType === "b") {
              value = rawVal === "1" || rawVal === "true";
            } else if (cellType === "str" || cellType === "e") {
              // Cached formula results must stay strings, even when the text
              // looks numeric (e.g. ="123" or #REF!).
              value = rawVal;
            } else {
              const num = Number(rawVal);
              value = isNaN(num) ? rawVal : num;
            }
          } else {
            const tEl = cEl.getElementsByTagName("t")[0];
            if (tEl && tEl.textContent !== null) {
              value = tEl.textContent;
            }
          }

          let formatted: string | undefined;
          if (value !== null && value !== undefined && value !== "") {
            formatted = formatCellValue(value, style?.numberFormat);
          }

          sheetData.cells[cellKey(coord.row, coord.col)] = {
            value,
            formula,
            formatted,
            style,
            rawStyleIndex, error: cellType === "e",
            ...(formula && vEl && value != null && (vEl.textContent || cellType === "str")
              ? { excelCache: { formula, value, error: cellType === "e" } } : {}),
          };
        }
      }

      expandGroups(wsDoc,sheetData,readOnlyReasons);
      // Merges
      const mergeNodes = wsDoc.getElementsByTagName("mergeCell");
      for (let m = 0; m < mergeNodes.length; m++) {
        const ref = mergeNodes[m].getAttribute("ref");
        if (ref) {
          const [startA1, endA1] = ref.split(":");
          const start = a1ToCoord(startA1);
          const end = endA1 ? a1ToCoord(endA1) : start;
          if (start && end) {
            sheetData.merges?.push({
              startRow: start.row,
              startCol: start.col,
              endRow: end.row,
              endCol: end.col,
            });
          }
        }
      }

      sheetData.rowCount = Math.max(40, maxRow + 10);
      sheetData.colCount = Math.max(26, maxCol + 5);

      sheets.push(sheetData);
    }

    if (!sheets.length) {
      sheets.push({
        id: "sheet1",
        name: "Sheet1",
        cells: {},
        rowCount: 40,
        colCount: 26,
        colWidths: {},
        rowHeights: {},
      });
    }
    if (activeSheetIndex >= sheets.length) activeSheetIndex = 0;

    const workbook: WorkbookData = {
      sheets,
      activeSheetIndex,
      ...(date1904 ? { date1904: true } : {}),
    };
    workbook.definedNames = readNames(wbDoc);
    refreshStaticDateFormats(workbook);

    let contentTypesDoc: Document | null = null;
    const ctFile = zip.file("[Content_Types].xml");
    if (ctFile) {
      contentTypesDoc = parser.parseFromString(await ctFile.async("text"), "application/xml");
    }

    const instance = new XlsxDocument(zip, workbook, styleService, originalWsDocs);
    instance.sheetsMeta = sheetMetas;
    instance.wbDoc = wbDoc;
    instance.wbRelsDoc = wbRelsDoc;
    instance.sstDoc = sstDoc;
    instance.sstTexts = sharedStrings;
    instance.stylesDoc = stylesDoc;
    instance.contentTypesDoc = contentTypesDoc;
    instance.readOnlyReasons = readOnlyReasons;
    for (const s of sheets) {
      instance.loadedSheetIds.add(s.id);
      instance.baselineById.set(s.id, cloneSheet(s));
    }
    instance.sourceBytes=bytes;
    instance.rawWorkbook=wbXml;
    instance.rawSheets=rawSheets;
    instance.imported=new Map(instance.baselineById);
    if(live){instance.formulas=new FormulaSession(workbook);instance.formulas.rebuild();}
    else if(!sourceOnly)evaluateWorkbookFormulas(workbook);
    return instance;
  }

  getWorkbookData(): WorkbookData {
    return this.workbookData;
  }

  /** Non-empty when the file contains structures we cannot rewrite safely. */
  getReadOnlyReasons(): string[] {
    return this.readOnlyReasons.slice();
  }

  isReadOnly(): boolean {
    return this.readOnlyReasons.length > 0;
  }

  static createEmpty(): XlsxDocument {
    const zip = new JSZip();
    const sheet: SheetData = {
      id: "sheet1",
      name: "Sheet1",
      cells: {},
      rowCount: 50,
      colCount: 26,
      colWidths: {},
      rowHeights: {},
    };
    return new XlsxDocument(
      zip,
      {
        sheets: [sheet],
        activeSheetIndex: 0,
      },
      new XlsxStyleService(),
      new Map<string, Document>()
    );
  }

  async save(data: WorkbookData): Promise<ArrayBuffer> {
    if (this.readOnlyReasons.length > 0) {
      throw new Error(
        `This workbook was opened read-only (${this.readOnlyReasons[0]}) and cannot be saved safely.`
      );
    }
    for (const sheet of data.sheets) {
      const original = this.baselineById.get(sheet.id);
      if (original && original.name !== sheet.name) {
        // Existing sheets can have opaque references in preserved package parts.
        // Only allow an unreferenced sheet created by this session to be renamed.
        const name = original.name.toLowerCase().replace(/'/g, "''");
        const referenced = data.sheets.some(s => Object.values(s.cells).some(cell => {
          const formula = cell.formula?.toLowerCase();
          return formula?.includes(`${name}!`) || formula?.includes(`'${name}'!`);
        }));
        if (this.loadedSheetIds.has(sheet.id) || referenced) {
          throw Object.assign(new Error("Unsafe worksheet rename: references cannot be migrated"),
            { code: "UNSAFE_RENAME", sheet: original.name });
        }
      }
    }
    this.workbookData = data;
    if (!this.wbDoc || !this.wbRelsDoc) {
      return this.saveFresh(data);
    }
    if(data.shifts?.length&&this.sourceBytes){
      const snapshot=structuredClone(data);
      const copy=await XlsxDocument.load(this.sourceBytes,false,true);
      copy.replay(snapshot);
      return copy.savePatched(snapshot,true);
    }
    return this.savePatched(data);
  }

  /** Brand-new package (XlsxDocument.createEmpty): full bundle from scratch. */
  private async saveFresh(data: WorkbookData): Promise<ArrayBuffer> {
    const zip = this.zip;
    const bundle = defaultXlsxService.buildXmlBundle(data, this.styleService, this.originalWsDocs);

    for (const ws of bundle.worksheets) zip.file(ws.path, ws.xml);
    zip.file("xl/sharedStrings.xml", bundle.sharedStringsXml);
    zip.file("xl/workbook.xml", bundle.workbookXml);
    zip.file("xl/_rels/workbook.xml.rels", bundle.relationshipsXml);
    zip.file("xl/styles.xml", bundle.stylesXml);

    if (!zip.file("[Content_Types].xml")) {
      zip.file(
        "[Content_Types].xml",
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
</Types>`
      );
    }
    if (!zip.file("_rels/.rels")) {
      zip.file(
        "_rels/.rels",
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`
      );
    }
    return zip.generateAsync({ type: "arraybuffer", compression: "DEFLATE" });
  }

  /**
   * Patch the original package in place: only cell rows/cols/merges inside
   * existing worksheets, plus explicit parts that actually changed. The
   * workbook part (date1904, definedNames, bookViews), relationships (theme,
   * calcChain, external links), untouched style tables and every unsupported
   * worksheet element (drawings, conditional formats, hyperlinks, ...) are
   * carried over verbatim.
   */
  private replay(data:WorkbookData):void {
    const wb=this.wbDoc!, rel=this.wbRelsDoc!;
    const ids=this.workbookData.sheets.map(s=>s.id);
    const gone:string[]=[];
    for(const op of data.shifts??[]){
      const i=ids.indexOf(op.id);if(i<0)continue;
      const meta=this.sheetsMeta[i];
      if(op.axis==='sheet'){
        const node=wb.getElementsByTagName('sheet')[i];node.parentNode?.removeChild(node);
        for(const r of Array.from(rel.getElementsByTagName('Relationship')))if(r.getAttribute('Id')===meta.rId)r.parentNode?.removeChild(r);
        this.zip.remove(meta.path);gone.push(meta.path);this.originalWsDocs.delete(meta.path);
        this.sheetsMeta.splice(i,1);ids.splice(i,1);
      }else{
        shiftSource(this.originalWsDocs.get(meta.path)!,op);
        moveGrid(this.baselineById.get(op.id)!,op);
        this.rawSheets.delete(op.id);
      }
    }
    if(gone.length)this.patchContentTypes([],gone);
    wb.getElementsByTagName('workbookView')[0]?.setAttribute('activeTab',String(data.activeSheetIndex));
  }

  private async savePatched(data: WorkbookData, replayed=false): Promise<ArrayBuffer> {
    const zip = this.zip;
    const wbDoc = this.wbDoc!;
    const relsDoc = this.wbRelsDoc!;
    if(!this.formulas&&!replayed)evaluateWorkbookFormulas(data);

    const addedParts: string[] = [];
    const removedParts: string[] = [];
    // Reuse the live SST DOM/texts from the previous save (or load) so indices
    // allocated earlier in this session keep their meaning.
    const sharedStrings = new SharedStringsPatcher(this.sstDoc, this.sstTexts);
    let stringRefs = 0;
    const countStringRefs = (wsDoc: Document): void => {
      const cells = wsDoc.getElementsByTagNameNS(MAIN_NS, "c");
      for (let c = 0; c < cells.length; c++) {
        if (cells[c].getAttribute("t") === "s") stringRefs++;
      }
    };
    const styleService = this.styleService;

    // --- worksheets ---------------------------------------------------------
    const nextPaths = (): string => {
      let n = this.sheetsMeta.length + 1;
      for (;;) {
        const candidate = `xl/worksheets/sheet${n}.xml`;
        if (!zip.file(candidate) && !this.sheetsMeta.some((m) => m.path === candidate)) return candidate;
        n++;
      }
    };

    const sheetNodes = Array.from(wbDoc.getElementsByTagName("sheet"));
    const sheetsEl = wbDoc.getElementsByTagName("sheets")[0];
    const relRoot = relsDoc.documentElement;
    let maxSheetId = 0;
    let maxRelNum = 0;
    for (const meta of this.sheetsMeta) if (meta.sheetId > maxSheetId) maxSheetId = meta.sheetId;
    for (const node of sheetNodes) {
      const v = parseInt(node.getAttribute("sheetId") || "0", 10);
      if (v > maxSheetId) maxSheetId = v;
    }
    const relNodesAll = relsDoc.getElementsByTagName("Relationship");
    for (let i = 0; i < relNodesAll.length; i++) {
      const id = relNodesAll[i].getAttribute("Id") || "";
      const m = /^rId(\d+)$/.exec(id);
      if (m) maxRelNum = Math.max(maxRelNum, parseInt(m[1], 10));
    }

    for (let i = 0; i < data.sheets.length; i++) {
      const sheet = data.sheets[i];
      const meta = this.sheetsMeta[i];
      if (meta && meta.kind === "worksheet") {
        const origDoc = this.originalWsDocs.get(meta.path);
        if (!origDoc) {
          // Never silently skip a worksheet that is present in workbook.xml:
          // the previous save would report success while leaving stale content.
          throw Object.assign(new Error(
            `Cannot save workbook: worksheet part "${meta.path}" for sheet "${sheet.name}" is missing.`
          ), { code: "MISSING_SHEET", sheet: sheet.name });
        }
        if (sheetNodes[i]) sheetNodes[i].setAttribute("name", sheet.name);
        // Failed vault writes leave a prepared DOM. Compare against that DOM,
        // while the committed baseline stays at the last successful write.
        const source=(this.pendingBaseline??this.baselineById).get(sheet.id);
        materialize(sheet,source);
        const xml = this.patchWorksheet(
          origDoc,
          sheet,
          styleService,
          sharedStrings,
          source
        );
        countStringRefs(origDoc);
        const raw=this.rawSheets.get(sheet.id),base=this.imported.get(sheet.id);
        zip.file(meta.path, raw && base ? preserveXml(raw,xml,sheet,base) : xml);
      } else if (!meta) {
        // New sheet inserted through the sheet tab bar.
        const path = nextPaths();
        const rId = `rId${++maxRelNum}`;
        const sheetId = ++maxSheetId;
        const wsDoc = this.buildNewWorksheetDoc(sheet, styleService, sharedStrings);
        countStringRefs(wsDoc);
        zip.file(path, serializeXml(wsDoc));
        addedParts.push(path);
        const rel = relsDoc.createElement("Relationship");
        rel.setAttribute("Id", rId);
        rel.setAttribute("Type", `${PKG_REL_TYPE}/worksheet`);
        rel.setAttribute("Target", path.replace(/^xl\//, ""));
        relRoot.appendChild(rel);
        const sheetEl = wbDoc.createElementNS(MAIN_NS, "sheet");
        sheetEl.setAttribute("name", sheet.name);
        sheetEl.setAttribute("sheetId", String(sheetId));
        sheetEl.setAttributeNS(REL_NS, "r:id", rId);
        sheetsEl.appendChild(sheetEl);
        // Register the new worksheet DOM as the source for the next save;
        // otherwise a second save in the same session skipped it entirely.
        this.originalWsDocs.set(path, wsDoc);
        this.sheetsMeta.push({
          name: sheet.name,
          rId,
          sheetId,
          path,
          kind: "worksheet",
          root: wsDoc.documentElement,
        });
        if (sheetNodes.length < data.sheets.length) sheetNodes.push(sheetEl);
      }
    }

    // Sheets removed (e.g. undo of "add sheet"): drop sheet node + relationship.
    for (let i = data.sheets.length; i < this.sheetsMeta.length; i++) {
      const meta = this.sheetsMeta[i];
      const sheetNode = sheetNodes[i];
      if (sheetNode && sheetNode.parentNode) {
        sheetNode.parentNode.removeChild(sheetNode);
      }
      for (let r = 0; r < relNodesAll.length; r++) {
        const rel = relNodesAll[r];
        if (rel.getAttribute("Id") === meta.rId && rel.parentNode) {
          rel.parentNode.removeChild(rel);
        }
      }
      if (meta.kind === "worksheet") {
        zip.remove(meta.path);
        removedParts.push(meta.path);
      }
    }
    if (this.sheetsMeta.length > data.sheets.length) {
      this.sheetsMeta.length = data.sheets.length;
      this.originalWsDocs.forEach((_, p) => {
        if (!this.sheetsMeta.some((m) => m.path === p)) this.originalWsDocs.delete(p);
      });
    }

    // --- shared strings -----------------------------------------------------
    const sstPath = "xl/sharedStrings.xml";
    const hadSstFile = !!zip.file(sstPath);
    if (sharedStrings.needsWrite(stringRefs)) {
      zip.file(sstPath, sharedStrings.serialize(stringRefs));
      if (!hadSstFile) {
        addedParts.push(sstPath);
        this.ensureWorkbookRel(relsDoc, "sharedStrings", "sharedStrings.xml", ++maxRelNum);
      }
    }
    // Commit SST DOM + texts together with worksheet baselines so the next
    // save indexes strings against the SST actually written to disk.
    this.sstDoc = sharedStrings.getDocument();
    this.sstTexts = sharedStrings.getTexts();

    // --- styles -------------------------------------------------------------
    const hadStylesFile = !!zip.file("xl/styles.xml");
    if (styleService.hasChanges()) {
      zip.file("xl/styles.xml", this.fixStylesXml(styleService.toXml()));
      if (!hadStylesFile) {
        addedParts.push("xl/styles.xml");
        this.ensureWorkbookRel(relsDoc, "styles", "styles.xml", ++maxRelNum);
      }
    }

    // --- workbook + rels + content types -----------------------------------
    zip.file("xl/workbook.xml", workbookXml(this.rawWorkbook,serializeXml(wbDoc),data));
    zip.file("xl/_rels/workbook.xml.rels", serializeXml(relsDoc));

    if (addedParts.length || removedParts.length) {
      this.patchContentTypes(addedParts, removedParts);
    }

    // Refresh the edit baseline: subsequent saves in this session compare
    // against what was actually written to disk.
    const next=new Map(data.sheets.map(s=>[s.id,cloneSheet(s)]));
    const result=await zip.generateAsync({ type: "arraybuffer", compression: "DEFLATE" });
    this.pendingBaseline=next;
    if(!this.formulas)this.commitSave();
    return result;
  }

  private fixStylesXml(xml: string): string {
    // The original cellStyleXfs entries are preserved by XlsxStyleService;
    // only repair the degenerate count=0 output of a synthetic style table.
    if (/<cellStyleXfs\b[^>]*count="0"/.test(xml) || /<cellStyleXfs\b[^>]*\/>/.test(xml)) {
      return xml.replace(
        /<cellStyleXfs\b[^>]*\/>|<cellStyleXfs\b[^>]*>[\s\S]*?<\/cellStyleXfs>/,
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
      );
    }
    return xml;
  }

  private ensureWorkbookRel(relsDoc: Document, typeSuffix: string, target: string, nextId: number): void {
    const relNodes = relsDoc.getElementsByTagName("Relationship");
    for (let i = 0; i < relNodes.length; i++) {
      const type = relNodes[i].getAttribute("Type") || "";
      if (type.endsWith("/" + typeSuffix)) return;
    }
    const rel = relsDoc.createElement("Relationship");
    rel.setAttribute("Id", `rId${nextId}`);
    rel.setAttribute("Type", `${PKG_REL_TYPE}/${typeSuffix}`);
    rel.setAttribute("Target", target);
    relsDoc.documentElement.appendChild(rel);
  }

  private ensureContentTypeOverride(partName: string, contentType: string): void {
    const doc = this.contentTypesDoc;
    if (!doc) return;
    const types = doc.documentElement;
    if (!types) return;
    const overrides = doc.getElementsByTagName("Override");
    for (let i = 0; i < overrides.length; i++) {
      if (overrides[i].getAttribute("PartName") === partName) return;
    }
    const el = doc.createElementNS(types.namespaceURI || "http://schemas.openxmlformats.org/package/2006/content-types", "Override");
    el.setAttribute("PartName", partName);
    el.setAttribute("ContentType", contentType);
    types.appendChild(el);
  }

  private patchContentTypes(addedParts: string[], removedParts: string[]): void {
    const doc = this.contentTypesDoc;
    if (!doc) return;
    const types = doc.documentElement;
    if (!types) return;
    for (const part of addedParts) {
      if (part === "xl/sharedStrings.xml") {
        this.ensureContentTypeOverride("/" + part, "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml");
      } else if (part === "xl/styles.xml") {
        this.ensureContentTypeOverride("/" + part, "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml");
      } else if (part.startsWith("xl/worksheets/")) {
        this.ensureContentTypeOverride("/" + part, "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml");
      }
    }
    for (const part of removedParts) {
      const overrides = doc.getElementsByTagName("Override");
      for (let i = 0; i < overrides.length; i++) {
        if (overrides[i].getAttribute("PartName") === "/" + part) {
          overrides[i].parentNode?.removeChild(overrides[i]);
          break;
        }
      }
    }
    this.zip.file("[Content_Types].xml", serializeXml(doc));
  }

  // -------------------------------------------------------------------------
  // Worksheet patching
  // -------------------------------------------------------------------------

  private patchWorksheet(
    wsDoc: Document,
    sheet: SheetData,
    styleService: XlsxStyleService,
    sharedStrings: SharedStringsPatcher,
    baseline?: SheetData
  ): string {
    const root = wsDoc.documentElement;
    const oldSheetData = wsDoc.getElementsByTagName("sheetData")[0];

    // Index original rows / cells for attribute preservation.
    const origRows = new Map<number, Element>();
    const origCells = new Map<string, Element>();
    const origRowCellKeys = new Map<number, string[]>();
    let minRow = Infinity;
    let minCol = Infinity;
    if (oldSheetData) {
      const rowNodes = oldSheetData.getElementsByTagName("row");
      for (let r = 0; r < rowNodes.length; r++) {
        const rowEl = rowNodes[r];
        const rowIdx = parseInt(rowEl.getAttribute("r") || "", 10) - 1;
        if (!Number.isFinite(rowIdx) || rowIdx < 0) continue;
        origRows.set(rowIdx, rowEl);
        const cNodes = rowEl.getElementsByTagName("c");
        const rowKeys: string[] = [];
        for (let j = 0; j < cNodes.length; j++) {
          const ref = cNodes[j].getAttribute("r");
          const coord = ref ? a1ToCoord(ref) : null;
          if (!coord) continue;
          if (coord.row < minRow) minRow = coord.row;
          if (coord.col < minCol) minCol = coord.col;
          const key = cellKey(coord.row, coord.col);
          origCells.set(key, cNodes[j]);
          rowKeys.push(key);
        }
        origRowCellKeys.set(rowIdx, rowKeys);
      }
    }

    const baselineCells = baseline?.cells ?? {};

    // Group current cells by row.
    const rowMap = new Map<
      number,
      { col: number; cell: CellData; styleIdx: number; unchanged: boolean }[]
    >();
    let maxRow = -1;
    let maxCol = -1;
    for (const key in sheet.cells) {
      const comma = key.indexOf(",");
      if (comma <= 0) continue;
      const r = Number(key.slice(0, comma));
      const c = Number(key.slice(comma + 1));
      const cell = sheet.cells[key];
      if (!cell || !Number.isFinite(r) || !Number.isFinite(c)) continue;
      if (
        cell.value === undefined &&
        !cell.formula &&
        !(cell.style && Object.keys(cell.style).length > 0) &&
        cell.rawStyleIndex === undefined
      ) {
        continue;
      }
      // Only allocate a style index for cells that actually changed; an
      // untouched cell keeps its original XML and style reference verbatim.
      const unchanged =
        !!origCells.get(key) && cellUnchanged(cell, baselineCells[key]);
      const styleIdx = unchanged
        ? 0
        : styleService.getOrCreateStyleIndex(cell.style, cell.rawStyleIndex);
      if (!rowMap.has(r)) rowMap.set(r, []);
      rowMap.get(r)!.push({ col: c, cell, styleIdx, unchanged });
      if (r > maxRow) maxRow = r;
      if (c > maxCol) maxCol = c;
    }

    // --- sheetData ----------------------------------------------------------
    const newSheetData = wsDoc.createElementNS(MAIN_NS, "sheetData");
    const rowSet = new Set<number>();
    for (const r of rowMap.keys()) rowSet.add(r);
    for (const r of origRows.keys()) rowSet.add(r);
    for (const k of Object.keys(sheet.rowHeights)) {
      const r = parseInt(k, 10);
      if (Number.isFinite(r)) rowSet.add(r);
    }
    const sortedRows = Array.from(rowSet).sort((a, b) => a - b);

    for (const r of sortedRows) {
      const cols = (rowMap.get(r) ?? []).sort((a, b) => a.col - b.col);
      const origRow = origRows.get(r) ?? null;
      const px = sheet.rowHeights[r];
      const origHt = origRow?.getAttribute("ht") ?? null;
      const heightUnchanged =
        px === undefined
          ? origHt === null
          : origHt !== null && Math.round(parseFloat(origHt) * 1.33) === px;

      // Keep the original row node verbatim whenever its height and every
      // cell are unchanged: unknown attributes, rich text runs and inline
      // strings all survive untouched.
      if (origRow && heightUnchanged) {
        const originalKeys = origRowCellKeys.get(r) ?? [];
        const currentKeys = new Set(cols.map((item) => cellKey(r, item.col)));
        const sameCells =
          originalKeys.length === currentKeys.size &&
          originalKeys.every((k) => currentKeys.has(k)) &&
          cols.every((item) => item.unchanged);
        if (sameCells) {
          newSheetData.appendChild(wsDoc.importNode(origRow, true));
          continue;
        }
      }

      const rowEl = wsDoc.createElementNS(MAIN_NS, "row");
      rowEl.setAttribute("r", String(r + 1));
      if (origRow) {
        copyAttributes(rowEl, origRow, new Set(["r", "ht", "customHeight", "spans"]));
      }
      // Re-apply r after copied attrs (r was skipped; explicit for new rows).
      if (px !== undefined) {
        if (origRow && origHt !== null && Math.round(parseFloat(origHt) * 1.33) === px) {
          rowEl.setAttribute("ht", origHt);
          const ch = origRow.getAttribute("customHeight");
          if (ch !== null && ch !== undefined) rowEl.setAttribute("customHeight", ch);
        } else {
          rowEl.setAttribute("ht", (px / 1.33).toFixed(2));
          rowEl.setAttribute("customHeight", "1");
        }
      }
      for (const item of cols) {
        const key = cellKey(r, item.col);
        const origCell = origCells.get(key) ?? null;
        if (origCell && !item.unchanged && item.cell.formula && item.cell.formula===baselineCells[key]?.formula &&
            item.cell.shared===baselineCells[key]?.shared && JSON.stringify(item.cell.style)===JSON.stringify(baselineCells[key]?.style)) {
          // Cache-only changes keep the entire original formula element, its attributes and extension data.
          const copy=wsDoc.importNode(origCell,true);
          const next=this.buildCell(wsDoc,r,item.col,item.cell,item.styleIdx,sharedStrings,origCell);
          const from=copy.getElementsByTagName('v')[0], to=next.getElementsByTagName('v')[0];
          if(to&&from)copy.replaceChild(to,from);
          else if(to)copy.insertBefore(to,copy.getElementsByTagName('f')[0]?.nextSibling??null);
          else if(from)copy.removeChild(from);
          if(next.hasAttribute('t'))copy.setAttribute('t',next.getAttribute('t')!);else copy.removeAttribute('t');
          rowEl.appendChild(copy);
        } else if (item.unchanged && origCell) {
          // Untouched cell: preserve <c> and all children (inlineStr runs,
          // static error values, formula caches, unknown attributes).
          rowEl.appendChild(wsDoc.importNode(origCell, true));
        } else {
          rowEl.appendChild(
            this.buildCell(wsDoc, r, item.col, item.cell, item.styleIdx, sharedStrings, origCell)
          );
        }
      }
      newSheetData.appendChild(rowEl);
    }

    if (oldSheetData && oldSheetData.parentNode) {
      oldSheetData.parentNode.replaceChild(newSheetData, oldSheetData);
    } else if (root) {
      root.appendChild(newSheetData);
    }

    // --- dimension ----------------------------------------------------------
    const dimension = wsDoc.getElementsByTagName("dimension")[0];
    if (dimension) {
      if (maxRow >= 0 && maxCol >= 0) {
        const loR = Number.isFinite(minRow) ? Math.min(minRow, 0) : 0;
        const loC = Number.isFinite(minCol) ? Math.min(minCol, 0) : 0;
        dimension.setAttribute(
          "ref",
          `${coordToA1(loR, loC)}:${coordToA1(maxRow, maxCol)}`
        );
      }
    }

    // --- cols ---------------------------------------------------------------
    this.patchCols(wsDoc, sheet);

    // --- mergeCells ---------------------------------------------------------
    this.patchMerges(wsDoc, sheet);

    return serializeXml(wsDoc);
  }

  private buildCell(
    wsDoc: Document,
    r: number,
    c: number,
    cell: CellData,
    styleIdx: number,
    sharedStrings: SharedStringsPatcher,
    origCell: Element | null
  ): Element {
    const cEl = wsDoc.createElementNS(MAIN_NS, "c");
    cEl.setAttribute("r", coordToA1(r, c));
    if (origCell) copyAttributes(cEl, origCell, new Set(["r", "t", "s"]));
    if (styleIdx !== undefined && styleIdx !== 0) cEl.setAttribute("s", String(styleIdx));

    const formula = cell.formula && cell.formula.startsWith("=") ? cell.formula.slice(1) : "";
    if (formula) {
      const fEl = wsDoc.createElementNS(MAIN_NS, "f");
      fEl.appendChild(wsDoc.createTextNode(formula));
      cEl.appendChild(fEl);
    }

    const value = cell.value;
    const hasValue = value !== undefined && value !== null;
    const appendValue = (kind: "s" | "str" | "e" | "b" | "n", text: string): void => {
      if (kind !== "n") cEl.setAttribute("t", kind);
      const vEl = wsDoc.createElementNS(MAIN_NS, "v");
      vEl.appendChild(wsDoc.createTextNode(text));
      cEl.appendChild(vEl);
    };

    if (formula) {
      if (hasValue) {
        if (typeof value === "string") {
          if (cell.error ?? isErrorLiteral(value)) appendValue("e", value);
          else appendValue("str", value);
        } else if (typeof value === "boolean") {
          appendValue("b", value ? "1" : "0");
        } else {
          cEl.setAttribute("t", "n");
          cEl.removeAttribute("t");
          const vEl = wsDoc.createElementNS(MAIN_NS, "v");
          vEl.appendChild(wsDoc.createTextNode(String(value)));
          cEl.appendChild(vEl);
        }
      }
    } else if (hasValue) {
      if (typeof value === "string") {
        const idx = sharedStrings.getIndex(value);
        cEl.setAttribute("t", "s");
        const vEl = wsDoc.createElementNS(MAIN_NS, "v");
        vEl.appendChild(wsDoc.createTextNode(String(idx)));
        cEl.appendChild(vEl);
      } else if (typeof value === "boolean") {
        appendValue("b", value ? "1" : "0");
      } else {
        const vEl = wsDoc.createElementNS(MAIN_NS, "v");
        vEl.appendChild(wsDoc.createTextNode(String(value)));
        cEl.appendChild(vEl);
      }
    }
    return cEl;
  }

  private patchCols(wsDoc: Document, sheet: SheetData): void {
    const origColsEl = wsDoc.getElementsByTagName("cols")[0];
    const origColEls: Element[] = [];
    if (origColsEl) {
      const nodes = origColsEl.getElementsByTagName("col");
      for (let i = 0; i < nodes.length; i++) origColEls.push(nodes[i]);
    }

    const desired = sheet.colWidths;
    const hasDesired = Object.keys(desired).length > 0;
    if (!origColsEl && !hasDesired) return;

    const outCols: Element[] = [];
    const covered = new Set<number>();

    const desiredWidthFor = (colOneBased: number, origWidth: string | null, origCustom: string | null): { width: string; custom: string | null } => {
      const px = desired[colOneBased - 1];
      if (px === undefined) return { width: origWidth ?? "10", custom: origCustom };
      if (origWidth !== null && Math.round(parseFloat(origWidth) * 8.5) === px) {
        return { width: origWidth, custom: origCustom };
      }
      return { width: (px / 8.5).toFixed(2), custom: "1" };
    };

    const makeCol = (min: number, max: number, width: string, custom: string | null, template: Element | null): Element => {
      const el = wsDoc.createElementNS(MAIN_NS, "col");
      if (template) copyAttributes(el, template, new Set(["min", "max", "width", "customWidth"]));
      el.setAttribute("min", String(min));
      el.setAttribute("max", String(max));
      el.setAttribute("width", width);
      if (custom !== null) el.setAttribute("customWidth", custom);
      return el;
    };

    for (const orig of origColEls) {
      const min = parseInt(orig.getAttribute("min") || "1", 10);
      const max = parseInt(orig.getAttribute("max") || "1", 10);
      if (!Number.isFinite(min) || !Number.isFinite(max) || max < min) continue;
      const origWidth = orig.getAttribute("width");
      const origCustom = orig.getAttribute("customWidth");
      let runStart = min;
      let runWidth = desiredWidthFor(min, origWidth, origCustom);
      for (let col = min; col <= max; col++) {
        covered.add(col);
        const cur = desiredWidthFor(col, origWidth, origCustom);
        const same = cur.width === runWidth.width && cur.custom === runWidth.custom;
        if (!same) {
          outCols.push(makeCol(runStart, col - 1, runWidth.width, runWidth.custom, orig));
          runStart = col;
          runWidth = cur;
        }
        if (col === max) {
          outCols.push(makeCol(runStart, col, runWidth.width, runWidth.custom, orig));
        }
      }
    }

    // Widths for columns not covered by any original <col>.
    const extraCols = Object.keys(desired)
      .map((k) => parseInt(k, 10) + 1)
      .filter((n) => Number.isFinite(n) && !covered.has(n))
      .sort((a, b) => a - b);
    let runStart: number | null = null;
    let runWidth = "";
    for (let i = 0; i < extraCols.length; i++) {
      const col = extraCols[i];
      const w = (desired[col - 1] / 8.5).toFixed(2);
      const isLast = i === extraCols.length - 1;
      if (runStart === null) {
        runStart = col;
        runWidth = w;
      } else if (w !== runWidth || col !== extraCols[i - 1] + 1) {
        outCols.push(makeCol(runStart, extraCols[i - 1], runWidth, "1", null));
        runStart = col;
        runWidth = w;
      }
      if (isLast) {
        outCols.push(makeCol(runStart, col, runWidth, "1", null));
      }
    }

    if (outCols.length === 0) {
      if (origColsEl && origColsEl.parentNode) origColsEl.parentNode.removeChild(origColsEl);
      return;
    }

    const newColsEl = wsDoc.createElementNS(MAIN_NS, "cols");
    for (const col of outCols) newColsEl.appendChild(col);

    if (origColsEl && origColsEl.parentNode) {
      origColsEl.parentNode.replaceChild(newColsEl, origColsEl);
    } else {
      const sheetData = wsDoc.getElementsByTagName("sheetData")[0];
      if (sheetData && sheetData.parentNode) {
        sheetData.parentNode.insertBefore(newColsEl, sheetData);
      } else if (wsDoc.documentElement) {
        wsDoc.documentElement.appendChild(newColsEl);
      }
    }
  }

  private patchMerges(wsDoc: Document, sheet: SheetData): void {
    const desiredRefs = (sheet.merges ?? []).map(
      (m) => `${coordToA1(m.startRow, m.startCol)}:${coordToA1(m.endRow, m.endCol)}`
    );
    const oldMergesEl = wsDoc.getElementsByTagName("mergeCells")[0];
    const oldRefs: string[] = [];
    if (oldMergesEl) {
      const nodes = oldMergesEl.getElementsByTagName("mergeCell");
      for (let i = 0; i < nodes.length; i++) oldRefs.push(nodes[i].getAttribute("ref") || "");
    }
    if (oldRefs.length === desiredRefs.length && oldRefs.every((r, i) => r === desiredRefs[i])) {
      return; // unchanged — keep original element verbatim
    }
    if (desiredRefs.length === 0) {
      if (oldMergesEl && oldMergesEl.parentNode) oldMergesEl.parentNode.removeChild(oldMergesEl);
      return;
    }
    const newMergesEl = wsDoc.createElementNS(MAIN_NS, "mergeCells");
    newMergesEl.setAttribute("count", String(desiredRefs.length));
    for (const ref of desiredRefs) {
      const m = wsDoc.createElementNS(MAIN_NS, "mergeCell");
      m.setAttribute("ref", ref);
      newMergesEl.appendChild(m);
    }
    if (oldMergesEl && oldMergesEl.parentNode) {
      oldMergesEl.parentNode.replaceChild(newMergesEl, oldMergesEl);
    } else {
      const sheetData = wsDoc.getElementsByTagName("sheetData")[0];
      if (sheetData && sheetData.parentNode) {
        const next = sheetData.nextSibling;
        if (next) sheetData.parentNode.insertBefore(newMergesEl, next);
        else sheetData.parentNode.appendChild(newMergesEl);
      } else if (wsDoc.documentElement) {
        wsDoc.documentElement.appendChild(newMergesEl);
      }
    }
  }

  private buildNewWorksheetDoc(
    sheet: SheetData,
    styleService: XlsxStyleService,
    sharedStrings: SharedStringsPatcher
  ): Document {
    const rootXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="${MAIN_NS}" xmlns:r="${REL_NS}"><sheetData/></worksheet>`;
    const doc = getParser().parseFromString(rootXml, "application/xml");
    this.patchWorksheet(doc, sheet, styleService, sharedStrings);
    return doc;
  }
}
