import { XlsxService } from "../../vendor/office-suite/src/domain/spreadsheet/services/xlsx-service";

const SPREADSHEETML_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

/**
 * Upstream Office Suite's XlsxService.buildXmlBundle parses replacement
 * <cols>/<sheetData>/<mergeCells> fragments without a default namespace and
 * imports them into the worksheet DOM. In the browser's XMLSerializer the
 * imported elements keep their null namespace and are serialized as
 * `<sheetData xmlns="">`, so Excel/LibreOffice ignore the worksheet contents.
 *
 * Giving those elements the SpreadsheetML default namespace again restores
 * schema-valid worksheet XML (works with both default- and prefixed-ns roots).
 */
export function repairWorksheetNamespaces(xml: string): string {
  return xml.replace(
    / xmlns=(""|'')/g,
    ` xmlns="${SPREADSHEETML_NS}"`
  );
}

/**
 * Upstream XlsxStyleService.parse never reads `<cellStyleXfs>`, so `toXml()`
 * emits `<cellStyleXfs count="0">` while still copying `<cellStyles>` whose
 * `xfId` values point at the missing base styles (openpyxl refuses such files).
 * Re-create one empty base style per referenced `xfId`.
 */
export function repairStylesCellStyleXfs(xml: string): string {
  const block = /<cellStyleXfs\b[^>]*\/>|<cellStyleXfs\b[^>]*>[\s\S]*?<\/cellStyleXfs>/.exec(xml);
  if (!block || !/\bcount="0"/.test(block[0])) return xml;

  const referenced = Array.from(xml.matchAll(/<cellStyle\b[^>]*\bxfId="(\d+)"/g), (m) => Number(m[1]));
  const count = referenced.length > 0 ? Math.max(...referenced) + 1 : 1;
  const baseXfs = Array.from(
    { length: count },
    () => '<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>'
  ).join("");
  return xml.replace(block[0], `<cellStyleXfs count="${count}">${baseXfs}</cellStyleXfs>`);
}

let installed = false;

/** Wrap the shared XlsxService singleton's serializer; vendor/ stays untouched. */
export function installXlsxNamespaceFix(): void {
  if (installed) return;
  installed = true;

  const proto = XlsxService.prototype;
  const original: XlsxService["buildXmlBundle"] = Reflect.get(proto, "buildXmlBundle");

  proto.buildXmlBundle = function (
    this: XlsxService,
    ...args: Parameters<XlsxService["buildXmlBundle"]>
  ): ReturnType<XlsxService["buildXmlBundle"]> {
    const bundle = original.apply(this, args);
    for (const worksheet of bundle.worksheets) {
      worksheet.xml = repairWorksheetNamespaces(worksheet.xml);
    }
    bundle.stylesXml = repairStylesCellStyleXfs(bundle.stylesXml);
    return bundle;
  };
}
