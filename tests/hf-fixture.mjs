import JSZip from "jszip";
export const names = `<definedNames><definedName name="Rates">Data!$A$1:$A$3</definedName><definedName name="Rates" localSheetId="1">'Tax Table'!$A$1</definedName><definedName name="Secret" hidden="1">2</definedName><definedName name="_xlnm.Print_Area" localSheetId="0">Data!$A$1:$D$3</definedName></definedNames>`;
export const path = "xl/worksheets/sheet1.xml";
export const plain = `<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f>SUM(Rates)</f><v>6</v></c><c r="C1"><f>_xlfn.XLOOKUP(2,A1:A3,A1:A3)</f><v>2</v></c><c r="D1" t="str"><f>_xlfn.TEXTJOIN("-",TRUE,A1:A3)</f><v>1-2-3</v></c></row><row r="2"><c r="A2"><v>2</v></c></row><row r="3"><c r="A3"><v>3</v></c></row>`;
export const extra = `<row r="4"><c r="B4"><f t="array" ref="B4:B5">A1:A2*2</f><v>2</v></c><c r="C4"><f>SUM(Table1[Col])</f><v>42</v></c><c r="D4"><f>C4+1</f><v>43</v></c></row><row r="5"><c r="B5"><v>4</v></c></row>`;
export async function fixture(rows = plain, defs = names) {
  const zip = new JSZip(),
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  zip.file(
    "[Content_Types].xml",
    `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/>${[1, 2].map((i) => `<Override PartName="/xl/worksheets/sheet${i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join("")}</Types>`,
  );
  zip.file(
    "xl/workbook.xml",
    `<workbook xmlns="${ns}" xmlns:r="${rel}"><sheets><sheet name="Data" sheetId="7" r:id="rId1"/><sheet name="Tax Table" sheetId="9" r:id="rId2"/></sheets>${defs}</workbook>`,
  );
  zip.file(
    "xl/_rels/workbook.xml.rels",
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${[1, 2].map((i) => `<Relationship Id="rId${i}" Type="${rel}/worksheet" Target="worksheets/sheet${i}.xml"/>`).join("")}</Relationships>`,
  );
  const sheet = (body) => `<worksheet xmlns="${ns}"><sheetData>${body}</sheetData></worksheet>`;
  zip.file(path, sheet(rows));
  zip.file(
    "xl/worksheets/sheet2.xml",
    sheet(
      `<row r="1"><c r="A1"><v>9</v></c>${defs.includes("Rates") ? '<c r="B1"><f>SUM(Rates)</f><v>9</v></c><c r="C1"><f>Data!B1+1</f><v>7</v></c>' : ""}</row>`,
    ),
  );
  return zip.generateAsync({ type: "arraybuffer" });
}
