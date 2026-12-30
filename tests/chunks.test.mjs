import test from "node:test";
import assert from "node:assert/strict";
import { createRequire } from "node:module";
import { existsSync, readFileSync } from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { execFileSync } from "node:child_process";
import { installBrowserGlobals } from "./setup-globals.cjs";

installBrowserGlobals();
const require = createRequire(import.meta.url);
const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");

// Ensure production artifacts exist (so `node --test` works standalone).
const artifacts = ["main.js", "styles.css", "exceljs.js", "pptx.js", "docx-md.js"];
if (artifacts.some((f) => !existsSync(path.join(root, f)))) {
  execFileSync(process.execPath, [path.join(root, "esbuild.config.mjs"), "production"], { cwd: root, stdio: "inherit" });
}

test("exceljs lazy chunk creates and serializes a real workbook", async () => {
  const ExcelJS = require(path.join(root, "exceljs.js"));
  const Ctor = ExcelJS.Workbook ? ExcelJS.Workbook : ExcelJS.default?.Workbook;
  assert.equal(typeof Ctor, "function", "exceljs.js must export Workbook on module.exports (expected by loadExcelJS)");
  const wb = new Ctor();
  const ws = wb.addWorksheet("Demo");
  ws.getCell("A1").value = 42;
  const buf = await wb.xlsx.writeBuffer();
  assert.ok(buf && (buf.byteLength ?? buf.length) > 1000);
});

test("pptx lazy chunk exposes init() on module.exports", () => {
  const mod = require(path.join(root, "pptx.js"));
  assert.equal(typeof mod.init, "function", "pptx.js must export init on module.exports (lib.init is called directly)");
});

test("docx-md lazy chunk converts a real minimal docx via mammoth and constructs TurndownService", async () => {
  const mod = require(path.join(root, "docx-md.js"));
  assert.equal(typeof mod.mammoth?.convertToHtml, "function");
  assert.equal(typeof mod.TurndownService, "function");

  const JSZip = require("jszip");
  const zip = new JSZip();
  zip.file("[Content_Types].xml",
    '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
  zip.folder("_rels").file(".rels",
    '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
  zip.folder("word").file("document.xml",
    '<?xml version="1.0"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
    '<w:body><w:p><w:r><w:t>Hello merged chunk</w:t></w:r></w:p></w:body></w:document>');
  const ab = await zip.generateAsync({ type: "arraybuffer" });
  const result = await mod.mammoth.convertToHtml({ arrayBuffer: ab });
  assert.ok(result.value.includes("Hello merged chunk"), `unexpected mammoth output: ${result.value}`);

  // TurndownService construction works; full HTML->MD string parsing requires real browser DOM.
  const td = new mod.TurndownService({ headingStyle: "atx" });
  assert.equal(td.options.headingStyle, "atx");
});

test("combined styles.css carries Any Viewer @settings block and Office Suite rules", () => {
  const css = readFileSync(path.join(root, "styles.css"), "utf8");
  assert.ok(css.includes("@settings"));
  assert.ok(css.includes("id: any-viewer"));
  assert.ok(css.includes(".docx-editor-root"));
});

test("manifest and versions.json agree and avoid forbidden wording", () => {
  const manifest = JSON.parse(readFileSync(path.join(root, "manifest.json"), "utf8"));
  const versions = JSON.parse(readFileSync(path.join(root, "versions.json"), "utf8"));
  assert.equal(manifest.id, "office-any-viewer");
  assert.ok(!manifest.description.toLowerCase().includes("obsidian"));
  assert.equal(versions[manifest.version], manifest.minAppVersion);
  assert.equal(manifest.isDesktopOnly, true);
});
