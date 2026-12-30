import test from "node:test";
import assert from "node:assert/strict";
import { createRequire } from "node:module";
import { installBrowserGlobals } from "./setup-globals.cjs";
import { installFakeDom } from "./fake-dom.cjs";

installBrowserGlobals();

const require = createRequire(import.meta.url);
const obsidianStub = require("./obsidian-stub.cjs");
const Module = require("node:module");
const origLoad = Module._load;
Module._load = function (request, ...rest) {
  if (request === "obsidian") return obsidianStub;
  if (request === "electron") return { shell: { openPath: async () => "" } };
  return origLoad.call(this, request, ...rest);
};

const xmldom = require("@xmldom/xmldom");
globalThis.DOMParser = xmldom.DOMParser;
globalThis.XMLSerializer = xmldom.XMLSerializer;
const JSZip = require("jszip");

const { loadSource } = await import("./bundle.mjs");
const linkSafety = await loadSource("vendor/office-suite/src/domain/pptx/services/pptx-link.ts");
const { PptxRenderer } = await loadSource(
  "vendor/office-suite/src/domain/pptx/services/pptx-renderer.ts",
);
const { PptxDocument } = await loadSource(
  "vendor/office-suite/src/infrastructure/pptx/pptx-document.ts",
);

test("PPTX hyperlink sanitizer allows only http(s)/mailto and strips obfuscation", () => {
  const { sanitizeExternalHyperlinkUrl, isSafeExternalHyperlink } = linkSafety;

  assert.equal(
    sanitizeExternalHyperlinkUrl("https://example.com/docs?a=1#b"),
    "https://example.com/docs?a=1#b",
  );
  assert.equal(sanitizeExternalHyperlinkUrl("http://example.com"), "http://example.com");
  assert.equal(sanitizeExternalHyperlinkUrl("mailto:user@example.com"), "mailto:user@example.com");

  for (const unsafe of [
    null,
    undefined,
    "",
    "javascript:alert(1)",
    "JaVaScRiPt:alert(1)",
    " java\nscript:alert(1)",
    "java\tscript:alert(1)",
    "data:text/html,<script>alert(1)</script>",
    "file:///C:/Windows/System32/calc.exe",
    "pfile:///C:/secret.txt",
    "ftp://example.com/file",
    "vbscript:msgbox(1)",
    "mailto:",
    "not a url",
    "/relative/path",
    "//example.com/protocol-relative",
    "ppaction://hlinkshowjump?jump=nextslide",
  ]) {
    assert.equal(
      sanitizeExternalHyperlinkUrl(unsafe),
      undefined,
      `${String(unsafe)} must be rejected`,
    );
    assert.equal(isSafeExternalHyperlink(unsafe), false);
  }
  assert.equal(isSafeExternalHyperlink("https://example.com"), true);
});

test("PPTX parser resolves r:id hyperlink targets and drops unsafe or action-only links", async () => {
  const zip = new JSZip();
  zip.file(
    "[Content_Types].xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>`,
  );
  zip.file(
    "ppt/presentation.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="9144000" cy="5143500"/></p:presentation>`,
  );
  zip.file(
    "ppt/_rels/presentation.xml.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/></Relationships>`,
  );
  const runWithLink = (rid, text, attrs) =>
    `<a:r><a:rPr lang="en-US">${attrs ?? `<a:hlinkClick r:id="${rid}" tooltip="${text} tooltip"/>`}</a:rPr><a:t>${text}</a:t></a:r>`;
  zip.file(
    "ppt/slides/slide1.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:cSld><p:spTree>
  <p:sp><p:nvSpPr><p:cNvPr id="1" name="Box"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p>${runWithLink("rId2", "safe")}${runWithLink("rId3", "bad")}${runWithLink("rId4", "action", '<a:hlinkClick action="ppaction://hlinkshowjump?jump=nextslide"/>')}${runWithLink("rId5", "rawaction", '<a:hlinkClick r:id="rId5" action="javascript:alert(1)"/>')}</a:p></p:txBody></p:sp>
</p:spTree></p:cSld></p:sld>`,
  );
  zip.file(
    "ppt/slides/_rels/slide1.xml.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/safe" TargetMode="External"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="javascript:alert(1)" TargetMode="External"/><Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="ppaction://hlinkshowjump?jump=nextslide" TargetMode="External"/><Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/fallback-no-action" TargetMode="External"/></Relationships>`,
  );

  const bytes = await zip.generateAsync({ type: "arraybuffer" });
  const doc = await PptxDocument.load(bytes);
  const slide = doc.getSlide(0);
  assert.ok(slide, "slide parsed");
  const runs = slide.elements.flatMap((el) => (el.paragraphs ?? []).flatMap((p) => p.runs));
  const byText = new Map(runs.map((r) => [r.text, r]));

  assert.deepEqual(byText.get("safe").hyperlink, {
    url: "https://example.com/safe",
    tooltip: "safe tooltip",
  });
  assert.equal(byText.get("bad").hyperlink, undefined, "javascript: target dropped");
  assert.equal(byText.get("action").hyperlink, undefined, "ppaction command dropped");
  // rId5 has a safe relationship target, and its javascript: action must not
  // override the resolved relationship target.
  assert.deepEqual(byText.get("rawaction").hyperlink, {
    url: "https://example.com/fallback-no-action",
    tooltip: undefined,
  });
});

test("PPTX renderer emits anchors only for whitelisted URLs and keeps text otherwise", () => {
  installFakeDom();
  const element = {
    id: "shape1",
    name: "TextBox",
    type: "text",
    x: 0,
    y: 0,
    width: 300,
    height: 120,
    rotation: 0,
    zIndex: 0,
    paragraphs: [
      {
        runs: [
          { text: "safe", hyperlink: { url: "https://example.com/docs", tooltip: "Docs" } },
          { text: "bad", hyperlink: { url: "javascript:alert(1)" } },
          { text: "plain" },
        ],
      },
    ],
  };
  const slide = {
    index: 0,
    slideNumber: 1,
    id: "s1",
    title: "T",
    elements: [element],
    transition: null,
    notes: "",
  };
  const presentation = {
    title: "T",
    width: 960,
    height: 540,
    emuWidth: 9144000,
    emuHeight: 5143500,
    slides: [slide],
    theme: { colors: {} },
  };

  const slideEl = PptxRenderer.renderSlide(slide, presentation, { showSlideNumberBadge: false });
  const runs = slideEl.querySelectorAll(".office-pptx-run");
  assert.equal(runs.length, 3);

  const anchors = slideEl.querySelectorAll("a");
  assert.equal(anchors.length, 1, "only the https run renders as a link");
  assert.equal(anchors[0].href, "https://example.com/docs");
  assert.equal(anchors[0].target, "_blank");
  assert.equal(anchors[0].rel, "noopener noreferrer");
  assert.equal(anchors[0].title, "Docs");
  assert.equal(anchors[0].textContent, "safe");

  const badRun = runs.find((r) => r.textContent === "bad");
  assert.equal(badRun.tagName, "SPAN", "javascript: hyperlink rendered as plain text");
  assert.equal(badRun.href, undefined);
  assert.equal(badRun.title, undefined);
});
