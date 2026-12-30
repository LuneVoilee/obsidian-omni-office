import assert from "node:assert/strict";
import { chromium } from "playwright-core";
import { build } from "esbuild";
import { existsSync } from "node:fs";
import { fixture, plain, extra } from "./hf-fixture.mjs";
const entry = "./src/core/sheet-reload.ts";
const stub = `
Object.assign(HTMLElement.prototype,{
 createEl(tag,opts={}){const el=document.createElement(tag);this.append(el);if(typeof opts==='string')opts={cls:opts};const {cls,text,attr,...other}=opts;el.className=cls||'';el.textContent=text??'';for(const key in attr)el.setAttribute(key,attr[key]);return Object.assign(el,other)},
 createDiv(o){return this.createEl('div',o)},createSpan(o){return this.createEl('span',o)},empty(){this.replaceChildren()},setText(t){this.textContent=t},addClass(...names){this.classList.add(...names)},removeClass(...names){this.classList.remove(...names)},toggleClass(n,b){this.classList.toggle(n,b)},setCssStyles(o){Object.assign(this.style,o)},setCssProps(o){for(const k in o)this.style.setProperty(k,o[k])},setAttr(k,v){this.setAttribute(k,v)}});
export const moment={locale:()=> 'en'};
export class FileView{constructor(leaf){this.app=leaf.app;this.contentEl=document.body.createDiv()}}
export class TFile{}
export class Notice{constructor(message){window.messages.push(message);document.body.createDiv({text:message,cls:'notice'})}}
export class Modal{constructor(){this.root=document.createElement('dialog');this.titleEl=this.root.createEl('h2');this.contentEl=this.root.createDiv()}open(){document.body.append(this.root);this.root.showModal()}close(){this.root.remove();this.onClose?.()}}
`;
const source = await build({
  stdin: {
    contents: `import {ReloadableSpreadsheetView as SpreadsheetView} from '${entry}';window.messages=[];window.openBook=async bytes=>{if(window.view)await view.onClose();if(bytes)window.data=new Uint8Array(bytes).buffer;window.view=new SpreadsheetView({app:{vault:{readBinary:async()=>data,modifyBinary:async(_,bytes)=>window.data=bytes}}});view.file={extension:'xlsx',name:'test.xlsx'};await view.onLoadFile(view.file)}`,
    resolveDir: process.cwd(),
  },
  plugins: [
    {
      name: "stub",
      setup(b) {
        b.onResolve({ filter: /^obsidian$/ }, () => ({ path: "obsidian", namespace: "stub" }));
        b.onLoad({ filter: /.*/, namespace: "stub" }, () => ({ contents: stub }));
      },
    },
  ],
  bundle: true,
  platform: "browser",
  write: false,
});
const executablePath = [
  process.env.CHROME_PATH,
  "C:/Program Files/Google/Chrome/Application/chrome.exe",
  "C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe",
  "/usr/bin/chromium",
  "/usr/bin/google-chrome",
].find((x) => x && existsSync(x));
const browser = await chromium.launch({ headless: true, executablePath });
try {
  const page = await browser.newPage({ viewport: { width: 1440, height: 960 } }),
    errors = [];
  page.setDefaultTimeout(3000);
  page.on("pageerror", (e) => {
    errors.push(e.message);
    console.error(e.message);
  });
  await page.setContent(
    "<style>body{margin:0;--omni-accent:blue;--text-selection:#dce6ff}.sheet-editor-root{height:90vh} .sheet-editor-root:empty{display:none}</style>",
  );
  await page.addStyleTag({ path: "styles.css" });
  await page.addScriptTag({ content: source.outputFiles[0].text });
  const open = async (rows) =>
    page.evaluate((bytes) => openBook(bytes), Array.from(new Uint8Array(await fixture(rows))));
  const cell = (r, c) => page.locator(`td[data-row="${r}"][data-col="${c}"]`).last(),
    input = page.locator(".sheet-formula-input").last(),
    tabs = page.locator(".sheet-tabs-list").last().locator(".sheet-tab");
  const fill = async (text) => {
    await input.fill(text);
    await input.press("Enter");
  };
  await open(plain + extra);
  assert.equal(await cell(0, 1).textContent(), "6");
  assert.equal(await cell(0, 2).textContent(), "2");
  assert.equal(await cell(0, 3).textContent(), "1-2-3");
  const inline = page.locator(".sheet-cell-editor").last();
  const focused = (field) => field.evaluate(el => el === document.activeElement);
  await cell(6, 3).click();
  await page.keyboard.type("=MissingName");
  assert.ok(await focused(inline));
  assert.equal(await input.inputValue(), "=MissingName");
  await page.keyboard.press("Enter");
  assert.equal(await cell(6, 3).textContent(), "#NAME?");
  await cell(6, 3).dblclick();
  assert.ok(await focused(inline));
  assert.equal(await inline.inputValue(), "=MissingName");
  await inline.fill("=SU");
  const menu = page.locator(".omni-formula-list").last();
  const rect = await cell(6, 3).boundingBox();
  const popup = await menu.boundingBox();
  assert.ok(Math.abs(popup.x - rect.x) < 3 && Math.abs(popup.y - rect.y - rect.height) < 10);
  await menu.getByText("SUM", { exact: true }).click();
  assert.ok(await focused(inline));
  assert.equal(await inline.inputValue(), "=SUM()");
  await input.fill("=A1+1");
  assert.equal(await inline.inputValue(), "=A1+1");
  await inline.click();
  await inline.press("Escape");
  assert.equal(await cell(6, 3).textContent(), "#NAME?");
  await page.keyboard.press("F2");
  assert.equal(await inline.inputValue(), "=MissingName");
  await inline.fill("=1+1");
  await inline.press("Tab");
  assert.equal(await cell(6, 3).textContent(), "2");
  await cell(7, 3).click();
  await page.keyboard.type("=");
  await tabs.nth(1).click();
  await cell(0, 0).click();
  await page.keyboard.press("Enter");
  assert.equal(await cell(7, 3).textContent(), "9");
  const drag = async (from, to) => {
    await from.hover();
    await page.mouse.down();
    await to.hover();
    await page.mouse.up();
  };
  await cell(1, 3).click();
  await page.keyboard.type("=SUM(");
  await cell(1, 0).click();
  assert.equal(await input.inputValue(), "=SUM(A2");
  await drag(cell(2, 0), cell(0, 0));
  assert.equal(await input.inputValue(), "=SUM(A1:A3");
  await cell(1, 0).click({ modifiers: ["Shift"] });
  assert.equal(await input.inputValue(), "=SUM(A2:A3");
  await cell(0, 0).click({ modifiers: ["Control"] });
  assert.equal(await input.inputValue(), "=SUM(A2:A3,A1");
  await page.keyboard.press("Enter");
  assert.equal(await cell(1, 3).textContent(), "6");
  await cell(1, 3).click();
  await input.focus();
  await input.evaluate(el => el.setSelectionRange(5, 10));
  await drag(cell(0, 0), cell(1, 0));
  assert.equal(await input.inputValue(), "=SUM(A1:A2,A1)");
  await input.press("Escape");
  assert.equal(await input.inputValue(), "=SUM(A2:A3,A1)");
  await input.fill("=");
  await cell(0, 0).click();
  await cell(1, 0).click();
  await page.keyboard.type("+");
  await cell(2, 0).click();
  assert.equal(await input.inputValue(), "=A2+A3");
  await input.press("Escape");
  await cell(3, 2).click();
  assert.match(await cell(3, 2).getAttribute("class"), /omni-cached/);
  assert.match(await page.locator(".omni-formula-hint").last().textContent(), /Excel cache/);
  await cell(3, 1).click();
  await page.keyboard.press("Delete");
  await page.keyboard.press("Delete");
  assert.equal(await page.evaluate(() => messages.filter((x) => x.includes("B4:B5")).length), 1);
  await cell(1, 2).click();
  await input.fill("=SU");
  await page.locator(".omni-formula-list").last().getByText("SUM", { exact: true }).click();
  assert.equal(await input.inputValue(), "=SUM()");
  await cell(0, 0).hover();
  await page.mouse.down();
  await cell(2, 0).hover();
  await page.mouse.up();
  assert.equal(await input.inputValue(), "=SUM(A1:A3)");
  assert.equal(await cell(1, 0).getAttribute("data-omni-edges"), "left right");
  await input.press("F4");
  await page.keyboard.type(")");
  assert.equal(await input.inputValue(), "=SUM($A$1:$A$3)");
  await input.press("Enter");
  assert.equal(await cell(1, 2).textContent(), "6");
  await cell(1, 2).click();
  await input.fill("=");
  await cell(1, 0).click();
  await tabs.nth(1).click();
  await cell(0, 0).click();
  assert.equal(await input.inputValue(), "='Tax Table'!A1");
  await input.press("Escape");
  assert.equal(await input.inputValue(), "=SUM($A$1:$A$3)");
  await input.fill("=");
  await tabs.nth(1).click();
  await cell(0, 0).click();
  await input.press("Enter");
  assert.equal(await cell(1, 2).textContent(), "9");
  await input.fill("=1+");
  await input.press("Enter");
  assert.equal(await input.inputValue(), "=1+");
  assert.ok(await page.evaluate(() => messages.some((x) => x.includes("invalid"))));
  await input.press("Escape");
  await input.fill("=2+3");
  await input.dispatchEvent("keydown", { key: "Enter", isComposing: true });
  assert.equal(await input.inputValue(), "=2+3");
  await cell(0, 0).click();
  assert.equal(await cell(2, 2).textContent(), "5");
  await fill("7");
  assert.equal(await cell(0, 1).textContent(), "12");
  await page.evaluate(() => view.requestSave());
  await page.evaluate(() => openBook());
  assert.equal(await cell(0, 1).textContent(), "12");
  await cell(2, 3).dblclick();
  await page.locator(".sheet-cell-editor").last().fill("=SUM(");
  await cell(0, 0).click();
  await input.click();
  await input.press("End");
  await input.press(",");
  assert.equal(await inline.inputValue(), "=SUM(A1,");
  await cell(1, 0).click();
  assert.equal(await input.inputValue(), "=SUM(A1,A2");
  assert.equal(await cell(1, 0).getAttribute("data-omni-ref"), "1");
  await input.press(")");
  await input.press("Enter");
  assert.equal(await cell(2, 3).textContent(), "9");
  await cell(3, 3).click();
  await input.fill("=SUM(Rat");
  await input.press("Tab");
  assert.equal(await input.inputValue(), "=SUM(Rates");
  await input.press("Escape");
  await open(plain);
  await page.locator('[title="Insert row below"]').last().click();
  assert.equal(await cell(2, 0).textContent(), "2");
  await page.locator('[title="Undo (Ctrl+Z)"]').last().click();
  assert.equal(await cell(1, 0).textContent(), "2");
  await page.locator('[title="Redo (Ctrl+Y)"]').last().click();
  assert.equal(await cell(2, 0).textContent(), "2");
  await page.locator(".sheet-delete-tab-btn").last().click();
  assert.match(await page.locator("dialog").textContent(), /Data/);
  await page.locator("dialog button").first().click();
  await open(plain);
  for (let i = 0; i < 3; i++) {
    await cell(6 + i, 0).click();
    await fill(String(i + 1));
  }
  await page.evaluate(() => {
    const vault = view.app.vault;
    window.restoreWrite = vault.modifyBinary;
    vault.modifyBinary = async () => { throw Error("EBUSY: resource busy or locked, open 'test.xlsx'"); };
  });
  await cell(6, 1).click();
  await fill("=sum(A7:A9)");
  await page.evaluate(() => view.requestSave());
  assert.equal(await cell(6, 1).textContent(), "6");
  assert.match(await page.evaluate(() => messages.at(-1)), /test.xlsx.*unsaved.*WPS.*EBUSY/s);
  await page.evaluate(() => { view.app.vault.modifyBinary = window.restoreWrite; });
  await page.getByRole("button", { name: "Unsaved · Retry" }).last().click();
  await page.waitForFunction(() => !view.dirty);
  assert.equal(await page.locator(".docx-save-indicator").last().textContent(), "Saved");
  await page.evaluate(() => openBook());
  assert.equal(await cell(6, 1).textContent(), "6");
  await open(plain);
  await page.evaluate(async bytes => {
    view.onCellEditFinished(0, 0, "10");
    window.data = new Uint8Array(bytes).buffer;
    await view.requestSave();
  }, Array.from(new Uint8Array(await fixture(plain.replace("<v>3</v>", "<v>8</v>")))));
  await page.getByRole("button", { name: "Reload and restore edits" }).click();
  await page.waitForFunction(() => !view.dialog && !view.dirty);
  assert.equal(await cell(0, 1).textContent(), "20");
  await page.evaluate(() => openBook());
  assert.equal(await cell(0, 1).textContent(), "20");
  await page.evaluate(() => view.onClose());
  assert.deepEqual(errors, []);
  console.log("Chromium spreadsheet interaction checks passed");
} finally {
  await browser.close();
}
