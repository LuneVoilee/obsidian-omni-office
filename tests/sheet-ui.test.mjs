import assert from "node:assert/strict";
import { build } from "esbuild";
import { existsSync } from "node:fs";
import test from "node:test";
test("host spreadsheet controls, selection contrast and read-only embeds in Chromium", async t => {
  if (!existsSync("tests/hf-fixture.mjs")) return t.skip("Multi-sheet fixture unavailable");
  const { fixture, plain } = await import("./hf-fixture.mjs");
  const { chromium } = await import("playwright-core");
const stub = `
Object.assign(HTMLElement.prototype,{
 createEl(tag,opts={}){const el=document.createElement(tag);this.append(el);if(typeof opts==='string')opts={cls:opts};const {cls,text,attr,...other}=opts;el.className=cls||'';el.textContent=text??'';for(const key in attr)el.setAttribute(key,attr[key]);return Object.assign(el,other)},
 createDiv(o){return this.createEl('div',o)},createSpan(o){return this.createEl('span',o)},empty(){this.replaceChildren()},setText(t){this.textContent=t},addClass(...names){this.classList.add(...names)},removeClass(...names){this.classList.remove(...names)},toggleClass(n,b){this.classList.toggle(n,b)},setCssStyles(o){Object.assign(this.style,o)},setCssProps(o){for(const k in o)this.style.setProperty(k,o[k])},setAttr(k,v){this.setAttribute(k,v)}});
export const moment={locale:()=> 'en'};
export class FileView {
 constructor(leaf){this.app=leaf.app;this.contentEl=document.body.createDiv()}
 registerEvent(){}
}
export function setIcon(el,name){el.dataset.icon=name}
export class Menu {
 items=[]; addSeparator(){}
 addItem(cb){const item={setTitle(name){this.title=name;return this},setIcon(){return this},setChecked(){return this},onClick(fn){this.click=fn;return this}};cb(item);this.items.push(item)}
 showAtPosition(){window.items=this.items} showAtMouseEvent(){window.items=this.items}
}
export class TFile{} export const Platform={},normalizePath=p=>p;
export class Notice{constructor(message){window.messages.push(message);document.body.createDiv({text:message,cls:'notice'})}}
export class Modal{constructor(){this.root=document.createElement('dialog');this.titleEl=this.root.createEl('h2');this.contentEl=this.root.createDiv()}open(){document.body.append(this.root);this.root.showModal()}close(){this.root.remove();this.onClose?.()}}
`;
const source = await build({
  stdin: {
    contents: `import { OmniSpreadsheetView } from './src/views';
      import { renderSheetEmbed } from './src/embed/renderers/sheet';
      import { applyTabAppearance,applyEmbedAppearance } from './src/core/appearance';
      window.messages=[];
      const app={workspace:{on:(_,fn)=>window.changeTheme=fn},vault:{readBinary:async()=>data}};
      const host={app,settings:{appearance:{tabSkin:'office-native',embedSkin:'compact-flat',defaultPaper:'light',sheetFollowTheme:true,table:{cellOverride:'preserve'}},embeds:{maxRows:100,maxCols:30,embedMaxHeight:420}},
        decorateEditorView(view){applyTabAppearance(view.contentEl,this.settings);view.contentEl.dataset.omniEditorKind='sheet'}};
      window.openBook=async bytes=>{
        window.data=new Uint8Array(bytes).buffer;
        window.view=new OmniSpreadsheetView({app},host);
        view.file={extension:'xlsx',name:'test.xlsx'};
        await view.onLoadFile(view.file);
        const root=document.body.createDiv({cls:'omni-embed'});
        root.dataset.omniEmbedKind='sheet';applyEmbedAppearance(root,host.settings);
        await renderSheetEmbed({root,stage:root.createDiv({cls:'omni-embed-stage'}),file:view.file,plugin:host,isStale:()=>false,registerDispose:fn=>window.disposeEmbed=fn});
      }`,
    resolveDir: process.cwd(),
  },
  plugins: [
    {
      name: "stub",
      setup(b) {
        b.onResolve({ filter: /\/(pdf|docx|pptx)-view$/ }, () => ({ path: "other", namespace: "other" }));
        b.onLoad({ filter: /.*/, namespace: "other" }, () => ({ contents: `export class PdfView{} export class DocxView{} export class PptxView{} export const VIEW_TYPE_DOCX='', VIEW_TYPE_PPTX='', VIEW_TYPE_PDF='';` }));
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
if (!executablePath) return t.skip("Chromium not installed");
const browser = await chromium.launch({ headless: true, executablePath });
try {
  const page = await browser.newPage({ viewport: { width: 1440, height: 960 } }),
    errors = [];
  page.setDefaultTimeout(3000);
  page.on("pageerror", (e) => {
    errors.push(e.message);
    console.error(e.message);
  });
  await page.setContent(`<style>body {margin:0;--interactive-accent:blue;--background-primary:white;--background-secondary:#eee;--text-normal:black} .sheet-editor-root {height:420px}</style>
    <div class="view-header"><div class="view-actions"></div></div>`);
  await page.addStyleTag({ path: "styles.css" });
  await page.addScriptTag({ content: source.outputFiles[0].text });
  await page.evaluate(bytes => openBook(bytes), Array.from(new Uint8Array(await fixture(plain))));
  const get = sel => page.locator(sel);
  const choose = text => page.evaluate(text => items.find(i => i.title.includes(text)).click(), text);
  assert.equal(await get(".view-actions .docx-save-indicator").textContent(), "Saved");
  assert.equal(await get(".sheet-toolbar .docx-view-mode-toggle, .sheet-delete-tab-btn").count(), 0);
  for (const [selector, h] of [[".sheet-toolbar",36],[".sheet-formula-bar",28],[".sheet-tab-bar",30]]) {
    assert.equal((await get(selector).boundingBox()).height,h);
  }
  const editor = get(".sheet-editor-root");
  await page.evaluate(() => { document.body.classList.add("theme-dark"); changeTheme(); });
  assert.equal(await editor.getAttribute("data-omni-paper"),"dark");
  const active = get(".sheet-cell-active");
  await active.evaluate(el => {
    el.dataset.hasFill=el.dataset.hasColor="1";
    el.style.setProperty("--omni-cell-fill", "#112233");
    el.style.setProperty("--omni-cell-color", "white");
  });
  assert.deepEqual(await active.evaluate(el => {
    const css=getComputedStyle(el);return [css.backgroundColor,css.backgroundImage,css.color,css.outlineWidth];
  }), ["rgb(17, 34, 51)","none","rgb(255, 255, 255)","2px"]);
  assert.equal(await get(".omni-sheet-more").isVisible(), false);
  await editor.evaluate(el => el.style.width="280px");
  await get(".omni-sheet-more").click();
  assert.ok(await get('.omni-sheet-overflow [title="Rows and columns"]').isVisible());
  assert.ok(await get(".sheet-toolbar").evaluate(el => el.scrollWidth <= el.clientWidth));
  await page.keyboard.press("Escape");
  await get(".sheet-tab-bar [title=Sheets]").click();
  await get("dialog input").fill("Tax");
  await get("dialog input").press("Enter");
  assert.equal(await get(".sheet-tab.is-active").textContent(), "Tax Table");
  await get(".sheet-tab.is-active").click({button:"right"});
  await choose("Delete sheet");
  assert.match(await get("dialog").textContent(), /Tax Table/);
  await get("dialog button").first().click();
  await get(".sheet-col-header").first().click({button:"right"});
  assert.deepEqual(await page.evaluate(() => items.map(i=>i.title)), ["Insert column to the right", "Delete column"]);
  const embedded = get(".omni-embed td").first();
  assert.deepEqual(await embedded.evaluate(el => {
    el.closest(".omni-embed").dataset.omniCellOverride="theme";
    el.dataset.hasFill=el.dataset.hasColor="1";
    el.style.setProperty("--omni-cell-fill", "#112233");
    el.style.setProperty("--omni-cell-color", "white");
    const css=getComputedStyle(el);return [css.backgroundColor,css.color,css.userSelect];
  }), ["rgb(17, 34, 51)","rgb(255, 255, 255)","text"]);
  const capsule=get(".omni-embed > .omni-sheet-capsule");
  assert.equal(await get(".omni-embed th, .omni-embed .sheet-toolbar, .omni-embed .sheet-formula-bar").count(),0);
  assert.deepEqual(await capsule.evaluate(el => {const c=getComputedStyle(el);return [c.position,c.top,c.right,c.opacity]}),["absolute","8px","8px","0"]);
  await get(".omni-sheet-directory").focus();
  await page.waitForFunction(() => getComputedStyle(document.querySelector(".omni-sheet-capsule")).opacity==="1");
  await get(".omni-sheet-directory").click();
  await choose("Tax Table");
  assert.equal(await get(".omni-sheet-directory").textContent(), "Tax Table");
  await get(".omni-embed").hover();
  await get('.omni-sheet-capsule [title="More actions"]').click();
  await choose("Show row");
  assert.ok(await get(".omni-embed th").count()>0);
  await page.evaluate(async () => { disposeEmbed();await view.onClose(); });
  assert.equal(await get(".omni-sheet-status").count(),0);
  assert.deepEqual(errors, []);
} finally {
  await browser.close();
}
});
