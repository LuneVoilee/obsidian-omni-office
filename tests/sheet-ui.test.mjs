import { checkSheetGestures } from "./sheet-gestures.mjs";
import assert from "node:assert/strict";
import { build } from "esbuild";
import { existsSync } from "node:fs";
import test from "node:test";
test("host spreadsheet controls, selection contrast and read-only embeds in Chromium", async t => {
  if (!existsSync("tests/hf-fixture.mjs")) return t.skip("Multi-sheet fixture unavailable");
  const { fixture, plain } = await import("./hf-fixture.mjs");
  const { chromium } = await import("playwright-core");
const stub = `
Element.prototype.createSvg=function(tag,{attr}){
 const el=document.createElementNS('http://www.w3.org/2000/svg',tag);
 for(const key in attr)el.setAttribute(key,attr[key]);this.append(el);return el;
};
Object.assign(HTMLElement.prototype,{
 createEl(tag,opts={}){const el=document.createElement(tag);this.append(el);if(typeof opts==='string')opts={cls:opts};const {cls,text,attr,...other}=opts;el.className=cls||'';el.textContent=text??'';for(const key in attr)el.setAttribute(key,attr[key]);return Object.assign(el,other)},
 createDiv(o){return this.createEl('div',o)},createSpan(o){return this.createEl('span',o)},empty(){this.replaceChildren()},setText(t){this.textContent=t},addClass(...names){this.classList.add(...names)},removeClass(...names){this.classList.remove(...names)},toggleClass(n,b){this.classList.toggle(n,b)},setCssStyles(o){Object.assign(this.style,o)},setCssProps(o){for(const k in o)this.style.setProperty(k,o[k])},setAttr(k,v){this.setAttribute(k,v)}});
export const loadPdfJs=async()=>window.pdfjsLib;
export const moment={locale:()=> 'en'};
export class FileView {
 constructor(leaf){this.app=leaf.app;this.contentEl=document.body.createDiv()}
 registerEvent(){}
}
export function setIcon(el,name){el.dataset.icon=name}
export class MarkdownRenderChild {
 cleanups=[];load(){} register(fn){this.cleanups.push(fn)} unload(){this.cleanups.splice(0).reverse().forEach(fn=>fn())}
 registerDomEvent(el,type,fn){el.addEventListener(type,fn);this.register(()=>el.removeEventListener(type,fn))}
}
export class Menu {
 onHide(fn){this.close=fn} hide(){this.close?.()}
 items=[]; addSeparator(){}
 addItem(cb){const item={setTitle(name){this.title=name;return this},setIcon(){return this},setChecked(value){this.checked=value;return this},onClick(fn){this.click=fn;return this}};cb(item);this.items.push(item)}
 showAtPosition(){window.menu=this;window.items=this.items} showAtMouseEvent(){window.items=this.items}
}
export class TFile{} export const Platform={},normalizePath=p=>p;
export class Notice{constructor(message){window.messages.push(message);document.body.createDiv({text:message,cls:'notice'})}}
export class Modal{constructor(){this.root=document.createElement('dialog');this.titleEl=this.root.createEl('h2');this.contentEl=this.root.createDiv()}open(){document.body.append(this.root);this.root.showModal()}close(){this.root.remove();this.onClose?.()}}
`;
const source = await build({
  stdin: {
    contents: `import { OmniSpreadsheetView } from './src/views';
      import { Decoration, EditorView, WidgetType } from "@codemirror/view";
      import { selectEmbedLink, guardFrameClick } from "./src/embed/live-edit";
      import { renderSheetEmbed } from './src/embed/renderers/sheet';
      import { applyTabAppearance,applyEmbedAppearance } from './src/core/appearance';
      import { EmbedController } from './src/embed/controller';
      import { TFile } from 'obsidian';
      import { PptxDocument } from './vendor/office-suite/src/infrastructure/pptx/pptx-document';
      window.documentPreview=extension=>{
        const wrap=document.body.createDiv('markdown-source-view mod-cm6');
        const content=wrap.createDiv('cm-content cm-lineWrapping');
        wrap.style.width='744px';
        const file=Object.assign(new TFile(),{name:'demo.'+extension,path:'demo.'+extension,extension});
        const block=content.createDiv('internal-embed');
        block.setAttribute('src',file.path);
        if(extension==='pdf'){
          block.classList.add('pdf-embed');
          block.style.cssText='height:1300px;min-height:1100px';
          block.createEl('canvas');
        }
        content.createDiv({cls:'cm-line after-card',text:'Next paragraph'});
        window.pdfjsLib={getDocument:()=>({promise:Promise.resolve({numPages:1,destroy(){},getPage:async()=>({
          getViewport:({scale})=>({width:600*scale,height:900*scale}),render:()=>({promise:Promise.resolve()}),cleanup(){}
        })})})};
        PptxDocument.load=async()=>({getPresentation:()=>({width:960,height:540,slides:[{elements:[]}]})});
        window.opens=[];
        const controller=new EmbedController({settings:{...host.settings,pdfOwned:true,pdfCmapUrl:'off',
          embeds:{...host.settings.embeds,enablePdf:true,enablePptx:true}},app:{
          metadataCache:{getFirstLinkpathDest:()=>file},vault:{readBinary:async()=>new ArrayBuffer(0)},
          workspace:{getLeaf:dest=>({setViewState:async()=>opens.push(dest)})}}});
        controller.sweep(wrap,'note.md');
        window.closeDocument=()=>{controller.dispose();wrap.remove()};
      };
      window.messages=[];
      window.copies=[];
      const app={workspace:{on:(_,fn)=>window.changeTheme=fn},vault:{getAbstractFileByPath:()=>null,createBinary:async(path,bytes)=>{copies.push(bytes);return {path}},read:async()=>data,modify:async(_,text)=>window.data=text,readBinary:async()=>data,modifyBinary:async(_,bytes)=>window.data=bytes}};
      const host={app,settings:{appearance:{tabSkin:'office-native',embedSkin:'compact-flat',defaultPaper:'light',sheetFollowTheme:true,table:{cellOverride:'preserve'}},embeds:{maxRows:100,maxCols:30,embedMaxHeight:420}},
        decorateEditorView(view){applyTabAppearance(view.contentEl,this.settings);view.contentEl.dataset.omniEditorKind='sheet'}};
      window.preview=async (container,extension,width,height,source)=>{
        const wrap=document.body.createDiv({cls:container});
        wrap.style.cssText='width:900px;padding-top:0;overflow:hidden';
        wrap.createDiv({cls:'preceding-text',text:'记录在工作室全局存档中，按积木独立累计（每次包含该积木的游戏完成发售即推进熟练度）：'});
        if(container==="cm-embed-block") {
          wrap.createDiv('embed-actions').createDiv('edit-block-button');
        }
        const block=wrap.createDiv({cls:'internal-embed'});
        block.style.overflow='hidden';
        block.tabIndex=-1;
        window.widgetClicks=0;
        block.addEventListener('click',()=>{if(document.activeElement===block)window.widgetClicks++});
        block.addEventListener('click',guardFrameClick,true);
        let editLink, editor;
        if(container==='cm-embed-block')editLink=()=>selectEmbedLink(block);
        if(container==='live-note') {
          const link='![[游戏类型与游戏积木.xlsx#游戏类型建模]]';
          const doc='正文 '+link+link;
          class Embed extends WidgetType { toDOM(){return block} }
          const from=doc.lastIndexOf(link);
          editor=new EditorView({doc,parent:wrap,extensions:[EditorView.decorations.of(view=>
            view.state.selection.main.empty ? Decoration.set([Decoration.replace({widget:new Embed()}).range(from,doc.length)]) : Decoration.none)]});
          window.noteEditor=editor;
          editLink=()=>selectEmbedLink(block);
        }
        const root=block.createDiv({cls:'omni-embed'});
        Object.assign(root.style,{width,height});
        root.dataset.omniEmbedKind='sheet';applyEmbedAppearance(root,host.settings);
        window.destinations=[];
        const workspace={getLeaf:(...args)=>({setViewState:async()=>{},view:{applyFragment:f=>destinations.push([...args,f.type])}})};
        const text=source ?? Array(40).fill(Array(7).fill('Example').join(extension==='csv'?',':'\\t')).join('\\n');
        const cleanups=[];
        window.closePreview=()=>{cleanups.reverse().forEach(fn=>fn());editor?.destroy();wrap.remove()};
        const plugin={settings:host.settings,app:{workspace,vault:{read:async()=>text,readBinary:async()=>new Uint8Array(source).buffer}}};
        window.previewSettings=plugin.settings.embeds;
        await renderSheetEmbed({root,editLink,stage:root.createDiv({cls:'omni-embed-stage'}),file:{extension,name:'data.'+extension,path:'data.'+extension},plugin,
          isStale:()=>!root.isConnected,registerDispose:fn=>cleanups.push(fn)});
      };
      window.openBook=async (bytes,extension="xlsx")=>{
        window.data=typeof bytes==="string"?bytes:new Uint8Array(bytes).buffer;
        window.view=new OmniSpreadsheetView({app},host);
        view.leaf={openFile:async file=>{window.opened=file.path}};
        view.file={extension,name:'test.'+extension,path:'test.'+extension};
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
  await page.setContent(`<style>body {margin:0;--background-modifier-border:#aaa;--interactive-accent:blue;--background-primary:white;--background-secondary:#eee;--text-normal:black} .sheet-editor-root {height:420px}</style>
    <div class="view-header"><div class="view-actions"></div></div>`);
  // Live Preview mounts PDFs directly in cm-content with a high-specificity native size.
  await page.addStyleTag({ content: `.markdown-source-view.mod-cm6 .cm-content > .pdf-embed {
    width:100%;height:800px;display:flex;flex-direction:column;overflow:hidden;box-sizing:border-box;border:1px solid black
  }` });
  await page.addStyleTag({ path: "styles.css" });
  await page.addScriptTag({ content: source.outputFiles[0].text });
  await checkDocumentCards(page);
  await checkPreviews(page, Array.from(new Uint8Array(await fixture(plain))));
  const padded = await fixture(`<row r="1"><c r="A1" t="inlineStr"><is><t>Header</t></is></c><c r="D1"><v>0</v></c></row>
    <row r="8"><c r="D8"><v>42</v></c></row><row r="500"><c r="Z500" s="1"/></row>`);
  await page.evaluate(bytes => preview("cm-embed-block", "xlsx", "", "", bytes), Array.from(new Uint8Array(padded)));
  assert.deepEqual(await page.locator(".omni-embed td").allTextContents(), ["Header", "0", "", "42"]);
  assert.equal(await page.locator(".omni-embed-note").count(), 0);
  await page.evaluate(() => closePreview());
  await page.evaluate(bytes => openBook(bytes), Array.from(new Uint8Array(await fixture(plain))));
  const get = sel => page.locator(sel);
  async function checkFunctions() {
    const fx = get(".omni-quick-functions");
    await fx.click();
    const rows = get('.omni-fx-list [role="option"]'), search = get(".omni-fx input");
    const categories = get('.omni-fx-categories [role="option"]');
    const names = () => rows.locator("span:first-child").allTextContents();
    const common = ["SUMIF", "MAX", "COUNT", "IF", "AVERAGE", "SUM", "TODAY"];
    assert.equal(await get(".omni-fx-tabs, .omni-fx select, .omni-fx-list [title], .omni-fx-list[aria-label]").count(), 0);
    assert.equal(await categories.first().textContent(), "Common functions");
    assert.deepEqual(await names(), common);
    await search.press("ArrowDown");
    assert.match(await get(".omni-fx-signature").textContent(), /^MAX\(/);
    await search.fill("xlookup");
    assert.deepEqual(await names(), ["XLOOKUP"]);
    await search.fill("");
    assert.deepEqual(await names(), common);
    await categories.nth(1).click();
    assert.equal(await rows.count(), 425);
    await get(".omni-fx-categories").getByText("Statistical", { exact: true }).click();
    assert.ok((await names()).includes("AVERAGE"));
    await get(".omni-fx-categories").getByText("Logical", { exact: true }).click();
    assert.ok((await names()).includes("IF"));
    await search.fill("SUMIF");
    assert.equal(await rows.count(), 0);
    assert.ok(await get(".omni-fx .mod-cta").isDisabled());
    await categories.nth(1).click();
    assert.equal(await rows.count(), 2);
    await search.fill("求和");
    assert.ok(await rows.count() >= 3);
    await search.fill("sumif");
    assert.match(await get(".omni-fx-signature").textContent(), /SUMIF\(range, criteria, \[sum_range\]\)/);
    assert.match(await get(".omni-fx-footer").textContent(), /Sum cells/);
    await search.press("ArrowDown");
    await search.press("Enter");
    const input = get(".sheet-formula-input");
    assert.equal(await input.inputValue(), "=SUMIFS()");
    assert.equal(await input.evaluate(el => el.selectionStart), 8);
    await input.press("Escape");
    const original = await input.inputValue();
    await fx.click();
    await search.fill("concat");
    await rows.first().dblclick();
    assert.equal(await input.inputValue(), "=CONCAT()");
    await input.press("Escape");
    await fx.click();
    await get(".omni-fx .modal-button-container button").last().click();
    assert.equal(await input.inputValue(), original);
  }
  await checkFunctions();
  const choose = text => page.evaluate(text => items.find(i => i.title.includes(text)).click(), text);
  assert.equal(await get(".view-actions .docx-save-indicator").textContent(), "Saved");
  assert.equal(await get(".sheet-toolbar .docx-view-mode-toggle, .sheet-delete-tab-btn").count(), 0);
  for (const [selector, h] of [[".sheet-toolbar",40],[".sheet-formula-bar",28],[".sheet-tab-bar",30]]) {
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
    const css=getComputedStyle(el);return [css.backgroundColor,css.backgroundImage,css.color,css.outlineStyle];
  }), ["rgb(17, 34, 51)","none","rgb(255, 255, 255)","none"]);
  const cell = (r,c) => get(`.sheet-editor-root td[data-row="${r}"][data-col="${c}"]`);
  const range = () => page.evaluate(() => view.grid.selectionRange);
  // Sample the painted pixels, including grid seams and the adjacent header strips.
  async function checkFrame(last) {
    const first = await cell(0,0).boundingBox(), end = await last.boundingBox();
    const x = Math.round(first.x)-4, y = Math.round(first.y)-4;
    const width = Math.round(end.x + end.width)-x+4, height = Math.round(end.y + end.height)-y+4;
    const png = await page.screenshot({clip: {x, y, width, height}});
    const mismatch = await page.evaluate(async base64 => {
      const image = new Image();
      image.src = `data:image/png;base64,${base64}`;
      await image.decode();
      const canvas = document.createElement("canvas");
      const w = canvas.width = image.width, h = canvas.height = image.height;
      const ctx = canvas.getContext("2d");
      ctx.drawImage(image,0,0);
      const pixels = ctx.getImageData(0,0,w,h).data;
      for (let y=0; y<h; y++) for (let x=0; x<w; x++) {
        const depth = Math.min(x,y,w-1-x,h-1-y)-4;
        if (depth > 2 || (x >= w-12 && y >= h-12)) continue; // Fill handle
        const i = (y*w+x)*4;
        const blue = pixels[i] === 0 && pixels[i+1] === 0 && pixels[i+2] === 255;
        if (blue !== (depth === 0 || depth === 1)) return {x,y,depth,blue};
      }
      return null;
    }, png.toString("base64"));
    assert.equal(mismatch, null);
  }
  async function checkStyledFrame() {
    await page.evaluate(() => {
      const a1 = view.currentSheet.cells["0,0"];
      a1.style = { ...a1.style, borderTop: "3px solid white", borderRight: "3px solid white",
        borderBottom: "2px solid white", borderLeft: "2px solid white" };
      view.renderGrid();
    });
    await cell(0,0).click();
    await cell(2,1).click({ modifiers: ["Shift"] });
    assert.equal(await cell(0,0).evaluate(el => getComputedStyle(el).borderRightWidth), "3px");
    assert.deepEqual(await cell(0,0).evaluate(el => [getComputedStyle(el.closest("table")).borderCollapse,
      el.getBoundingClientRect().left === el.parentElement.nextElementSibling.cells[el.cellIndex].getBoundingClientRect().left,
      getComputedStyle(el.previousElementSibling).borderRightWidth]), ["separate", true, "0px"]);
    assert.equal(await cell(2,1).getAttribute("data-omni-border"), "bottom right");
    await checkFrame(cell(2,1));
  }
  await checkFrame(cell(0,0));
  await checkSheetGestures(page, cell, get(".sheet-formula-input"), get(".sheet-cell-editor"));
  await page.evaluate(() => view.requestSave());
  await cell(0,0).click();
  const grid = get(".sheet-editor-root .sheet-grid-container");
  const scale = get(".omni-sheet-zoom button").nth(1);
  const wheel = (deltaY,ctrlKey=true,n=1) => grid.evaluate((el,[deltaY,ctrlKey,n]) => {
    const {x,y}=el.getBoundingClientRect();
    let canceled;
    for (let i=0;i<n;i++) canceled=!el.dispatchEvent(new WheelEvent("wheel",{deltaY,ctrlKey,clientX:x+60,clientY:y+40,bubbles:true,cancelable:true}));
    return canceled;
  },[deltaY,ctrlKey,n]);
  const before = await active.boundingBox();
  assert.equal(await wheel(-100,false),false);
  assert.equal(await scale.textContent(),"100%");
  assert.equal(await wheel(-100),true);
  assert.equal(await scale.textContent(),"110%");
  assert.ok(Math.abs((await active.boundingBox()).width/before.width-1.1)<0.02);
  assert.equal((await get(".sheet-toolbar").boundingBox()).height,40);
  await grid.focus();
  await page.keyboard.press("Control+PageDown");
  assert.equal(await scale.textContent(),"100%");
  await page.keyboard.press("Control+PageUp");
  assert.equal(await scale.textContent(),"110%");
  await wheel(100,true,15);
  assert.equal(await scale.textContent(),"10%");
  await wheel(-100,true,42);
  assert.equal(await scale.textContent(),"400%");
  await scale.click();
  assert.equal(await scale.textContent(),"100%");
  await page.keyboard.press("Control+End");
  assert.deepEqual(await range(),{startRow:2,endRow:2,startCol:3,endCol:3});
  await page.keyboard.press("Control+Shift+Home");
  assert.deepEqual(await range(),{startRow:2,endRow:0,startCol:3,endCol:0});
  await page.keyboard.press("Control+g");
  await get(".sheet-address-input").fill("B2");
  await page.keyboard.press("Enter");
  await page.keyboard.press("Shift+Space");
  assert.equal((await range()).startRow,1);
  assert.equal((await range()).endCol,await page.evaluate(()=>view.currentSheet.colCount-1));
  await page.keyboard.press("Control+Home");
  await page.keyboard.press("Control+Space");
  assert.equal((await range()).endRow,await page.evaluate(()=>view.currentSheet.rowCount-1));
  await page.keyboard.press("Control+f");
  await get(".omni-sheet-find input").fill("xlookup");
  assert.equal((await range()).startCol,2);
  await page.keyboard.press("Escape");
  await page.keyboard.press("Control+Home");
  assert.equal(await get(".view-actions .docx-save-indicator").textContent(), "Saved");
  await cell(2,2).hover();
  await page.mouse.down();
  await cell(0,0).hover();
  assert.equal(await cell(0,0).getAttribute("data-omni-border"), "top left");
  assert.equal(await cell(2,2).getAttribute("data-omni-border"), "bottom right");
  assert.equal(await active.evaluate(el => getComputedStyle(el).outlineStyle), "none");
  assert.equal(await get(".omni-selected-header").count(), 6);
  await checkFrame(cell(2,2));
  await page.mouse.up();
  await get(".sheet-row-header").nth(1).hover();
  await page.mouse.down();
  await get(".sheet-row-header").nth(2).hover();
  await page.mouse.up();
  assert.equal((await range()).startRow, 1);
  assert.equal((await range()).endRow, 2);
  assert.equal((await range()).endCol, await page.evaluate(() => view.currentSheet.colCount-1));
  await get(".sheet-col-header").nth(1).click();
  assert.equal((await range()).endRow, await page.evaluate(() => view.currentSheet.rowCount-1));
  await cell(0,0).click();
  await page.keyboard.press("Control+Shift+ArrowDown");
  assert.deepEqual(await range(), {startRow:0,startCol:0,endRow:2,endCol:0});
  await page.keyboard.press("Control+Shift+ArrowUp");
  assert.equal((await range()).endRow, 0);
  await page.evaluate(() => { view.host.settings.sheetKeys = {"Ctrl+Shift+ArrowRight":"Alt+J"}; });
  await page.keyboard.press("Control+Shift+ArrowRight");
  assert.equal((await range()).endCol, 0);
  await page.keyboard.press("Alt+j");
  assert.equal((await range()).endCol, 3);
  await page.evaluate(() => {
    view.currentSheet.cells["5,0"] = {value:0};
    view.currentSheet.cells["6,0"] = {value:false};
    view.currentSheet.cells["4,0"] = {style:{bold:true}};
  });
  await cell(2,0).click();
  await page.keyboard.press("Control+Shift+ArrowDown");
  assert.equal((await range()).endRow, 5);
  await page.keyboard.press("Control+Shift+ArrowDown");
  assert.equal((await range()).endRow, 6);
  await page.keyboard.press("Control+Shift+ArrowDown");
  assert.equal((await range()).endRow, await page.evaluate(() => view.currentSheet.rowCount-1));
  await page.evaluate(() => {
    for (const r of [4,5,6]) delete view.currentSheet.cells[`${r},0`];
    view.onAddressEnter({row:0,col:0});
    view.host.settings.sheetKeys = { F2:"Alt+E", Escape:"Alt+Q" };
  });
  await cell(0,0).click();
  await page.keyboard.press("Alt+e");
  assert.equal(await get(".sheet-cell-editor").isVisible(), true);
  await page.keyboard.press("Alt+q");
  assert.equal(await get(".sheet-cell-editor").isVisible(), false);
  assert.equal(await get(".omni-sheet-more").isVisible(), false);
  await editor.evaluate(el => el.style.width="280px");
  await get(".omni-sheet-more").click();
  assert.ok(await get('.omni-sheet-overflow [title="Beautify"]').isVisible());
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
  assert.equal((await range()).startCol, 0);
  assert.deepEqual(await page.evaluate(() => items.map(i=>i.title).filter(title => /^(Insert|Delete)/.test(title))), ["Insert column to the right", "Delete column"]);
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
  assert.deepEqual(await capsule.evaluate(el => {const c=getComputedStyle(el);return [c.position,el.getBoundingClientRect().bottom<=el.parentElement.querySelector(".omni-embed-stage").getBoundingClientRect().top-2,c.right,c.opacity]}),["absolute",true,"0px","1"]);
  await page.addStyleTag({ content: `.internal-embed button, .omni-embed button[type=button] {
    border: 1px solid gray; box-shadow: 0 0 2px black; background: white;
  }` });
  assert.ok(await capsule.evaluate(el => [el, ...el.querySelectorAll("button")].every(node => {
    const css = getComputedStyle(node);
    return css.boxShadow === "none" && css.borderWidth === "0px" && css.backgroundColor === "rgba(0, 0, 0, 0)";
  })));
  assert.equal(await capsule.locator(".omni-sheet-open").getAttribute("data-icon"), "file-output");
  await get(".omni-sheet-directory").focus();
  await page.waitForFunction(() => getComputedStyle(document.querySelector(".omni-sheet-capsule")).opacity==="1");
  await get(".omni-sheet-directory").click();
  await choose("Tax Table");
  assert.equal(await get(".omni-sheet-directory").textContent(), "Tax Table");
  await get(".omni-embed").hover();
  await get('.omni-sheet-capsule [title="More actions"]').click();
  assert.equal(await page.evaluate(() => items.some(i => /Show row|default app/.test(i.title))), false);
  assert.equal(await capsule.locator(".omni-sheet-file").textContent(), "test.xlsx");
  await checkStyledFrame();
  // Check the virtual grid at a nonzero origin. The logical point under the pointer stays fixed.
  await page.evaluate(() => {
    view.currentSheet.rowCount=500;
    view.currentSheet.colCount=50;
    view.renderGrid();
  });
  await checkStyledFrame();
  await page.evaluate(() => {
    view.grid.expandSelectionTo(499,49);
  });
  assert.equal(await grid.locator(".sheet-table").evaluate(el => getComputedStyle(el,"::after").borderWidth), "2px 0px 0px 2px");
  await page.evaluate(() => {
    view.gridContainerEl.scrollTo(400,800);
  });
  await grid.focus();
  await wheel(-100);
  const offsets = await grid.evaluate(el=>[el.scrollLeft,el.scrollTop]);
  assert.ok(Math.abs(offsets[0]+60/1.1-460)<1);
  assert.ok(Math.abs(offsets[1]+40/1.1-840)<1);
  await page.keyboard.press("Control+Home");
  await page.keyboard.press("Shift+PageDown");
  assert.ok((await range()).endRow>1);
  assert.equal((await range()).startRow,0);
  await page.keyboard.press("PageUp");
  assert.equal((await range()).endRow,0);
  await page.evaluate(async () => { disposeEmbed();await view.onClose(); });
  assert.equal(await get(".omni-sheet-status").count(),0);
  async function reopen(bytes) {
    await page.evaluate(async bytes => {
      document.body.innerHTML = '<div class="view-header"><div class="view-actions"></div></div>';
      await openBook(bytes);
    }, bytes);
  }
  async function roundTrip() {
    await reopen(await page.evaluate(async () => {
      await view.requestSave(); await view.saveChain;
      disposeEmbed(); await view.onClose();
      return Array.from(new Uint8Array(data));
    }));
  }
  for (const ext of ["xlsx", "csv", "tsv"]) {
    const sep = ext === "csv" ? "," : "\t";
    const records = [["Name","Score"],["Blue",10],["Red",2],["Blue",3]];
    if (ext === "xlsx") {
      const xml = records.map(([name,score],i) => `<row r="${i+1}"><c r="A${i+1}" t="str"><v>${name}</v></c><c r="B${i+1}"${i ? "" : ' t="str"'}><v>${score}</v></c>${i ? `<c r="C${i+1}"><f>B${i+1}*2</f><v>${score*2}</v></c>` : ""}</row>`).join("");
      await reopen(Array.from(new Uint8Array(await fixture(xml,""))));
    } else {
      await page.evaluate(async ([ext,text]) => {
        document.body.innerHTML = '<div class="view-header"><div class="view-actions"></div></div>';
        await openBook(text,ext);
      },[ext,records.map(row => row.join(sep)).join("\n")]);
    }
    const titles = await get(".sheet-toolbar > .omni-sheet-group").evaluateAll(groups =>
      groups.flatMap(group => Array.from(group.querySelectorAll(":scope > button, :scope > select, :scope > .omni-color-split > button"),
        control => control.title.split(" (")[0])));
    assert.deepEqual(titles, ["Undo", "Redo", ...(ext === "xlsx" ? [] : ["Save as XLSX"]),
      "Font", "Font size", "Bold", "Italic", "Underline", "Strikethrough",
      "Text color", "Choose Text color", "Fill color", "Choose Fill color", "Borders", "Alignment",
      "Number format", "Currency", "Percent", "Increase decimal places", "Decrease decimal places", "Insert function", "Filter", "Sort", "Beautify"]);
    const format = get(".omni-number-format");
    await cell(1,1).click();
    await cell(2,1).click({modifiers:["Shift"]});
    await get('[title="Percent"]').click();
    assert.equal(await format.textContent(), "Percent");
    assert.equal(await cell(1,1).innerText(), "1000.00%");
    await get('[title="Decrease decimal places"]').click();
    assert.equal(await cell(2,1).innerText(), "200.0%");
    await format.click(); await choose("General");
    assert.equal(await cell(1,1).innerText(), "10");
    assert.equal(await cell(2,1).innerText(), "2");
    assert.equal(await format.textContent(), "General");
    await page.evaluate(() => view.onUndo());
    assert.equal(await format.textContent(), "Percent");
    await page.evaluate(() => view.onRedo());
    await cell(1,1).click();
    await format.click(); await choose("Number");
    assert.equal(await cell(1,1).innerText(), "10.00");
    await cell(2,1).click();
    assert.equal(await format.textContent(), "General");
    await cell(1,1).click();
    await format.click(); await choose("Text");
    assert.ok(await get('[title="Increase decimal places"]').isDisabled());
    if (ext === "xlsx") {
      await get('[title="Percent"]').click();
      await roundTrip();
      await cell(1,1).click();
      assert.equal(await format.textContent(), "Percent");
    }
    await format.click(); await choose("General");
    if (ext === "xlsx") {
      await roundTrip();
      await cell(1,1).click();
      assert.equal(await format.textContent(), "General");
    } else {
      const raw = await page.evaluate(async () => { await view.requestSave(); await view.saveChain; return data; });
      assert.equal(raw, records.map(row => row.join(sep)).join("\n"));
    }
    assert.equal(await page.evaluate(() => view.currentSheet.cells["1,1"].value),10);
    if (ext !== "csv") await page.evaluate(() => { view.currentSheet.rowCount = 600; view.renderGrid(); });
    const sizes = await page.evaluate(() => {
      const grid = view.gridContainerEl;
      const measure = () => {
        const corner = grid.querySelector('.sheet-corner-header');
        const canvas = grid.querySelector('.sheet-virtual-canvas');
        return [corner.offsetWidth, corner.offsetHeight, grid.querySelector('.sheet-row-header').offsetWidth,
          grid.querySelector('.sheet-col-header').offsetHeight, grid.querySelector('td').offsetWidth,
          grid.querySelector('table').offsetWidth, canvas?.offsetWidth, canvas?.offsetHeight];
      };
      const before = measure();
      Object.assign(view.host.settings.appearance, {rowHeaderWidth: 52, columnHeaderHeight: 32});
      view.applyHostAppearance();
      const after = measure();
      Object.assign(view.host.settings.appearance, {rowHeaderWidth: 36, columnHeaderHeight: 24});
      view.applyHostAppearance();
      return [before, after, measure()];
    });
    const [before, after, restored] = sizes;
    assert.deepEqual(before.slice(0,4), [36,24,36,24]);
    assert.deepEqual(after.slice(0,6), [52,32,52,32,before[4],before[5]+16]);
    if (before[6]) assert.deepEqual(after.slice(6), [before[6]+16,before[7]+8]);
    assert.deepEqual(restored,before);
    const rightClick = async el => {
      await el.click({button:"right"});
      return page.evaluate(() => items.map(i => i.title));
    };
    await cell(2,1).click();
    await cell(1,0).click({modifiers:["Shift"]});
    const selected = await range();
    const block = await rightClick(cell(1,1));
    assert.deepEqual(await range(), selected);
    assert.ok(block.includes("Copy") && block.includes("Paste") && block.includes("Clear cells"));
    assert.ok(!block.includes("Delete row") && !block.includes("Delete column"));
    const rows = get(".sheet-editor-root .sheet-row-header");
    const rowMenu = await rightClick(rows.nth(1));
    assert.ok(rowMenu.includes("Insert row below") && rowMenu.includes("Delete row") && !rowMenu.includes("Delete column"));
    assert.equal((await range()).startRow, 1);
    await rows.nth(2).click();
    await rows.nth(1).click({modifiers:["Shift"]});
    const wholeRows = await range();
    assert.ok(!(await rightClick(rows.nth(2))).includes("Delete row"));
    assert.deepEqual(await range(),wholeRows);
    const columnMenu = await rightClick(get(".sheet-editor-root .sheet-col-header").nth(1));
    assert.ok(columnMenu.includes("Column width") && !columnMenu.includes("Delete row"));
    assert.equal((await range()).startCol,1);
    const single = await rightClick(cell(2,0));
    assert.ok(single.includes("Edit cell") && single.includes("Insert function") && single.includes("Ascending"));
    await choose("Edit cell");
    await cell(2,0).locator("input").press("Escape");
    await rightClick(cell(2,1));
    await choose("Filter");
    assert.equal(await page.evaluate(() => view.grid.activeCell.col),1);
    await cell(0,0).locator("button").click();
    const panel = get(".omni-filter-panel");
    const box = await panel.boundingBox(), header = await cell(0,0).boundingBox();
    assert.ok(box.x >= header.x + header.width);
    const boxes = await panel.locator('input[type=checkbox]').evaluateAll(items => items.map(i => i.getBoundingClientRect().left));
    assert.equal(new Set(boxes).size,1);
    assert.equal(await panel.locator('.omni-clear-filter,.omni-reset-filter').count(),0);
    await panel.locator('.omni-filter-values input').first().uncheck();
    await panel.locator('.mod-cta').click();
    assert.equal(await cell(1,0).count(),0);
    assert.equal(await cell(2,0).innerText(),"Red");
    await cell(0,0).locator("button").click();
    await panel.locator('.omni-clear-filter').click();
    await cell(0,0).locator("button").click();
    await panel.locator("input[type=search]").fill("blu");
    await panel.locator(".mod-cta").click();
    assert.equal(await cell(2,0).count(),0);
    assert.equal(await cell(3,1).innerText(),"3");
    await cell(1,1).click();
    await page.keyboard.press("ArrowDown");
    assert.equal(await page.evaluate(() => view.grid.activeCell.row),3);
    await cell(3,1).dblclick();
    assert.equal(await get(".sheet-cell-editor").inputValue(),"3");
    await page.keyboard.press("Escape");
    await cell(0,1).locator("button").click();
    await panel.locator("select").selectOption("gt");
    await panel.locator("input[type=search]").fill("4");
    await panel.locator(".mod-cta").click();
    assert.equal(await cell(3,1).count(),0);
    assert.equal(await page.evaluate(() => !!view.dirty),false);
    await page.evaluate(() => view.onCellEditFinished(1,1,"1"));
    assert.equal(await cell(1,1).count(),0);
    await page.evaluate(() => view.onUndo());
    assert.equal(await cell(1,1).innerText(),"10");
    await cell(0,1).locator("button").click();
    await panel.locator(".omni-clear-filter").click();
    await cell(1,1).click();
    await cell(3,1).click({modifiers:["Shift"]});
    await page.keyboard.press("Delete");
    assert.equal(await page.evaluate(() => view.currentSheet.cells["2,1"].value),2);
    assert.equal(await cell(3,1).innerText(),"");
    await page.evaluate(() => view.onUndo());
    await cell(0,1).locator("button").click();
    await panel.locator('[title="Ascending"]').click();
    assert.equal(await cell(1,0).count(),0);
    await page.evaluate(() => view.onUndo());
    await get(".sheet-grid-container").focus();
    await page.keyboard.press("Control+Shift+L");
    assert.equal(await cell(2,0).innerText(),"Red");
    await rightClick(rows.nth(1));
    await choose("Row height");
    await get('dialog input[type=number]').fill("39");
    await get('dialog input[type=number]').press("Enter");
    assert.equal(await page.evaluate(() => view.currentSheet.rowHeights[1]),39);
    await rightClick(rows.nth(1));
    await choose("Undo");
    assert.notEqual(await page.evaluate(() => view.currentSheet.rowHeights[1]),39);
    await cell(1,1).click();
    await rightClick(cell(1,1));
    await choose("Ascending");
    assert.equal(await cell(1,0).innerText(),"Red");
    assert.equal(await cell(3,1).innerText(),"10");
    await page.evaluate(() => view.onUndo());
    assert.equal(await cell(1,1).innerText(),"10");
    await cell(0,0).click();
    await get('[title="Sort"]').click(); await choose("Custom sort");
    await get(".omni-sort-dialog > button").click();
    await get(".omni-sort-dialog .mod-cta").click();
    assert.equal(await cell(1,1).innerText(),"3");
    assert.equal(await cell(2,1).innerText(),"10");
    if (ext === "xlsx") {
      await roundTrip();
      assert.equal(await cell(1,2).innerText(),"6");
      assert.equal(await page.evaluate(() => view.currentSheet.cells["1,2"].formula),"=B2*2");
    } else {
      const saved = await page.evaluate(async () => { await view.requestSave(); await view.saveChain; return data; });
      assert.deepEqual(saved.trim().split(/\r?\n/).slice(1), ["Blue"+sep+"3","Blue"+sep+"10","Red"+sep+"2"]);
    }
    await cell(0,0).click();
    await get(".omni-filter-toggle").click();
    await page.evaluate(() => {
      view.onCellEditFinished(4,0,"Green");
      view.onCellEditFinished(4,1,"1");
      view.onCellEditFinished(5,0,"Yellow");
      view.onCellEditFinished(5,1,"20");
      view.onCellEditFinished(7,0,"Separate");
    });
    await cell(0,0).locator("button").click();
    const choices = await panel.locator(".omni-filter-values").innerText();
    assert.match(choices,/Green/);
    assert.match(choices,/Yellow/);
    assert.doesNotMatch(choices,/Separate/);
    await panel.locator('[title="Ascending"]').click();
    assert.equal(await cell(3,0).innerText(),"Green");
    await cell(0,1).click();
    await get('[title="Sort"]').click(); await choose("Descending");
    assert.equal(await cell(1,0).innerText(),"Yellow");
    assert.equal(await cell(5,0).innerText(),"Green");
    await cell(0,1).locator("button").click();
    await panel.locator("select").selectOption("gt");
    await panel.locator("input[type=search]").fill("4");
    await panel.locator(".mod-cta").click();
    await page.evaluate(() => view.onCellEditFinished(7,0,""));
    await page.evaluate(() => view.onCellEditFinished(6,1,"2"));
    assert.equal(await cell(6,1).count(),0);
    await page.evaluate(() => view.onUndo());
    assert.equal(await cell(6,1).count(),1);
    const nextCol = ext === "xlsx" ? 3 : 2;
    await page.evaluate(c => view.onCellEditFinished(0,c,"Extra"),nextCol);
    assert.equal(await cell(0,nextCol).locator("button").count(),1);
    await page.evaluate(async () => { disposeEmbed(); await view.onClose(); });
  }
  await page.evaluate(async () => {
    document.body.innerHTML = '<div class="view-header"><div class="view-actions"></div></div>';
    await openBook("1,Score\n1,2\n1,10\n1,3", "csv");
  });
  await cell(1,1).click();
  await get(".omni-filter-toggle").click();
  await get('[title="Sort"]').click(); await choose("Descending");
  assert.equal(await cell(1,1).innerText(),"10");
  await cell(0,0).locator("button").click();
  const single = get('.omni-filter-panel');
  assert.ok((await single.locator('.omni-filter-values').boundingBox()).height < 40);
  assert.equal(await single.locator('.omni-filter-values label').count(),1);
  await single.locator('.omni-filter-values input').uncheck();
  assert.match(await single.locator('.omni-filter-title').innerText(),/0 \/ 3/);
  await single.locator('.mod-cta').click();
  assert.equal(await cell(1,0).count(),0);
  await cell(0,0).locator("button").click();
  await single.locator('.omni-clear-filter').click();
  assert.equal(await cell(1,1).innerText(),"10");
  await cell(0,0).locator("button").click();
  await single.locator('[title="Ascending"]').click();
  assert.match(await page.evaluate(() => messages.at(-1)),/Already in order/);
  await page.evaluate(async () => { disposeEmbed(); await view.onClose(); });
  const cellColors = key => page.evaluate(key => {
    const style = view.currentSheet.cells[key]?.style;
    return [style?.color?.toUpperCase(), style?.background?.toUpperCase()];
  }, key);
  async function checkBeauty() {
    await cell(0,0).click();
    await cell(1,1).click({ modifiers: ["Shift"] });
    const snapshot = () => page.evaluate(() => {
      const { cells, colWidths, rowHeights } = view.currentSheet;
      return [cells["0,0"], cells["1,1"], cells["0,2"], colWidths[0], rowHeights[0]];
    });
    const before = await snapshot();
    await get(".omni-beautify").click();
    const panel = get(".omni-beauty");
    const root = get(".sheet-editor-root");
    for (const width of [980, 480]) {
      await root.evaluate((el, width) => {
        el.style.width = `${width}px`;
        el.style.height = "440px";
        el.style.padding = "8px 12px";
        el.style.boxSizing = "border-box";
      }, width);
      const [bar, formula, viewport, dock, tabs] = await Promise.all(
        [".sheet-toolbar", ".sheet-formula-bar", ".sheet-grid-container", ".omni-beauty", ".sheet-tab-bar"]
          .map(sel => root.locator(sel).boundingBox()));
      assert.equal(bar.width, width - 24);
      assert.equal(formula.width, bar.width);
      assert.equal(tabs.width, bar.width);
      assert.ok(viewport.height > 0 && dock.height > 0);
      assert.ok(dock.y >= formula.y + formula.height);
      assert.ok(Math.abs(dock.y + dock.height - tabs.y) < 1);
      if (width === 980) {
        assert.ok(Math.abs(viewport.x + viewport.width - dock.x) < 1);
        assert.equal(viewport.y, dock.y);
      } else {
        assert.equal(dock.width, tabs.width);
        assert.ok(Math.abs(viewport.y + viewport.height - dock.y) < 1);
      }
      const add = panel.locator(".omni-beauty-custom");
      await add.click();
      const palette = panel.locator(".omni-palette:popover-open");
      const pos = await palette.boundingBox();
      assert.ok(pos.x >= 0 && pos.y >= 0 && pos.x + pos.width <= page.viewportSize().width);
      assert.equal(await palette.locator(".omni-swatches button").count(), 70);
      await page.keyboard.press("Escape");
      assert.equal(await palette.count(), 0);
      assert.ok(await panel.isVisible());
      const grip = panel.getByRole("separator");
      const bounds = await grip.boundingBox();
      const x = bounds.x + bounds.width / 2, y = bounds.y + bounds.height / 2;
      const wide = width === 980, dimension = wide ? "width" : "height";
      await page.mouse.move(x,y);
      await page.mouse.down();
      await page.mouse.move(x - (wide ? 48 : 0), y - (wide ? 0 : 48), { steps: 4 });
      await page.mouse.up();
      assert.ok(Math.abs((await panel.boundingBox())[dimension] - dock[dimension] - 48) < 1);
      await grip.press(wide ? "ArrowRight" : "ArrowDown");
      assert.ok(Math.abs((await panel.boundingBox())[dimension] - dock[dimension] - 32) < 1);
      await grip.dblclick();
      assert.ok(Math.abs((await panel.boundingBox())[dimension] - dock[dimension]) < 1);
      const close = panel.locator('[title="Close"]');
      const initial = await close.boundingBox();
      await panel.locator(".omni-beauty-gallery button").last().scrollIntoViewIfNeeded();
      assert.deepEqual(await close.boundingBox(), initial);
    }
    await root.evaluate(el => { el.style.height = el.style.width = el.style.padding = el.style.boxSizing = ""; });
    const tiles = panel.locator(".omni-beauty-gallery button");
    assert.equal(await tiles.count(), 10);
    await panel.locator("input[type=checkbox]").click();
    assert.equal(await cell(1,1).evaluate(el => getComputedStyle(el).borderRightColor), "rgba(0, 0, 0, 0)");
    await panel.locator("input[type=checkbox]").click();
    await panel.locator("select").selectOption("grid");
    assert.equal(await tiles.count(), 3);
    const add = panel.locator(".omni-beauty-custom"), menu = panel.locator(".omni-palette:popover-open");
    await add.click();
    await menu.locator('[title="#00B050"]').click();
    await add.click();
    assert.equal(await menu.locator('[aria-pressed=true]').getAttribute("title"), "#00B050");
    await menu.locator('[title="Custom color"]').click();
    assert.equal(await get('.omni-custom-color input[type=text]').inputValue(), "00B050");
    await get('.omni-custom-color button:not(.mod-cta)').click();
    await add.click();
    assert.equal(await menu.locator('[aria-pressed=true]').getAttribute("title"), "#00B050");
    await menu.locator('[title="Automatic"]').click();
    assert.equal(await panel.locator('.omni-beauty-colors > button[aria-pressed=true]').getAttribute("title"), "#4778B2");
    assert.deepEqual(await snapshot(), before);
    await panel.locator(".omni-beauty-colors button").nth(2).click();
    await tiles.nth(1).click();
    const after = await snapshot();
    assert.equal(after[0].style.background, "#C0504D");
    assert.equal(after[0].value, before[0].value);
    assert.equal(after[1].style.background, "#FFFFFF");
    assert.deepEqual(after[2], before[2]);
    await panel.locator('[title="Compact"]').click();
    assert.deepEqual((await snapshot()).slice(3), [76,21]);
    await panel.locator('[title="Close"]').click();
    await page.evaluate(() => { view.onUndo(); view.onUndo(); });
    assert.deepEqual(JSON.parse(JSON.stringify(await snapshot())), JSON.parse(JSON.stringify(before)));
  }
  async function checkColors() {
    const text = get('.omni-color-split').first(), fill = get('.omni-color-split').last();
    const arrow = split => split.locator(':scope > button').last();
    const menu = get('.omni-palette:popover-open');
    for (const split of [text, fill]) {
      await split.hover();
      assert.ok(await split.evaluate(el => {
        const normal = getComputedStyle(el.closest('.omni-sheet-group').querySelector('button')).color;
        return [el, ...el.querySelectorAll(':scope > button')].every(node => {
          const style = getComputedStyle(node);
          return style.boxShadow === 'none' && style.borderWidth === '0px' &&
            (node === el || (style.color === normal && getComputedStyle(node, '::before').content === 'none'));
        });
      }));
      assert.deepEqual(await split.evaluate(el => {
        const [main, arrow] = el.querySelectorAll(':scope > button');
        const stripe = getComputedStyle(main, '::after');
        if (getComputedStyle(main).borderTopLeftRadius !== '6px' || getComputedStyle(arrow).borderTopRightRadius !== '6px') return [];
        if (parseFloat(getComputedStyle(el.parentElement).columnGap) < 4) return [];
        return [main.offsetWidth, arrow.offsetWidth, main.offsetHeight, stripe.width, stripe.height,
          arrow.querySelector('svg').getBoundingClientRect().width];
      }), [27, 13, 26, '18px', '2px', 8]);
    }
    await cell(0,1).click();
    await cell(0,0).click({modifiers:['Shift']});
    await fill.locator(':scope > button').first().click();
    await text.locator(':scope > button').first().click();
    assert.deepEqual(await cellColors('0,1'), ['#B1282D', '#218542']);
    await arrow(fill).click();
    assert.equal(await menu.locator('.omni-swatches button').count(), 70);
    await arrow(fill).click();
    assert.equal(await menu.count(), 0);
    await arrow(fill).click();
    await menu.locator('[title="#00B050"]').click();
    await arrow(text).click();
    await menu.locator('[title="Custom color"]').click();
    const dialog = get('.omni-custom-color'), hex = dialog.locator('input[type=text]');
    const before = await cellColors('0,0');
    await dialog.locator('.omni-hue').click();
    await dialog.locator('.omni-lightness').click();
    const [r,g,b] = await dialog.locator('input[type=number]').evaluateAll(inputs => inputs.map(el => el.valueAsNumber));
    assert.ok(r < 70 && g > 180 && b > 180);
    await dialog.locator('button:not(.mod-cta)').click();
    assert.deepEqual(await cellColors('0,0'), before);
    await arrow(text).click();
    await menu.locator('[title="Custom color"]').click();
    await hex.fill('bad');
    assert.ok(await dialog.locator('.mod-cta').isDisabled());
    await hex.fill('#0C1B25');
    assert.deepEqual(await dialog.locator('input[type=number]').evaluateAll(inputs => inputs.map(el => el.value)), ['12','27','37']);
    await dialog.locator('select').selectOption('HSL');
    assert.equal(await hex.inputValue(), '0C1B25');
    await dialog.locator('.mod-cta').click();
    for (const key of ['0,0','0,1']) assert.deepEqual(await cellColors(key), ['#0C1B25','#00B050']);
    await cell(0,1).click();
    await arrow(fill).click();
    await menu.locator('[title="No fill"]').click();
    assert.equal((await cellColors('0,1'))[1], undefined);
    await page.evaluate(() => { window.EyeDropper = class { async open(){return {sRGBHex:'#abcdef'}} }; });
    await arrow(text).click();
    await menu.locator('[title="Eyedropper"]').click();
    assert.deepEqual(await cellColors('0,1'), ['#ABCDEF',undefined]);
    await cell(0,0).click();
    await text.locator(':scope > button').first().click();
    assert.deepEqual(await cellColors('0,0'), ['#ABCDEF','#00B050']);
  }
  async function border(name) {
    const button = get('.sheet-toolbar [title="Borders"]');
    assert.equal(await button.locator('svg path').count(), 1);
    await button.click();
    assert.deepEqual(await page.evaluate(() => items.map(i => i.title)),
      ["No borders", "All borders", "Outside borders", "Thick box border", "Entire table borders"]);
    await choose(name);
  }
  const edges = key => page.evaluate(key => {
    const style = view.currentSheet.cells[key]?.style;
    return ["Top", "Right", "Bottom", "Left"].map(side => parseInt(style?.["border" + side]) || 0);
  }, key);
  await reopen(Array.from(new Uint8Array(await fixture(plain))));
  await checkBeauty();
  await cell(0,0).click();
  await get(".omni-beautify").click();
  await get(".omni-beauty-custom").click();
  await get('.omni-palette:popover-open [title="Custom color"]').click();
  await get('.omni-custom-color input[type=text]').fill("#225588");
  await get('.omni-custom-color .mod-cta').click();
  await get(".omni-beauty-gallery button").first().click();
  await roundTrip();
  assert.equal(await page.evaluate(() => view.currentSheet.cells["0,2"].style.background), "#225588");
  assert.equal(await page.evaluate(() => view.currentSheet.cells["2,0"].value), 3);
  await page.evaluate(async () => { disposeEmbed(); await view.onClose(); });
  await reopen(Array.from(new Uint8Array(await fixture(plain))));
  await checkColors();
  await cell(2,2).click();
  await cell(0,0).click({modifiers:["Shift"]});
  await border("All borders");
  assert.deepEqual(await edges("1,1"), [1,1,1,1]);
  assert.equal(await cell(1,1).evaluate(el => getComputedStyle(el).borderRightColor), "rgb(0, 0, 0)");
  await border("Outside borders");
  assert.deepEqual(await edges("1,1"), [0,0,0,0]);
  assert.deepEqual(await edges("0,1"), [1,0,0,0]);
  await border("Thick box border");
  assert.deepEqual(await edges("2,2"), [0,3,3,0]);
  await page.evaluate(() => view.onUndo());
  assert.deepEqual(await edges("2,2"), [0,1,1,0]);
  await page.evaluate(() => view.onRedo());
  await roundTrip();
  assert.deepEqual(await cellColors("0,0"), ["#ABCDEF","#00B050"]);
  assert.deepEqual(await edges("2,2"), [0,3,3,0]);
  await page.evaluate(() => { view.currentSheet.rowCount = 500; view.renderGrid(); });
  await border("Entire table borders");
  assert.deepEqual(await cell(1,1).evaluate(el => {
    const css = getComputedStyle(el);
    return [css.borderTopWidth, css.borderRightWidth, css.borderBottomWidth, css.borderLeftWidth];
  }), ["0px", "1px", "1px", "0px"]);
  assert.deepEqual(await edges("2,3"), [1,1,1,1]);
  assert.deepEqual(await edges("3,3"), [0,0,0,0]);
  await cell(1,1).click();
  await border("No borders");
  assert.deepEqual(await edges("1,0"), [1,0,1,1]);
  await cell(0,0).click();
  await cell(2,3).click({modifiers:["Shift"]});
  await border("No borders");
  await roundTrip();
  assert.deepEqual(await edges("0,0"), [0,0,0,0]);
  assert.deepEqual(await edges("2,2"), [0,0,0,0]);
  await page.evaluate(async () => { disposeEmbed(); await view.onClose(); });
  for (const extension of ["csv", "tsv"]) {
    const sep = extension === "csv" ? "," : "\t";
    const original = ["2", "3", "=9+9"].join(sep);
    await page.evaluate(async ([text, ext]) => {
      document.body.innerHTML = '<div class="view-header"><div class="view-actions"></div></div>';
      view.host.settings.sheetKeys = {};
      await openBook(text, ext);
    }, [original, extension]);
    assert.equal(await get('[title="Save as XLSX"]').count(), 1);
    const input = get(".sheet-formula-input"), inline = get(".sheet-cell-editor");
    await checkFunctions();
    await checkSheetGestures(page, cell, input, inline);
    await cell(0, 3).click();
    await page.keyboard.type("=sum");
    await inline.press("Enter");
    await cell(0, 0).click();
    await inline.press("F4");
    assert.equal(await inline.inputValue(), "=SUM($A$1)");
    await inline.press("Enter");
    assert.equal(await page.evaluate(() => view.currentSheet.cells['0,3'].value), 2);
    await page.evaluate(() => view.requestSave());
    assert.equal(await page.evaluate(() => data), original);
    await get('dialog button').first().click();
    await grid.focus();
    await page.keyboard.press('Control+s');
    await get('dialog button').nth(1).click();
    await page.evaluate(() => view.saveChain);
    assert.equal(await page.evaluate(() => data), original + sep + "2");
    assert.equal(await wheel(-100), true);
    assert.equal(await scale.textContent(), "110%");
    await checkBeauty();
    await checkColors();
    await border("Entire table borders");
    assert.deepEqual(await edges("0,3"), [1,1,1,1]);
    await get('[title="Save as XLSX"]').click();
    await page.waitForFunction(() => window.opened === "test.xlsx");
    assert.equal(await page.evaluate(() => data), original + sep + "2");
    await page.evaluate(async () => {
      disposeEmbed(); await view.onClose();
      window.opened = undefined;
      document.body.innerHTML = '<div class="view-header"><div class="view-actions"></div></div>';
      await openBook(copies.at(-1));
    });
    assert.deepEqual(await edges("0,3"), [1,1,1,1]);
    assert.deepEqual(await cellColors("0,0"), ["#ABCDEF","#00B050"]);
    assert.deepEqual(await page.evaluate(() => [view.readOnly,view.currentSheet.cells["0,3"].formula,view.currentSheet.cells["0,3"].value]), [false,"=SUM($A$1)",2]);
    await page.evaluate(async () => { disposeEmbed(); await view.onClose(); });
  }
  assert.deepEqual(errors, []);
} finally {
  await browser.close();
}
});

async function checkPreviews(page, workbook) {
  const stage = page.locator(".omni-embed-stage");
  const table = stage.locator("table");
  const fold = page.locator(".omni-sheet-fold");
  const capsule = page.locator(".omni-sheet-capsule");
  await page.evaluate(bytes => preview("live-note", "xlsx", "400px", "", bytes), workbook);
  await page.locator(".internal-embed").evaluate(el => { el.focus(); el.click(); });
  assert.equal(await page.evaluate(() => widgetClicks), 0);
  await capsule.locator(".omni-sheet-edit").click();
  assert.deepEqual(await page.evaluate(() => {
    const {doc,selection:{main}}=noteEditor.state;
    return [noteEditor.hasFocus, doc.sliceString(main.from,main.to), main.to===doc.length-2, widgetClicks];
  }), [true, "游戏类型与游戏积木.xlsx#游戏类型建模", true, 0]);
  await page.evaluate(() => closePreview());
  for (const [container, extension] of [["markdown-preview-view", "csv"], ["cm-embed-block", "tsv"]]) {
    await page.evaluate(args => preview(...args), [container, extension, "50%", ""]);
    assert.deepEqual(await stage.evaluate(el => {
      const table = el.querySelector("table"), box = table.parentElement;
      const scale = el.clientWidth / table.offsetWidth;
      return [scale > 0.7 && scale < 1, el.clientWidth === box.offsetWidth,
        box.offsetHeight === Math.ceil(table.offsetHeight * scale), el.scrollWidth === el.clientWidth,
        el.offsetHeight, getComputedStyle(el).overflowY];
    }), [true, true, true, true, 420, "hidden"]);
    await checkCardModes(page, false);
    const rect = await stage.boundingBox();
    const bar = await capsule.boundingBox();
    const host = await page.locator(".internal-embed").boundingBox();
    const preceding = await page.locator(".preceding-text").boundingBox();
    assert.ok(bar.y >= host.y && bar.y + bar.height <= rect.y - 2);
    assert.equal(rect.y - host.y, 28);
    const live = container === "cm-embed-block";
    assert.deepEqual(await capsule.locator("button").evaluateAll(nodes => nodes.map(n => n.dataset.icon)),
      ["file-output", "external-link", ...(live ? ["lucide-code-2"] : []), "more-horizontal"]);
    if (live) {
      assert.equal(await page.locator(".edit-block-button").isVisible(), false);
      assert.equal(await capsule.locator(".omni-sheet-edit").isVisible(), true);
    }
    await page.mouse.move(bar.x + 20, rect.y + 10);
    await page.mouse.move(bar.x + 20, rect.y - 2);
    await page.waitForTimeout(250);
    assert.equal(await capsule.evaluate(el => getComputedStyle(el).opacity), "1");
    const visible = await capsule.boundingBox();
    assert.ok(visible.y >= preceding.y + preceding.height, "toolbar must clear preceding text");
    assert.deepEqual(await stage.boundingBox(), rect, "hover must not shift the sheet");
    assert.ok(await capsule.evaluate(el => {
      const box = el.getBoundingClientRect();
      return el.contains(document.elementFromPoint(box.left + box.width / 2, box.top + 2));
    }), "the top edge of the toolbar must be clickable inside a clipped block");
    await capsule.locator('[title="More actions"]').click();
    const toggleBars = () => page.evaluate(() => {
      const option = items.find(i => i.title === "Show header and footer on hover");
      option.click(); menu.hide(); return option.checked;
    });
    assert.equal(await toggleBars(), false);
    await page.mouse.move(1000, 600);
    await page.waitForFunction(() => [...document.querySelectorAll(".omni-sheet-capsule,.omni-sheet-fold")].every(el => getComputedStyle(el).opacity === "0"));
    assert.deepEqual(await stage.boundingBox(), rect);
    await stage.hover();
    await page.waitForFunction(() => [...document.querySelectorAll(".omni-sheet-capsule,.omni-sheet-fold")].every(el => getComputedStyle(el).opacity === "1"));
    await capsule.locator('[title="More actions"]').click();
    assert.equal(await toggleBars(), true);
    await page.evaluate(() => items.find(i => i.title === "Original size").click());
    await page.waitForFunction(() => document.querySelector("table").style.transform === "scale(1)");
    await page.evaluate(() => items.find(i => i.title === "Fit to width").click());
    await page.locator(`.${container}`).evaluate(el => el.style.width = "500px");
    await page.waitForFunction(() => document.querySelector("table").style.transform === "scale(0.7)");
    assert.ok(await stage.evaluate(el => el.scrollWidth > el.clientWidth && getComputedStyle(el).overflowX === "auto"));
    assert.deepEqual(await fold.locator("span").allTextContents(), ["", "Show all", "40 rows"]);
    await fold.click();
    assert.equal(await fold.getAttribute("aria-expanded"), "true");
    assert.ok(await stage.evaluate(el => el.scrollHeight === el.clientHeight));
    await fold.click();
    const cell = table.locator("td").first();
    await cell.click();
    const pos = await cell.boundingBox();
    await page.mouse.move(pos.x + 3, pos.y + 6);
    await page.mouse.down();
    await page.mouse.move(pos.x + 34, pos.y + 6, { steps: 6 });
    await page.mouse.up();
    assert.ok(await page.evaluate(() => getSelection().toString().length));
    assert.deepEqual(await page.evaluate(() => destinations), []);
    await cell.dblclick();
    const open = capsule.locator(".omni-sheet-open");
    await open.click({ modifiers: ["Control"] });
    await page.evaluate(() => previewSettings.openMode = "current");
    await open.click();
    await cell.dblclick();
    await open.click({ button: "middle" });
    await open.click({ modifiers: ["Control", "Alt"] });
    assert.deepEqual(await page.evaluate(() => destinations), [
      ["tab", "sheet"], ["split", "vertical", "sheet"], ["tab", "sheet"], [false, "sheet"], ["tab", "sheet"], ["split", "vertical", "sheet"],
    ]);
    await page.evaluate(() => { previewSettings.openMode = "tab"; closePreview(); });
    await page.evaluate(args => preview(...args), [container, extension, "480px", "240px"]);
    assert.deepEqual(await stage.evaluate(el => [el.offsetWidth, el.offsetHeight, getComputedStyle(el).overflowY]), [480,240,"auto"]);
    assert.equal(await fold.isVisible(), false);
    await checkCardModes(page, true);
    await page.evaluate(() => closePreview());
    const sep = extension === "csv" ? "," : "\t";
    const sparse = [" , , , ", ",Name,,Score,", ", , , ,", ",Alice,,0,", ",,,,"].join("\n").replaceAll(",", sep);
    await page.evaluate(args => preview(...args), [container, extension, "", "", sparse]);
    assert.deepEqual(await table.locator("td").evaluateAll(cells => cells.map(cell =>
      [cell.dataset.row, cell.dataset.col, cell.textContent])), [
      ["1","1","Name"], ["1","3","Score"], ["3","1","Alice"], ["3","3","0"],
    ]);
    assert.deepEqual(await table.evaluate(el => {
      const frame = getComputedStyle(el.closest(".omni-embed-stage"));
      const first = getComputedStyle(el.rows[0].cells[0]), last = getComputedStyle(el.rows[1].cells[1]);
      return [frame.borderWidth, getComputedStyle(el).borderCollapse, first.borderWidth, last.borderWidth,
        el.rows[0].cells[0].getBoundingClientRect().left === el.rows[1].cells[0].getBoundingClientRect().left];
    }), ["1px", "separate", "0px 1px 1px 0px", "0px", true]);
    assert.ok(await stage.evaluate(el => el.scrollWidth === el.clientWidth &&
      Math.abs(el.clientWidth - el.querySelector("table").offsetWidth) <= 1));
    await page.evaluate(() => closePreview());
  }
}

async function checkDocumentCards(page) {
  for (const kind of ["pdf", "pptx"]) {
    await page.evaluate(kind => documentPreview(kind), kind);
    const card = page.locator('.omni-embed[data-omni-state="ready"]');
    await card.waitFor();
    assert.deepEqual(await card.locator(".omni-sheet-capsule button").evaluateAll(buttons => buttons.map(b => b.dataset.icon)),
      ["file-output", "external-link", "lucide-code-2", "more-horizontal"]);
    const stage = card.locator(".omni-embed-stage");
    const content = card.locator(kind === "pdf" ? ".omni-pdf-canvas" : ".office-pptx-slide");
    await content.click({position:{x:30,y:30}});
    assert.deepEqual(await page.evaluate(() => opens), []);
    await content.dblclick({position:{x:30,y:30}});
    assert.deepEqual(await page.evaluate(() => opens), ["tab"]);
    if (kind === "pdf") {
      assert.ok(await stage.evaluate(el => el.scrollHeight > el.clientHeight && el.clientHeight <= 420));
      const checkNextLine = async () => assert.ok(await card.evaluate(el => {
        const line = el.parentElement.nextElementSibling;
        return Math.abs(line.getBoundingClientRect().top - el.getBoundingClientRect().bottom) < 1;
      }), "the next editable line must start at the card bottom");
      await checkNextLine();
      await checkCardModes(page, true);
      await checkNextLine();
    } else {
      for (const width of [744, 810, 735]) {
        const positions = await page.evaluate(async width => {
          document.querySelector(".markdown-source-view").style.width = width + "px";
          const frames = [];
          for (let i = 0; i < 12; i++) {
            await new Promise(requestAnimationFrame);
            frames.push(document.querySelector(".after-card").offsetTop);
          }
          return frames.slice(2);
        }, width);
        assert.equal(new Set(positions).size, 1);
        assert.ok(await content.evaluate(el => Math.abs(el.getBoundingClientRect().width - el.parentElement.clientWidth) < 1));
      }
    }
    await card.locator('[title="More actions"]').click();
    await page.evaluate(() => items.find(i => i.title === "Show source path").click());
    assert.equal(await card.locator(".omni-sheet-source").textContent(), `demo.${kind}`);
    await page.evaluate(() => closeDocument());
  }
}

async function checkCardModes(page, initialScroll) {
  const stage = page.locator(".omni-embed-stage");
  const fold = page.locator(".omni-sheet-fold");
  const height = await stage.evaluate(el => el.offsetHeight);
  for (const [step, scrolling] of [initialScroll, !initialScroll, initialScroll].entries()) {
    await page.waitForFunction(value => {
      const el = document.querySelector(".omni-embed-stage");
      return getComputedStyle(el).overflowY === (value ? "auto" : "hidden") &&
        document.querySelector(".omni-sheet-fold").hidden === value && el.scrollHeight > el.clientHeight;
    }, scrolling);
    assert.equal(await stage.evaluate(el => el.offsetHeight), height);
    if (!scrolling) {
      await fold.click();
      assert.ok(await stage.evaluate(el => el.scrollHeight === el.clientHeight));
      await fold.click();
    } else {
      await stage.evaluate(el => { el.scrollTop = 100; });
      assert.ok(await stage.evaluate(el => el.scrollTop > 0));
    }
    await page.locator('.omni-sheet-capsule [title="More actions"]').click();
    const last = step === 2;
    assert.equal(await page.evaluate(last => {
      const option = items.find(i => i.title === "Scroll vertically inside card");
      if (!last) option.click();
      menu.hide();
      return option.checked;
    }, last), scrolling);
  }
  await stage.evaluate(el => { el.scrollTop = 0; });
}
