import { stub } from "./editor-stub.mjs";
import assert from "node:assert/strict";
import { existsSync } from "node:fs";
import test from "node:test";
import { build } from "esbuild";
import { chromium } from "playwright-core";

test("document tabs keep engine tools live across toolbar overflow and footer navigation", async t => {
  const executablePath = [process.env.CHROME_PATH, "C:/Program Files/Google/Chrome/Application/chrome.exe",
    "C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe", "/usr/bin/chromium", "/usr/bin/google-chrome"].find(x => x && existsSync(x));
  if (!executablePath) return t.skip("Chromium not installed");
  const source = await build({ stdin: { resolveDir: process.cwd(), contents: `
    import { mountDocumentEditor } from './src/core/document-editor';
    import { configureI18n } from './src/i18n';
    import { DocxToolbar } from './vendor/office-suite/src/presentation/docx/docx-toolbar';
    import { PdfToolbar } from './vendor/office-suite/src/presentation/pdf/pdf-toolbar';
    import { PptxToolbar } from './vendor/office-suite/src/presentation/pptx/pptx-toolbar';
    import { EditorView } from 'prosemirror-view';
    import { EditorState } from 'prosemirror-state';
    import { docxSchema } from './vendor/office-suite/src/domain/docx';
    import { PptxStage } from './vendor/office-suite/src/presentation/pptx/pptx-stage';
    import { PptxSidebar } from './vendor/office-suite/src/presentation/pptx/pptx-sidebar';
    configureI18n('zh');
    window.mount = kind => {
      const root = document.body.createDiv({cls:kind==='pptx'?'office-pptx-view-root':kind+'-editor-root'});
      root.dataset.omniEditorKind=kind;root.dataset.omniSurface='tab';
      const bar=root.createDiv({cls:{pptx:'office-pptx-toolbar-container',pdf:'pdf-editor-toolbar-wrap',docx:'docx-editor-toolbar'}[kind]});
      const main=root.createDiv({cls:{docx:'docx-editor-host',pdf:'pdf-editor-main-container',pptx:'office-pptx-main-body'}[kind]});
      const d=new Proxy({paperTheme:'light'},{get:(obj,key)=>obj[key]??((v)=>window.last=[key,v])});
      const toolbar=window.toolbar=new ({docx:DocxToolbar,pptx:PptxToolbar,pdf:PdfToolbar}[kind])();
      let view;
      if(kind==='docx') {
        view=window.editor=new EditorView(main,{state:EditorState.create({schema:docxSchema})});
        toolbar.build(bar,view,d);
      } else if(kind==='pptx') {toolbar.render(bar,d);toolbar.updateSlideState(1,3)}
      else {toolbar.build(bar,d);toolbar.setPageData(1,15)}
      if(kind==='pptx') {
        const pres={width:960,height:540,slides:[1,2,3].map(slideNumber=>({slideNumber,elements:[]}))};
        new PptxSidebar().render(main.createDiv('office-pptx-sidebar-wrap'),pres,0,d);
        const stage=new PptxStage();stage.render(main.createDiv('office-pptx-center-area').createDiv('office-pptx-stage-host'),pres,0,'single',d);
        window.stage=stage;
      }
      const dispose=mountDocumentEditor(root,kind,{app:{}},view);
      window.cleanup=()=>{window.stage?.destroy();dispose();view?.destroy();root.remove()};
    }` }, plugins: [{ name: "obsidian", setup(b) {
    b.onResolve({filter:/^obsidian$/},()=>({path:"stub",namespace:"stub"}));
    b.onLoad({filter:/.*/,namespace:"stub"},()=>({contents:stub}));
  }}], bundle:true, write:false, platform:"browser" });
  const browser=await chromium.launch({executablePath,headless:true});
  try {
    const page=await browser.newPage({viewport:{width:1280,height:640}});
    page.setDefaultTimeout(3000);
    const errors=[];
    page.on('pageerror',e=>errors.push(e.message));
    await page.setContent(`<style>*{box-sizing:border-box}body{margin:0;height:600px;--background-primary:white;--background-secondary:#f7f7f7;--text-normal:#222;--text-muted:#555;--background-modifier-border:#ddd;--interactive-accent:#07e}.view-actions{height:30px;display:flex}</style><div class="view-header"><div class="view-actions"></div></div>`);
    await page.addStyleTag({path:'styles.css'});
    await page.addScriptTag({content:source.outputFiles[0].text});
    for (const kind of ['docx','pptx','pdf']) {
      await page.evaluate(k=>mount(k),kind);
      const bar=page.locator('.omni-editor-tools');
      const more=bar.locator('.omni-sheet-more');
      assert.equal(await bar.evaluate(b=>b.offsetHeight),40);
      assert.equal(await more.isVisible(),false,kind);
      assert.equal(await page.locator('.view-actions .docx-save-indicator').textContent(),'已保存');
      await page.locator('.omni-sheet-zoom button').last().click();
      if(kind==='docx') {
        assert.equal(await page.locator('.omni-sheet-zoom button').nth(1).textContent(),'110%');
        await bar.locator('[data-icon=bold]').click();
        assert.equal(await bar.locator('[data-icon=bold]').getAttribute('aria-pressed'),'true');
        await bar.locator('.omni-color-split button').first().click();
        assert.deepEqual(await page.evaluate(()=>editor.state.storedMarks.map(m=>m.type.name)),['bold','color']);
      } else {
        assert.equal(await page.evaluate(()=>last[0]),kind==='pptx'?'onZoomChange':'onZoomChanged');
        await page.locator('.omni-page-nav button').last().click();
        assert.equal(await page.evaluate(()=>last[0]),kind==='pptx'?'onNextSlide':'onPageChanged');
        if(kind==='pptx') {
          const bounds=()=>page.evaluate(()=>{
            const host=document.querySelector('.office-pptx-stage-host');
            const rect=document.querySelector('.office-pptx-transition-host').getBoundingClientRect();
            const area=host.getBoundingClientRect();
            return [rect.left>=area.left,rect.top>=area.top,rect.right<=area.right,rect.bottom<=area.bottom];
          });
          assert.deepEqual(await bounds(),[true,true,true,true]);
          await page.evaluate(()=>stage.setZoom(200));
          assert.deepEqual(await bounds(),[true,true,false,false]);
          await page.evaluate(()=>document.querySelector('.office-pptx-stage-host').scrollTo(3000,3000));
          assert.deepEqual(await bounds(),[false,false,true,true]);
          await page.evaluate(()=>stage.setZoom('fit'));
        }
        if(kind==='pdf') {
          await page.evaluate(()=>toolbar.setPageData(7,18));
          assert.equal(await page.locator('.pdf-toolbar-page-total').textContent(),' / 18');
          await bar.locator('[data-icon=highlighter]').click();
          assert.deepEqual(await page.evaluate(()=>last),['onToolChanged','highlight']);
        }
      }
      await page.evaluate(k=>k==='pptx'?toolbar.setSaveStatus('saving'):toolbar.updateSaveStatus(true,true),kind);
      assert.equal(await page.locator('.docx-save-indicator').textContent(),'正在保存…');
      await page.evaluate(()=>document.body.style.width='380px');
      await more.click();
      assert.ok(await bar.locator('.omni-sheet-overflow:popover-open .omni-sheet-group').count());
      await page.evaluate(()=>document.body.style.width='');
      await more.waitFor({state:'hidden'});
      await page.evaluate(()=>cleanup());
      assert.equal(await page.locator('.omni-sheet-status').count(),0);
    }
    assert.deepEqual(errors,[]);
  } finally { await browser.close(); }
});
