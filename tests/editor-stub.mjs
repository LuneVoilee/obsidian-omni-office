export const stub = `
Element.prototype.createSvg=function(tag,{attr}){
 const el=document.createElementNS('http://www.w3.org/2000/svg',tag);
 for(const key in attr)el.setAttribute(key,attr[key]);this.append(el);return el;
};
Object.assign(HTMLElement.prototype,{
 createEl(tag,opts={}){const el=document.createElement(tag);this.append(el);if(typeof opts==='string')opts={cls:opts};const {cls,text,attr,...other}=opts;el.className=cls||'';el.textContent=text??'';for(const key in attr)el.setAttribute(key,attr[key]);return Object.assign(el,other)},
 hasClass(n){return this.classList.contains(n)},createDiv(o){return this.createEl('div',o)},createSpan(o){return this.createEl('span',o)},empty(){this.replaceChildren()},setText(t){this.textContent=t},addClass(...names){this.classList.add(...names)},removeClass(...names){this.classList.remove(...names)},toggleClass(n,b){this.classList.toggle(n,b)},setCssStyles(o){Object.assign(this.style,o)},setCssProps(o){for(const k in o)this.style.setProperty(k,o[k])},setAttr(k,v){this.setAttribute(k,v)}});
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
