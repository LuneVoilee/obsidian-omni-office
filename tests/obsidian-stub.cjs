/**
 * Rich runtime stub of the `obsidian` module for Node tests.
 * Models Obsidian semantics that host integration relies on:
 *  - Component.load()/unload() pairing with disposer cleanup
 *  - command ids/names prefixed with manifest id/name
 *  - viewRegistry.registerExtensions throwing on duplicate extension claims
 *  - native `pdf` view mapping and extension unregister/re-register
 *  - settings tab registration and removal on unload
 */

function makeClassList(el) {
  const set = new Set();
  return {
    add: (...c) => c.forEach((x) => set.add(x)),
    remove: (...c) => c.forEach((x) => set.delete(x)),
    toggle: (c, force) => {
      const next = force === undefined ? !set.has(c) : !!force;
      if (next) set.add(c); else set.delete(c);
      return next;
    },
    contains: (c) => set.has(c),
  };
}

function createEl(tag = "div") {
  const el = {
    tagName: String(tag).toUpperCase(),
    children: [],
    style: { setProperty() {} },
    dataset: {},
    attributes: {},
    textContent: "",
    value: "",
    classList: null,
    parentElement: null,
    appendChild(child) { this.children.push(child); if (child) child.parentElement = el; return child; },
    removeChild(child) { this.children = this.children.filter((c) => c !== child); },
    remove() {},
    empty() { this.children.length = 0; this.textContent = ""; },
    addClass(...cls) { cls.forEach((c) => this.classList.add(c)); },
    removeClass(...cls) { cls.forEach((c) => this.classList.remove(c)); },
    toggleClass(c, v) { return this.classList.toggle(c, v); },
    setCssStyles(styles) { Object.assign(this.style, styles || {}); },
    setCssProps(props) { Object.assign(this.style, props || {}); },
    setText(t) { this.textContent = String(t); },
    setAttribute(k, v) { this.attributes[k] = String(v); },
    getAttribute(k) { return this.attributes[k]; },
    removeAttribute(k) { delete this.attributes[k]; },
    addEventListener() {},
    removeEventListener() {},
    createDiv(opts) { const c = createEl("div"); applyOpts(c, opts); this.appendChild(c); return c; },
    createSpan(opts) { const c = createEl("span"); applyOpts(c, opts); this.appendChild(c); return c; },
    createEl(tagName, opts) { const c = createEl(tagName); applyOpts(c, opts); this.appendChild(c); return c; },
    querySelector() { return null; },
    querySelectorAll() { return []; },
    contains() { return false; },
  };
  el.classList = makeClassList(el);
  return el;
}

function applyOpts(el, opts) {
  if (!opts) return;
  if (typeof opts === "string") { el.className = opts; return; }
  if (opts.cls) el.classList.add(...[].concat(opts.cls));
  if (opts.text) el.textContent = String(opts.text);
  if (opts.attr) Object.assign(el.attributes, opts.attr);
}

globalThis.activeDocument = globalThis.document;

class Component {
  constructor() {
    this._loaded = false;
    this._disposers = [];
  }
  register(cb) { if (typeof cb === "function") this._disposers.push(cb); return cb; }
  registerEvent(ref) {
    if (ref && typeof ref.__dispose === "function") this.register(() => ref.__dispose());
    return ref;
  }
  registerDomEvent(el, type, cb, opts) {
    el?.addEventListener?.(type, cb, opts);
    this.register(() => el?.removeEventListener?.(type, cb, opts));
  }
  registerMarkdownPostProcessor() {}
  registerMarkdownCodeBlockProcessor() {}
  registerEditorExtension() {}
  registerObsidianProtocolHandler() {}
  addChild(c) { return c; }
  removeChild(c) { return c; }
  load() {
    if (this._loaded) return;
    this._loaded = true;
    this.onload();
  }
  onload() {}
  unload() {
    if (!this._loaded) return;
    this._loaded = false;
    try { this.onunload(); } finally {
      const list = this._disposers.splice(0).reverse();
      for (const d of list) { try { d(); } catch { /* ignore teardown errors */ } }
    }
  }
  onunload() {}
}

function cloneJson(v) {
  return v === undefined || v === null ? (v ?? null) : JSON.parse(JSON.stringify(v));
}

class Plugin extends Component {
  constructor(app, manifest) {
    super();
    this.app = app;
    this.manifest = manifest;
  }
  addRibbonIcon(icon, title, cb) {
    const rec = { icon, title, cb, plugin: this.manifest.id };
    this.app.ribbonIcons.push(rec);
    this.register(() => {
      const i = this.app.ribbonIcons.indexOf(rec);
      if (i >= 0) this.app.ribbonIcons.splice(i, 1);
    });
    return createEl("button");
  }
  addStatusBarItem() { return createEl("div"); }
  addSettingTab(tab) {
    this.app.setting.addSettingTab(tab);
    this.register(() => this.app.setting.removeSettingTab(tab));
  }
  registerView(type, creator) {
    this.app.viewRegistry.registerView(type, creator);
    this.register(() => this.app.viewRegistry.unregisterView(type));
  }
  registerExtensions(exts, viewType) {
    this.app.viewRegistry.registerExtensions(exts, viewType);
    this.register(() => this.app.viewRegistry.unregisterExtensions(exts));
  }
  addCommand(cmd) {
    const id = `${this.manifest.id}:${cmd.id}`;
    const full = { ...cmd, id, name: `${this.manifest.name}: ${cmd.name}`, ownerId: this.manifest.id };
    if (this.app.commands.has(id)) throw new Error(`Duplicate command id ${id}`);
    this.app.commands.set(id, full);
    this.register(() => this.app.commands.delete(id));
    return full;
  }
  removeCommand(commandId) {
    this.app.commands.delete(`${this.manifest.id}:${commandId}`);
  }
  registerMarkdownPostProcessor(cb) {
    this.app.postProcessors.push(cb);
    this.register(() => {
      const i = this.app.postProcessors.indexOf(cb);
      if (i >= 0) this.app.postProcessors.splice(i, 1);
    });
    return cb;
  }
  registerMarkdownCodeBlockProcessor() {}
  registerEditorExtension(ext) {
    this.app.editorExtensions.push(ext);
    this.register(() => {
      const i = this.app.editorExtensions.indexOf(ext);
      if (i >= 0) this.app.editorExtensions.splice(i, 1);
    });
    return ext;
  }
  async loadData() {
    this.app.dataLoads.push(this.manifest.id);
    return cloneJson(this.app.dataStore.get(this.manifest.id) ?? null);
  }
  async saveData(data) {
    const delay = this.app.saveLatencyMs || 0;
    if (delay) await new Promise((r) => setTimeout(r, Math.floor(Math.random() * delay)));
    this.app.saveCalls.push({ id: this.manifest.id, data: cloneJson(data) });
    this.app.dataStore.set(this.manifest.id, cloneJson(data));
  }
}

class SettingTab {
  constructor() { this.containerEl = createEl("div"); this.id = ""; this.name = ""; }
  display() {}
  hide() {}
}
class PluginSettingTab extends SettingTab {
  constructor(app, plugin) {
    super();
    this.app = app;
    this.plugin = plugin;
    this.id = plugin.manifest.id;
    this.name = plugin.manifest.name;
  }
  getSettingDefinitions() { return []; }
  getControlValue(key) { return this.plugin.settings?.[key]; }
  setControlValue(key, value) {
    if (this.plugin.settings) this.plugin.settings[key] = value;
    return this.plugin.saveSettings?.();
  }
  update() {}
}

const chain = (fn) => fn || (() => {});

class Setting {
  constructor(containerEl) {
    this.settingEl = createEl("div");
    containerEl?.appendChild?.(this.settingEl);
  }
  setName(n) { this.name = n; return this; }
  setDesc(d) { this.desc = d; return this; }
  setHeading() { this.heading = true; return this; }
  setTooltip() { return this; }
  setClass() { return this; }
  addToggle(cb) {
    const t = { value: false, setValue(v) { t.value = v; return t; }, onChange(f) { t.change = f; return t; }, setTooltip() { return t; } };
    chain(cb)(t); return this;
  }
  addDropdown(cb) {
    const d = { options: {}, value: "", addOption(k, label) { d.options[k] = label; return d; }, setValue(v) { d.value = v; return d; }, onChange(f) { d.change = f; return d; }, setTooltip() { return d; } };
    chain(cb)(d); this.lastDropdown = d; return this;
  }
  addText(cb) {
    const t = { setValue() { return t; }, onChange() { return t; }, setPlaceholder() { return t; }, inputEl: createEl("input") };
    chain(cb)(t); return this;
  }
  addTextArea(cb) {
    const t = { setValue() { return t; }, onChange() { return t; }, setPlaceholder() { return t; }, inputEl: createEl("textarea") };
    chain(cb)(t); return this;
  }
  addButton(cb) {
    const b = { setButtonText() { return b; }, setCta() { return b; }, setTooltip() { return b; }, onClick(f) { b.click = f; return b; }, buttonEl: createEl("button") };
    chain(cb)(b); return this;
  }
  addExtraButton(cb) {
    const b = { setIcon() { return b; }, setTooltip() { return b; }, onClick(f) { b.click = f; return b; } };
    chain(cb)(b); return this;
  }
  addSlider(cb) {
    const s = { setLimits() { return s; }, setValue() { return s; }, setDynamicTooltip() { return s; }, onChange() { return s; } };
    chain(cb)(s); return this;
  }
  addColorPicker(cb) {
    const c = { setValue() { return c; }, onChange() { return c; } };
    chain(cb)(c); return this;
  }
}

class Menu {
  constructor() { this.items = []; this.separatorCount = 0; }
  addItem(cb) {
    const item = {
      title: "", icon: "", click: null, isLabel: false,
      setTitle(t) { item.title = t; return item; },
      setIcon(i) { item.icon = i; return item; },
      onClick(f) { item.click = f; return item; },
      setIsLabel(v) { item.isLabel = v; return item; },
      setSection() { return item; },
    };
    this.items.push(item);
    cb(item);
    return item;
  }
  addSeparator() { this.separatorCount++; return this; }
  addSectionHeader() { return this; }
}

class Modal {
  constructor(app) { this.app = app; this.titleEl = createEl("div"); this.contentEl = createEl("div"); }
  open() { this.onOpen?.(); }
  close() { this.onClose?.(); }
  onOpen() {}
  onClose() {}
}

class Notice {
  constructor(message, timeout) {
    globalThis.__notices.push({ message, timeout });
    this.message = message;
    this.messageEl = createEl("div");
    this.messageEl.textContent = typeof message === "string" ? message : "";
  }
  hide() {}
  setMessage() { return this; }
}

class View extends Component {
  constructor(leaf) {
    super();
    this.leaf = leaf;
    this.app = leaf?.app;
    this.containerEl = createEl("div");
    this.contentEl = createEl("div");
  }
  addAction() { return createEl("a"); }
  getViewType() { return "view"; }
  getDisplayText() { return ""; }
  getIcon() { return "file"; }
  async onOpen() {}
  async onClose() {}
  getState() { return {}; }
  async setState() {}
}
class FileView extends View {
  constructor(leaf) { super(leaf); this.file = null; this.allowNoFile = false; }
  getViewType() { return "file"; }
}
class ItemView extends View {}
class WorkspaceLeaf {
  constructor(app) { this.app = app; }
}
class TAbstractFile {}
class TFile extends TAbstractFile {
  constructor(path = "") {
    super();
    this.path = path;
    const name = path.split("/").pop() || path;
    const dot = name.lastIndexOf(".");
    this.name = name;
    this.basename = dot > 0 ? name.slice(0, dot) : name;
    this.extension = dot >= 0 ? name.slice(dot + 1) : "";
  }
}
class TFolder {}
class Vault {}
class App {}
class Editor {}
class MarkdownView {}
class MarkdownFileInfo {}
class MarkdownPostProcessorContext {}
class FileSystemAdapter {}
class Tasks { addPromise(p) { globalThis.__quitPromises.push(p); } }

const Platform = {
  isDesktopApp: true, isDesktop: true, isMobileApp: false, isMobile: false,
  isIosApp: false, isAndroidApp: false, isLinux: true, isMacOS: false, isWin: false,
};

let currentLocale = "zh-CN";
const moment = { locale: (l) => (l ? (currentLocale = l) : currentLocale) };

function setTestLocale(l) { currentLocale = l; }

function setIcon(el, icon) { if (el) el.dataset.icon = icon; }
function getIcon() { return null; }
function normalizePath(p) { return String(p).replace(/\\/g, "/").replace(/\/+/g, "/"); }
function getLanguage() { return currentLocale; }
function createDiv() { return createEl("div"); }
async function requestUrl() { return { text: "", status: 200, json: {} }; }
async function loadPdfJs() { return globalThis.pdfjsLib || { getDocument: () => ({ promise: Promise.resolve({}) }) }; }

module.exports = {
  MarkdownRenderChild: Component, Component, Plugin, PluginSettingTab, SettingTab, Setting, Notice, Menu, Modal,
  FileView, ItemView, WorkspaceLeaf, TAbstractFile, TFile, TFolder, Vault, App, Editor, MarkdownView,
  MarkdownFileInfo, MarkdownPostProcessorContext, FileSystemAdapter, Tasks, Platform,
  requireApiVersion: () => true,
  moment, setIcon, getIcon, normalizePath, getLanguage, createDiv, requestUrl, loadPdfJs,
  createEl, setTestLocale,
};
