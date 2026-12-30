const { createEl, FileSystemAdapter } = require("./obsidian-stub.cjs");

class FakeEvents {
  constructor() { this.map = new Map(); }
  on(name, cb) {
    if (!this.map.has(name)) this.map.set(name, new Set());
    const set = this.map.get(name);
    set.add(cb);
    return { __dispose: () => set.delete(cb) };
  }
  offref(ref) { ref?.__dispose?.(); }
  off(name, cb) { this.map.get(name)?.delete(cb); }
  trigger(name, ...args) {
    for (const cb of [...(this.map.get(name) ?? [])]) cb(...args);
  }
  count(name) { return this.map.get(name)?.size ?? 0; }
}

class FakeViewRegistry {
  constructor() {
    this.views = new Map([["pdf", () => ({})], ["markdown", () => ({})]]);
    // Mirrors Obsidian 1.16.2: a plain object map plus an internal
    // getTypeByExtension(ext) query. Production code must not rely on Map.
    this.extensionMap = { pdf: "pdf", md: "markdown" };
  }
  getTypeByExtension(ext) {
    return this.extensionMap[ext] || "";
  }
  registerView(type, creator) {
    if (this.views.has(type)) throw new Error(`View type already registered: ${type}`);
    this.views.set(type, creator);
  }
  unregisterView(type) {
    this.views.delete(type);
  }
  registerExtensions(exts, viewType) {
    if (!this.views.has(viewType)) {
      throw new Error(`Cannot register extensions for unknown view type "${viewType}"`);
    }
    for (const ext of exts) {
      if (Object.prototype.hasOwnProperty.call(this.extensionMap, ext)) {
        throw new Error(`Attempting to register an existing file extension "${ext}"`);
      }
    }
    for (const ext of exts) this.extensionMap[ext] = viewType;
  }
  unregisterExtensions(exts) {
    for (const ext of exts) delete this.extensionMap[ext];
  }
  ownerCount() {
    return Object.keys(this.extensionMap).length;
  }
}

class FakeAdapter extends FileSystemAdapter {
  constructor(rootDir, files = new Map()) {
    super();
    this.rootDir = rootDir;
    this.files = files;
  }
  getBasePath() { return this.rootDir; }
  getResourcePath(p) { return `app://stub/${p}`; }
  async exists(p) { return this.files.has(p); }
  async read(p) {
    if (!this.files.has(p)) throw new Error(`File not found: ${p}`);
    return this.files.get(p);
  }
  async write(p, content) { this.files.set(p, content); }
}

class FakeMenu {
  constructor() { this.items = []; }
  addItem(cb) {
    const item = {
      title: "", icon: "", click: null,
      setTitle(t) { item.title = t; return item; },
      setIcon(i) { item.icon = i; return item; },
      onClick(f) { item.click = f; return item; },
      setIsLabel() { return item; },
    };
    this.items.push(item);
    cb(item);
    return item;
  }
  addSeparator() { return this; }
}

function makeLeaf(app) {
  return {
    app,
    stateHistory: [],
    setViewStateCalls: 0,
    async setViewState(state) {
      this.setViewStateCalls++;
      this.stateHistory.push(state);
      this.currentViewType = state.type;
    },
    async openFile() {},
  };
}

function makeFakeApp({ rootDir, legacyFiles } = {}) {
  const workspaceEvents = new FakeEvents();
  const vaultEvents = new FakeEvents();
  const adapter = new FakeAdapter(rootDir || process.cwd(), new Map(legacyFiles || []));
  const leaves = [];

  const app = {
    dataStore: new Map(),
    dataLoads: [],
    saveCalls: [],
    saveLatencyMs: 0,
    commands: new Map(),
    ribbonIcons: [],
    postProcessors: [],
    editorExtensions: [],
    viewRegistry: new FakeViewRegistry(),
    leaves,
    setting: {
      tabs: [],
      addSettingTab(tab) {
        if (this.tabs.some((t) => t.id === tab.id)) {
          throw new Error(`Duplicate settings tab id: ${tab.id}`);
        }
        this.tabs.push(tab);
      },
      removeSettingTab(tab) {
        this.tabs = this.tabs.filter((t) => t !== tab);
      },
    },
    workspace: {
      on: workspaceEvents.on.bind(workspaceEvents),
      offref: workspaceEvents.offref.bind(workspaceEvents),
      trigger: workspaceEvents.trigger.bind(workspaceEvents),
      countListeners: workspaceEvents.count.bind(workspaceEvents),
      activeEditor: null,
      _activeFile: null,
      getActiveFile() { return this._activeFile; },
      getActiveViewOfType() { return null; },
      getLeavesOfType() { return []; },
      getLeaf() {
        const leaf = makeLeaf(app);
        leaves.push(leaf);
        return leaf;
      },
      detachLeavesOfType() {},
    },
    vault: {
      configDir: ".obsidian",
      adapter,
      on: vaultEvents.on.bind(vaultEvents),
      offref: vaultEvents.offref.bind(vaultEvents),
      getFiles: () => [],
      getAbstractFileByPath: () => null,
      getConfig: () => "",
    },
    metadataCache: {
      on: () => ({ __dispose() {} }),
      getFirstLinkpathDest: () => null,
      fileToLinktext: (f) => f?.path ?? "",
    },
    fileManager: {},
    plugins: {
      disablePlugin: async (id) => { app.disabledIds = [...(app.disabledIds || []), id]; },
      enablePlugin: async (id) => { app.enabledIds = [...(app.enabledIds || []), id]; },
      getPlugin: () => null,
    },
    lastEvent: null,
  };
  return app;
}

module.exports = { makeFakeApp, FakeMenu, createEl };
