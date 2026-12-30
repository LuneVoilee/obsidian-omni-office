// Must run before requiring the production bundle so dependency module
// evaluation finds browser-like globals (same recipe as Any Viewer smoke.ts).
const { createEl } = require("./obsidian-stub.cjs");

function installBrowserGlobals() {
  if (globalThis.__browserGlobalsInstalled) return;
  globalThis.__browserGlobalsInstalled = true;

  globalThis.window = globalThis;
  globalThis.self = globalThis;
  globalThis.__notices = [];
  globalThis.__quitPromises = [];
  globalThis.HTMLElement = globalThis.HTMLElement || class HTMLElement {};
  globalThis.MouseEvent = globalThis.MouseEvent || class MouseEvent {};
  globalThis.CustomEvent = globalThis.CustomEvent || class CustomEvent {};

  const docListeners = new Map();
  const doc = createEl("div");
  doc.addEventListener = (type, cb) => {
    if (!docListeners.has(type)) docListeners.set(type, new Set());
    docListeners.get(type).add(cb);
  };
  doc.removeEventListener = (type, cb) => {
    docListeners.get(type)?.delete(cb);
  };
  doc.querySelector = () => null;
  doc.querySelectorAll = () => [];
  doc.body = createEl("body");
  doc.documentElement = createEl("html");
  doc.activeElement = null;
  doc.createElement = (tag) => createEl(tag);
  doc.createElementNS = (_ns, tag) => createEl(tag);
  doc.createTextNode = (t) => ({ textContent: String(t) });
  doc.createRange = () => ({ createContextualFragment: () => createEl("div") });
  globalThis.document = doc;
  globalThis.__docListeners = docListeners;

  Object.defineProperty(globalThis, "navigator", {
    value: { userAgent: "node-test", platform: "Linux x86_64", language: "zh-CN" },
    configurable: true,
  });

  globalThis.DOMParser = globalThis.DOMParser || class DOMParser {
    parseFromString() { return { querySelector: () => null, querySelectorAll: () => [], body: createEl("div") }; }
  };
  globalThis.XMLSerializer = globalThis.XMLSerializer || class XMLSerializer {
    serializeToString(node) {
      if (!node) return "";
      if (typeof node.outerHTML === "string") return node.outerHTML;
      if (typeof node.xml === "string") return node.xml;
      return "";
    }
  };
  globalThis.MutationObserver = globalThis.MutationObserver || class MutationObserver {
    constructor(cb) { this.cb = cb; }
    observe() {}
    disconnect() {}
    takeRecords() { return []; }
  };
  globalThis.ResizeObserver = globalThis.ResizeObserver || class ResizeObserver {
    constructor(cb) { this.cb = cb; }
    observe() {}
    unobserve() {}
    disconnect() {}
  };
  globalThis.IntersectionObserver = globalThis.IntersectionObserver || class IntersectionObserver {
    constructor(cb) { this.cb = cb; }
    observe() {}
    unobserve() {}
    disconnect() {}
  };
  globalThis.getComputedStyle = globalThis.getComputedStyle || (() => ({ getPropertyValue: () => "" }));
}

module.exports = { installBrowserGlobals };
