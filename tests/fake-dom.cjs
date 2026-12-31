/**
 * Tiny DOM implementation for exercising DOM-driven host modules in Node
 * without jsdom. Supports the subset the embed layer relies on: element tree,
 * classList, dataset/attributes, simple compound selectors (`.a.b:not(.c)`,
 * `[attr="v"]`), MutationObserver and IntersectionObserver registries.
 */

function camelCase(name) {
  return name.replace(/-([a-z])/g, (_m, c) => c.toUpperCase());
}

class FakeStyle {
  constructor() {
    this._props = new Map();
  }
  setProperty(name, value) {
    this._props.set(name, String(value));
  }
  removeProperty(name) {
    this._props.delete(name);
  }
  getPropertyValue(name) {
    return this._props.get(name) ?? "";
  }
}

class FakeText {
  constructor(text, doc) {
    this.nodeType = 3;
    this.textContent = String(text);
    this.parentNode = null;
    this.ownerDocument = doc;
  }
}

function splitSelectorList(selector) {
  return String(selector)
    .split(",")
    .map((s) => s.trim())
    .filter(Boolean);
}

function matchesCompound(el, compound) {
  if (!el || el.nodeType !== 1) return false;
  let rest = compound.trim();
  if (rest.startsWith(":scope")) return false;

  const nots = [];
  rest = rest.replace(/:not\(([^()]*)\)/g, (_m, inner) => {
    nots.push(inner.trim());
    return "";
  });
  if (/[\s>+~]/.test(rest)) return false; // descendant combinators are not modelled

  const attrs = [];
  rest = rest.replace(/\[([a-zA-Z0-9_-]+)(?:="([^"]*)")?\]/g, (_m, name, value) => {
    attrs.push({ name, value });
    return "";
  });

  const tagMatch = /^([a-zA-Z][a-zA-Z0-9-]*)/.exec(rest);
  if (tagMatch) {
    if (el.tagName !== tagMatch[1].toUpperCase()) return false;
    rest = rest.slice(tagMatch[0].length);
  }

  for (const not of nots) {
    if (not.startsWith(":scope")) continue;
    if (matchesCompound(el, not)) return false;
  }

  for (const { name, value } of attrs) {
    let actual;
    if (name.startsWith("data-")) actual = el.dataset[camelCase(name.slice(5))];
    else actual = el.attributes.get(name);
    if (actual === undefined || actual === null) actual = el.attributes.get(name);
    if (value === undefined) {
      if (actual === undefined || actual === null) return false;
    } else if (String(actual) !== value) {
      return false;
    }
  }

  for (const part of rest.split(".")) {
    const cls = part.trim();
    if (!cls) continue;
    if (!el.classList.contains(cls)) return false;
  }
  return true;
}

class FakeElement {
  constructor(tag, doc) {
    this.nodeType = 1;
    this.tagName = String(tag).toUpperCase();
    this.ownerDocument = doc;
    this.parentNode = null;
    this.childNodes = [];
    this._classes = new Set();
    this._attributes = new Map();
    this.dataset = {};
    this.style = new FakeStyle();
    this._listeners = new Map();
    this.disabled = false;
    this.value = "";
    this._classList = {
      add: (...names) => {
        for (const n of names) if (n) this._classes.add(String(n));
      },
      remove: (...names) => {
        for (const n of names) this._classes.delete(String(n));
      },
      contains: (name) => this._classes.has(String(name)),
      toggle: (name, force) => {
        const next = force === undefined ? !this._classes.has(name) : Boolean(force);
        if (next) this._classes.add(String(name));
        else this._classes.delete(String(name));
        return next;
      },
    };
  }

  get classList() {
    return this._classList;
  }

  get className() {
    return [...this._classes].join(" ");
  }

  set className(value) {
    this._classes = new Set(String(value).split(/\s+/).filter(Boolean));
  }

  get attributes() {
    return this._attributes;
  }

  get children() {
    return this.childNodes.filter((n) => n.nodeType === 1);
  }

  get firstChild() {
    return this.childNodes[0] ?? null;
  }

  get isConnected() {
    let node = this;
    while (node) {
      const doc = this.ownerDocument;
      if (doc && node === doc.body) return true;
      node = node.parentNode;
    }
    return false;
  }

  get textContent() {
    return this.childNodes.map((n) => n.textContent ?? "").join("");
  }

  set textContent(value) {
    for (const child of this.childNodes) child.parentNode = null;
    this.childNodes = [];
    const text = value === null || value === undefined ? "" : String(value);
    if (text !== "") this.appendChild(new FakeText(text, this.ownerDocument));
  }

  appendChild(child) {
    if (!child) return child;
    if (child.parentNode) child.parentNode.removeChild(child);
    child.parentNode = this;
    this.childNodes.push(child);
    return child;
  }

  append(...nodes) {
    for (const node of nodes) {
      this.appendChild(typeof node === "string" ? new FakeText(node, this.ownerDocument) : node);
    }
  }

  removeChild(child) {
    const idx = this.childNodes.indexOf(child);
    if (idx >= 0) {
      this.childNodes.splice(idx, 1);
      child.parentNode = null;
    }
    return child;
  }

  replaceChildren(...nodes) {
    for (const child of this.childNodes) child.parentNode = null;
    this.childNodes = [];
    for (const node of nodes) {
      this.appendChild(typeof node === "string" ? new FakeText(node, this.ownerDocument) : node);
    }
  }

  remove() {
    this.parentNode?.removeChild(this);
  }

  contains(node) {
    let current = node;
    while (current) {
      if (current === this) return true;
      current = current.parentNode;
    }
    return false;
  }

  matches(selector) {
    return splitSelectorList(selector).some((part) => matchesCompound(this, part));
  }

  closest(selector) {
    let node = this;
    while (node && node.nodeType === 1) {
      if (node.matches(selector)) return node;
      node = node.parentNode;
    }
    return null;
  }

  querySelectorAll(selector) {
    const results = [];
    const walk = (node) => {
      for (const child of node.childNodes) {
        if (child.nodeType !== 1) continue;
        if (child.matches(selector)) results.push(child);
        walk(child);
      }
    };
    walk(this);
    return results;
  }

  querySelector(selector) {
    return this.querySelectorAll(selector)[0] ?? null;
  }

  setAttribute(name, value) {
    if (name.startsWith("data-")) this.dataset[camelCase(name.slice(5))] = String(value);
    this._attributes.set(name, String(value));
  }

  getAttribute(name) {
    if (name.startsWith("data-")) {
      const v = this.dataset[camelCase(name.slice(5))];
      if (v !== undefined) return String(v);
    }
    return this._attributes.has(name) ? this._attributes.get(name) : null;
  }

  removeAttribute(name) {
    this._attributes.delete(name);
  }

  addEventListener(type, listener) {
    if (!this._listeners.has(type)) this._listeners.set(type, new Set());
    this._listeners.get(type).add(listener);
  }

  removeEventListener(type, listener) {
    this._listeners.get(type)?.delete(listener);
  }

  dispatch(type, event) {
    const ev = { type, preventDefault() {}, stopPropagation() {}, target: this, ...event };
    for (const listener of [...(this._listeners.get(type) ?? [])]) listener.call(this, ev);
    return ev;
  }

  click() {
    return this.dispatch("click");
  }

  createEl(tag, opts) {
    const child = this.ownerDocument.createElement(tag);
    applyObsidianOpts(child, opts);
    this.appendChild(child);
    return child;
  }

  createDiv(opts) {
    return this.createEl("div", opts);
  }

  createSpan(opts) {
    return this.createEl("span", opts);
  }

  empty() {
    this.replaceChildren();
  }

  addClass(...classes) {
    this._classList.add(...classes);
  }

  removeClass(...classes) {
    this._classList.remove(...classes);
  }

  toggleClass(name, force) {
    return this._classList.toggle(name, force);
  }

  setText(text) {
    this.textContent = text;
  }

  setCssStyles(styles) {
    if (!styles) return;
    for (const [key, value] of Object.entries(styles)) {
      if (value === undefined || value === null) continue;
      const prop = key.replace(/[A-Z]/g, (m) => `-${m.toLowerCase()}`);
      this.style.setProperty(prop, String(value));
    }
  }

  getBoundingClientRect() {
    return { left: 0, top: 0, right: 0, bottom: 0, width: 0, height: 0 };
  }
}

function applyObsidianOpts(el, opts) {
  if (!opts) return;
  if (typeof opts === "string") {
    el.className = opts;
    return;
  }
  if (opts.cls) {
    const names = [].concat(opts.cls).flatMap((name) => String(name).split(/\s+/)).filter(Boolean);
    el.classList.add(...names);
  }
  if (opts.text !== undefined) el.textContent = opts.text;
  if (opts.attr) {
    for (const [k, v] of Object.entries(opts.attr)) el.setAttribute(k, v);
  }
}

function installFakeDom() {
  const doc = {
    body: null,
    documentElement: null,
    activeElement: null,
    createElement(tag) {
      return new FakeElement(tag, doc);
    },
    createElementNS(_ns, tag) {
      return new FakeElement(tag, doc);
    },
    createTextNode(text) {
      return new FakeText(text, doc);
    },
    querySelector(selector) {
      return doc.body.querySelector(selector);
    },
    querySelectorAll(selector) {
      return doc.body.querySelectorAll(selector);
    },
    addEventListener() {},
    removeEventListener() {},
  };
  doc.body = new FakeElement("body", doc);
  doc.documentElement = doc.body;

  class FakeMutationObserver {
    constructor(cb) {
      this.cb = cb;
      this.target = null;
      this.disconnected = false;
      FakeMutationObserver.instances.add(this);
    }
    observe(target, options) {
      this.target = target;
      this.options = options;
      this.disconnected = false;
    }
    disconnect() {
      this.target = null;
      this.disconnected = true;
    }
    takeRecords() {
      return [];
    }
    static fire(target) {
      for (const inst of [...FakeMutationObserver.instances]) {
        if (inst.target === target) inst.cb([], inst);
      }
    }
    static reset() {
      FakeMutationObserver.instances.clear();
    }
  }
  FakeMutationObserver.instances = new Set();

  class FakeIntersectionObserver {
    constructor(cb, options) {
      this.cb = cb;
      this.options = options;
      this.targets = [];
      FakeIntersectionObserver.instances.add(this);
    }
    observe(el) {
      this.targets.push(el);
    }
    unobserve(el) {
      this.targets = this.targets.filter((t) => t !== el);
    }
    disconnect() {
      this.targets = [];
    }
    static intersectAll() {
      for (const inst of [...FakeIntersectionObserver.instances]) {
        if (!inst.targets.length) continue;
        const entries = inst.targets.map((target) => ({ target, isIntersecting: true }));
        inst.targets = [];
        inst.cb(entries, inst);
      }
    }
    static reset() {
      FakeIntersectionObserver.instances.clear();
    }
  }
  FakeIntersectionObserver.instances = new Set();

  class FakeResizeObserver {
    constructor(cb) {
      this.cb = cb;
    }
    observe() {}
    unobserve() {}
    disconnect() {}
  }

  globalThis.document = doc;
  globalThis.window = globalThis;
  globalThis.MutationObserver = FakeMutationObserver;
  globalThis.IntersectionObserver = FakeIntersectionObserver;
  globalThis.ResizeObserver = FakeResizeObserver;

  return {
    document: doc,
    body: doc.body,
    MutationObserver: FakeMutationObserver,
    IntersectionObserver: FakeIntersectionObserver,
    reset() {
      doc.body.replaceChildren();
      FakeMutationObserver.reset();
      FakeIntersectionObserver.reset();
    },
  };
}

module.exports = { installFakeDom, FakeElement, FakeText, matchesCompound };
