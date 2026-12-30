import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const read = (rel) => fs.readFileSync(path.join(root, rel), "utf8");

function walk(dir, out = []) {
  for (const entry of fs.readdirSync(path.join(root, dir), { withFileTypes: true })) {
    const rel = `${dir}/${entry.name}`;
    if (entry.isDirectory()) walk(rel, out);
    else out.push(rel);
  }
  return out;
}

test("production bundle purity: single engine only, banned libraries absent", () => {
  const main = read("main.js");
  for (const banned of ["docx-preview", "exceljs", "SheetJS", "pptx-preview", "any-viewer"]) {
    assert.equal(main.includes(banned), false, `main.js must not contain "${banned}"`);
  }
  assert.ok(main.length > 100_000, "main.js contains the bundled engine");
  assert.ok(main.includes("omni-office"), "bundle keeps the unified plugin id");

  // Lazy chunks of the retired Any Viewer are gone.
  for (const retired of ["exceljs.js", "pptx.js", "docx-md.js"]) {
    assert.equal(fs.existsSync(path.join(root, retired)), false, `${retired} chunk removed`);
  }
});

test("styles.css ships the engine styles plus host tokens and Style Settings block", () => {
  const css = read("styles.css");
  assert.ok(css.includes(".sheet-table"), "engine stylesheet merged");
  assert.ok(css.includes("--omni-accent"), "host token layer merged");
  assert.ok(css.includes("/* @settings"), "Style Settings block present");
  assert.ok(/id:\s*omni-office/.test(css), "Style Settings block id");
  const host = read("src/host.css");
  assert.equal(host.includes("!important"), false, "host CSS carries no !important overrides");
  const tokens = new Set([...host.matchAll(/--omni-[a-z0-9-]+(?=\s*:)/g)].map((m) => m[0]));
  assert.ok(tokens.size >= 30, `expected >= 30 core --omni-* tokens, found ${tokens.size}`);
});

test("skin / paper / table-style / override state attributes all have CSS rules", () => {
  const host = read("src/host.css");
  for (const skin of ["office-native", "obsidian-native", "compact-flat"]) {
    assert.ok(host.includes(`[data-omni-skin="${skin}"]`), `skin rule for ${skin}`);
  }
  for (const paper of ["dark", "sepia"]) {
    assert.ok(host.includes(`[data-omni-paper="${paper}"]`), `paper rule for ${paper}`);
  }
  for (const style of ["spreadsheet", "horizontal", "minimal"]) {
    assert.ok(host.includes(`[data-omni-table-style="${style}"]`), `table style rule for ${style}`);
  }
  assert.ok(host.includes('[data-omni-table-stripes="on"]'));
  assert.ok(host.includes('[data-omni-density="compact"]'));
  assert.ok(host.includes('[data-omni-table-radius="rounded"]'));
  assert.ok(host.includes('[data-omni-cell-override="theme"]'));
  assert.ok(host.includes('[data-has-fill="1"]'));
  assert.ok(host.includes("var(--omni-cell-fill)"));
});

test("static risk scan: no window.on assignments, paired document listeners, no legacy plugin ids", () => {
  const hostFiles = walk("src").filter((f) => f.endsWith(".ts") || f.endsWith(".css"));

  for (const file of hostFiles) {
    const text = read(file);
    assert.equal(/window\.on[a-z]+\s*=/.test(text), false, `${file} must not assign window.on*`);
  }

  // Host code never registers bare document listeners (renderers clean up via ctx.registerDispose).
  for (const file of walk("src").filter((f) => f.endsWith(".ts"))) {
    const text = read(file);
    const adds = (text.match(/document\.addEventListener\(/g) ?? []).length;
    const removes = (text.match(/document\.removeEventListener\(/g) ?? []).length;
    assert.equal(adds, removes, `${file} document listener add/remove balance`);
  }

  // Vendor document listeners are all paired in the same module.
  for (const rel of [
    "vendor/office-suite/src/presentation/docx/docx-image-view.ts",
    "vendor/office-suite/src/presentation/docx/docx-table-menu.ts",
    "vendor/office-suite/src/presentation/pptx/pptx-toolbar.ts",
    "vendor/office-suite/src/presentation/spreadsheet/spreadsheet-grid.ts",
  ]) {
    const text = read(rel);
    const adds = (text.match(/document\.addEventListener\(/g) ?? []).length;
    const removes = (text.match(/document\.removeEventListener\(/g) ?? []).length;
    assert.ok(adds > 0 && removes >= adds, `${rel} removes every document listener it adds`);
  }

  // No hardcoded office-suite plugin-id lookups remain.
  for (const file of walk("src").filter((f) => f.endsWith(".ts"))) {
    assert.equal(/"office-suite"|'office-suite'/.test(read(file)), false, `${file} has no legacy id`);
  }
  const pdfView = read("vendor/office-suite/src/presentation/pdf/pdf-view.ts");
  assert.equal(pdfView.includes('"office-suite"'), false, "pdf view resolves the host by omni-office");
});

test("package.json production dependencies stay within the single engine stack", () => {
  const pkg = JSON.parse(read("package.json"));
  const deps = new Set(Object.keys(pkg.dependencies ?? {}));
  for (const banned of ["docx-preview", "exceljs", "xlsx", "pptx-preview", "mammoth", "turndown"]) {
    assert.equal(deps.has(banned), false, `${banned} removed from production dependencies`);
  }
  for (const required of ["jszip", "pdf-lib"]) {
    assert.ok(deps.has(required), `${required} available for the engine`);
  }
  const { outputs } = JSON.parse(read(".build-metafile.json"));
  const inputs = Object.keys(outputs["main.js"].inputs);
  for (const dep of deps) {
    assert.ok(inputs.some(file => file.startsWith(`node_modules/${dep}/`)),
      `Check unused production dependency: ${dep}`);
  }
  assert.equal(pkg.scripts.test, "node --test tests/*.test.mjs");
});

test("manifest identity: single omni-office plugin, clean description, versions mapping", () => {
  const manifest = JSON.parse(read("manifest.json"));
  const versions = JSON.parse(read("versions.json"));
  const pkg = JSON.parse(read("package.json"));
  assert.equal(manifest.id, "omni-office");
  assert.equal(manifest.name, "Omni Office");
  assert.equal(manifest.version, pkg.version);
  assert.match(manifest.version, /^\d+\.\d+\.\d+$/);
  assert.equal(versions[manifest.version], manifest.minAppVersion);
  assert.equal(/\bobsidian\b/i.test(manifest.description), false);
  assert.equal(fs.existsSync(path.join(root, "THIRD_PARTY_NOTICES.md")), true);
  assert.equal(fs.existsSync(path.join(root, "CHANGELOG.md")), true);
});

test("core --omni-* tokens are evaluated on the Office container, not :root", () => {
  const host = read("src/host.css");
  // Defaults must live on the element that also carries data-omni-surface so
  // Style Settings variables (--omni-ss-*) written on body/ancestors resolve
  // at the point of use instead of being frozen at :root.
  assert.equal(/:root\s*\{[^}]*--omni-/.test(host), false, "no --omni-* defaults under :root");
  const surface = /\[data-omni-surface\]\s*\{([^}]*)\}/.exec(host);
  assert.ok(surface, "[data-omni-surface] token block present");
  assert.ok(surface[1].includes("--omni-surface: var(--omni-ss-surface,"));
  assert.ok(surface[1].includes("--omni-accent: var(--omni-ss-accent,"));
  assert.ok(surface[1].includes("--omni-cell-pad-x: var(--omni-ss-cell-pad-x,"));
  for (const m of host.matchAll(/:root\s*\{([^}]*)\}/g)) {
    assert.equal(/--omni-/.test(m[1]), false, ":root must not freeze --omni-* values");
  }
});
