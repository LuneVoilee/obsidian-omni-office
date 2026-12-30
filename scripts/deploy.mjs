#!/usr/bin/env node
/**
 * Deploy the built merged plugin into a local Obsidian vault.
 *
 * Usage:
 *   node scripts/deploy.mjs [--vault <vaultPath>] [--no-config]
 *
 * - Copies main.js, manifest.json, styles.css and the 3 lazy chunks to
 *   <vault>/.obsidian/plugins/omni-office/
 * - Unless --no-config is passed, backs up community-plugins.json and updates
 *   it: removes "any-viewer", "office-suite" and the legacy merged id
 *   "office-any-viewer", adds "omni-office". Legacy plugin folders are NEVER
 *   deleted.
 */
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const DEFAULT_VAULT = "D:/UnityProjects/MoeStudio/Assets/策划库";
const PLUGIN_ID = "omni-office";
const FILES = ["main.js", "manifest.json", "styles.css", "exceljs.js", "pptx.js", "docx-md.js"];

const args = process.argv.slice(2);
const vaultIdx = args.indexOf("--vault");
const vault = path.resolve(
  vaultIdx >= 0 && args[vaultIdx + 1]
    ? args[vaultIdx + 1]
    : (process.env.OMNI_VAULT || process.env.OAV_VAULT || DEFAULT_VAULT),
);
const updateConfig = !args.includes("--no-config");

const missing = FILES.filter((f) => !fs.existsSync(path.join(root, f)));
if (missing.length) {
  console.error(`Build artifacts missing: ${missing.join(", ")}. Run npm run build first.`);
  process.exit(1);
}
if (!fs.existsSync(path.join(vault, ".obsidian"))) {
  console.error(`Not an Obsidian vault (no .obsidian directory): ${vault}`);
  process.exit(1);
}

const destDir = path.join(vault, ".obsidian", "plugins", PLUGIN_ID);
fs.mkdirSync(destDir, { recursive: true });
for (const file of FILES) {
  fs.copyFileSync(path.join(root, file), path.join(destDir, file));
  console.log(`deploy: ${file} -> ${destDir}`);
}

if (updateConfig) {
  const cfgPath = path.join(vault, ".obsidian", "community-plugins.json");
  const bakPath = `${cfgPath}.before-omni-office.bak`;
  let enabled = [];
  if (fs.existsSync(cfgPath)) {
    enabled = JSON.parse(fs.readFileSync(cfgPath, "utf8"));
    if (!Array.isArray(enabled)) enabled = [];
  }
  if (!fs.existsSync(bakPath)) {
    fs.writeFileSync(bakPath, `${JSON.stringify(enabled, null, 2)}\n`);
    console.log(`backup: ${bakPath}`);
  }
  const LEGACY_IDS = ["any-viewer", "office-suite", "office-any-viewer"];
  const next = enabled.filter((id) => !LEGACY_IDS.includes(id) && id !== PLUGIN_ID);
  next.push(PLUGIN_ID);
  fs.writeFileSync(cfgPath, `${JSON.stringify(next, null, 2)}\n`);
  console.log(`config: disabled legacy [${LEGACY_IDS.join(", ")}] in list and enabled ${PLUGIN_ID} (folders kept intact)`);
}

console.log("\nNext step (manual in Obsidian):");
console.log("  Obsidian is running and caches its plugin list in memory. Save your notes, then either:");
console.log("  1) Command palette -> 'Reload app without saving' (recommended: loads community-plugins.json from disk), OR");
console.log("  2) Restart Obsidian manually.");
