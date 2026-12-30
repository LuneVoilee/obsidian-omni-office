import esbuild from "esbuild";
import { createRequire } from "node:module";
import { fileURLToPath } from "node:url";
import path from "node:path";
import os from "node:os";
import fs from "node:fs";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const require = createRequire(import.meta.url);
let counter = 0;

/**
 * Bundle a host TypeScript entry point into a temporary CJS file and require
 * it, so tests exercise the real source modules (with `obsidian` resolved to
 * the test stub by the caller's Module._load hook).
 */
export async function loadSource(entryRelPath) {
  const outfile = path.join(os.tmpdir(), `omni-test-${process.pid}-${counter++}.cjs`);
  await esbuild.build({
    entryPoints: [path.join(root, entryRelPath)],
    bundle: true,
    platform: "node",
    format: "cjs",
    target: "es2022",
    external: ["obsidian", "electron"],
    alias: {
      immediate: path.join(root, "vendor/office-suite/src/core/shims/immediate.js"),
      setimmediate: path.join(root, "vendor/office-suite/src/core/shims/setimmediate.js"),
      lie: path.join(root, "vendor/office-suite/src/core/shims/lie.js"),
      jszip: path.join(root, "node_modules/jszip/lib/index.js"),
      "readable-stream": path.join(root, "node_modules/jszip/lib/readable-stream-browser.js"),
    },
    outfile,
    logLevel: "silent",
  });
  delete require.cache[outfile];
  const mod = require(outfile);
  try {
    fs.unlinkSync(outfile);
  } catch {
    /* temp file cleanup is best effort */
  }
  return mod;
}

export { root };
