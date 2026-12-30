#!/usr/bin/env node
/**
 * Obsidian plugin pre-release quality gate.
 *
 * Copy this file into the plugin repo as scripts/preflight.mjs, then run from
 * the repo root:  node scripts/preflight.mjs
 *
 * It reproduces the checks the Obsidian community scanner performs, so a
 * release is not rejected for issues that could have been caught locally.
 * Exit code 0 = all checks passed; 1 = at least one check failed.
 *
 * Options:
 *   --skip-git-clean   do not require a clean working tree (use when running
 *                      the gate before committing the version bump).
 *   --skip-pipeline    skip npm ci/lint/typecheck/test/build (structural checks
 *                      only; used by tests that exercise the gate itself so it
 *                      does not recurse into `npm test`).
 */

import { readFileSync, existsSync, readdirSync } from "node:fs";
import { join, resolve } from "node:path";
import { execFileSync, execSync } from "node:child_process";

const root = process.cwd();
const skipGitClean = process.argv.includes("--skip-git-clean");
const skipPipeline = process.argv.includes("--skip-pipeline");
const tagArgIndex = process.argv.indexOf("--tag");
const explicitTag =
  tagArgIndex >= 0
    ? process.argv[tagArgIndex + 1] ?? ""
    : (process.env.GITHUB_REF ?? "").startsWith("refs/tags/")
      ? process.env.GITHUB_REF_NAME ?? ""
      : "";
const failures = [];
const passes = [];
const warnings = [];

function pass(label, detail = "") {
  passes.push(`${label}${detail ? " — " + detail : ""}`);
  console.log(`  PASS  ${label}${detail ? " — " + detail : ""}`);
}
function fail(label, detail = "") {
  failures.push(`${label}${detail ? " — " + detail : ""}`);
  console.log(`  FAIL  ${label}${detail ? " — " + detail : ""}`);
}
function section(title) {
  console.log(`\n[${title}]`);
}
function readJson(path) {
  try {
    return JSON.parse(readFileSync(join(root, path), "utf8"));
  } catch (e) {
    return null;
  }
}

/* ---------- 1. Required root files ---------- */
section("Root files");
for (const f of ["README.md", "LICENSE", "manifest.json", "versions.json", "package.json"]) {
  existsSync(join(root, f)) ? pass(`${f} exists`) : fail(`${f} missing`);
}
const buildConfig = ["esbuild.config.mjs", "esbuild.config.js", "rollup.config.js", "vite.config.ts"]
  .find((f) => existsSync(join(root, f)));
buildConfig ? pass("build config exists", buildConfig) : fail("no build config found");

/* ---------- 2. manifest rules ---------- */
section("manifest.json");
const manifest = readJson("manifest.json");
if (!manifest) {
  fail("manifest.json is valid JSON");
} else {
  const id = String(manifest.id ?? "");
  const version = String(manifest.version ?? "");
  const description = String(manifest.description ?? "");
  id && !/\bobsidian\b/i.test(id)
    ? pass("id does not contain 'obsidian'", id)
    : fail("id must be unique and must not contain 'obsidian'", id || "(empty)");
  /^\d+\.\d+\.\d+$/.test(version)
    ? pass("version is pure x.y.z", version)
    : fail("version must be pure x.y.z (no v prefix)", version || "(empty)");
  !/\bobsidian\b/i.test(description)
    ? pass("description does not contain 'Obsidian'")
    : fail("description contains 'Obsidian' (scanner Error) — rephrase, e.g. 'native Markdown editor'");
  manifest.minAppVersion
    ? pass("minAppVersion declared", String(manifest.minAppVersion))
    : fail("minAppVersion missing");
  manifest.authorUrl
    ? pass("authorUrl filled")
    : fail("authorUrl missing (add before submission)");
}

/* ---------- 3. versions.json ---------- */
section("versions.json");
const versions = readJson("versions.json");
if (!versions) {
  fail("versions.json is valid JSON");
} else if (manifest) {
  versions[manifest.version]
    ? pass(`versions.json maps ${manifest.version}`, `-> ${versions[manifest.version]}`)
    : fail(`versions.json missing mapping for ${manifest.version}`);
  if (versions[manifest.version] !== manifest.minAppVersion) {
    fail(
      `versions.json["${manifest.version}"] equals manifest.minAppVersion`,
      `versions ${versions[manifest.version]} vs manifest ${manifest.minAppVersion}`,
    );
  } else {
    pass(`versions.json["${manifest.version}"] equals manifest.minAppVersion`, String(manifest.minAppVersion));
  }
  if (explicitTag) {
    const expectedTag = String(manifest.version);
    explicitTag === expectedTag
      ? pass("release tag matches manifest.version exactly", explicitTag)
      : fail("release tag matches manifest.version exactly", `tag ${explicitTag}, expected ${expectedTag}`);
  } else {
    console.log("  SKIP  no release tag in context (pass --tag X.Y.Z on a tagged release)");
  }
  // Obsidian expects the Release tag to equal manifest.version (no `v`
  // prefix). Legacy `vX.Y.Z` tags and tags imported from an upstream remote
  // (`refs/remotes/upstream-*/tags/*`) are not Omni Office release tags.
  try {
    const localTags = execSync("git tag -l", { cwd: root, encoding: "utf8", shell: true })
      .split(/\r?\n/)
      .map((s) => s.trim())
      .filter(Boolean);
    const stray = [];
    const ignoredUpstream = [];
    for (const tag of localTags) {
      // Omni Office release namespace: bare `X.Y.Z`.
      if (/^\d+\.\d+\.\d+$/.test(tag)) continue;
      // Legacy pre-1.0 Omni Office tags used a `v` prefix; they do not collide
      // with the bare `X.Y.Z` release namespace.
      if (/^v\d+\.\d+\.\d+$/.test(tag)) continue;
      let fromUpstream = false;
      if (/^[0-9A-Za-z._-]+$/.test(tag)) {
        try {
          const branches = execFileSync(
            "git",
            ["branch", "-r", "--contains", `refs/tags/${tag}`],
            { cwd: root, encoding: "utf8" },
          );
          fromUpstream = /^\s*upstream-[^/\s]+\//m.test(branches);
        } catch {
          fromUpstream = false;
        }
      }
      if (fromUpstream) ignoredUpstream.push(tag);
      else stray.push(tag);
    }
    stray.length === 0
      ? pass(
          "local tags stay in the X.Y.Z release namespace",
          ignoredUpstream.length
            ? `ignored ${ignoredUpstream.length} upstream-imported tag(s)`
            : "",
        )
      : fail("local tags outside X.Y.Z namespace", stray.slice(0, 8).join(", "));
  } catch {
    console.log("  SKIP  local tag namespace check (git unavailable)");
  }
}

/* ---------- 3b. Bundled third-party license materials ---------- */
section("Third-party licenses");
const noticesText = existsSync(join(root, "THIRD_PARTY_NOTICES.md"))
  ? readFileSync(join(root, "THIRD_PARTY_NOTICES.md"), "utf8")
  : "";
const licensesText = existsSync(join(root, "THIRD_PARTY_LICENSES.md"))
  ? readFileSync(join(root, "THIRD_PARTY_LICENSES.md"), "utf8")
  : "";
if (readJson("package.json")?.dependencies?.hyperformula === "3.5.0" && readJson("package.json")?.license === "GPL-3.0-only" && noticesText.includes("hyperformula@3.5.0")) pass("GPLv3 formula runtime pin and notice");
else fail("HyperFormula version, notice or project license");
if (!licensesText) {
  fail("THIRD_PARTY_LICENSES.md exists", "run: node scripts/licenses.mjs");
} else {
  pass("THIRD_PARTY_LICENSES.md exists", `${licensesText.length} bytes`);
  for (const requirement of [
    ["HyperFormula GPLv3 only", /## hyperformula 3\.5\.0[\s\S]*?Declared license: `GPL-3.0-only`/],
    ["Chevrotain", /## chevrotain 6\.5\.0/],
    ["regexp-to-ast", /## regexp-to-ast 0\.4\.0/],
    ["tiny-emitter", /## tiny-emitter 2\.1\.0/],
    ["Adobe CMap license", /Adobe Systems Incorporated/],
    ["BSD 3-Clause CMap conditions", /Redistributions of source code must retain/],
    ["pako license", /pako/i],
    ["pdf-lib", /pdf-lib/],
    ["jszip", /jszip/i],
    ["ProseMirror", /prosemirror/i],
  ]) {
    const [label, pattern] = requirement;
    pattern.test(licensesText)
      ? pass(`licenses include ${label}`)
      : fail(`licenses missing ${label}`, "regenerate with scripts/licenses.mjs after npm install");
  }
  if (!/THIRD_PARTY_LICENSES\.md/.test(noticesText)) {
    fail("THIRD_PARTY_NOTICES.md references THIRD_PARTY_LICENSES.md");
  } else {
    pass("THIRD_PARTY_NOTICES.md references THIRD_PARTY_LICENSES.md");
  }
}
const releaseWorkflowText = existsSync(join(root, ".github", "workflows", "release.yml"))
  ? readFileSync(join(root, ".github", "workflows", "release.yml"), "utf8")
  : "";
/THIRD_PARTY_LICENSES\.md/.test(releaseWorkflowText)
  ? pass("release workflow publishes license materials")
  : fail("release workflow must attach THIRD_PARTY_LICENSES.md");

/* ---------- 4. package.json dependency rules ---------- */
section("package.json dependencies");
const pkg = readJson("package.json");
if (!pkg) {
  fail("package.json is valid JSON");
} else {
  const allDeps = { ...(pkg.dependencies ?? {}), ...(pkg.devDependencies ?? {}) };
  for (const banned of ["builtin-modules", "eslint-plugin-import"]) {
    banned in allDeps
      ? fail(`banned dependency '${banned}'`, "use node:module / transitive instead")
      : pass(`no banned dependency '${banned}'`);
  }
  for (const script of ["lint", "typecheck", "test", "build"]) {
    pkg.scripts?.[script]
      ? pass(`npm script '${script}' present`)
      : fail(`npm script '${script}' missing`);
  }
  const eslintCfg = ["eslint.config.mjs", "eslint.config.js"]
    .find((f) => existsSync(join(root, f)));
  if (eslintCfg) {
    const text = readFileSync(join(root, eslintCfg), "utf8");
    text.includes("obsidianmd.configs.recommended")
      ? pass("eslint config uses obsidianmd.configs.recommended", eslintCfg)
      : fail("eslint config does not spread obsidianmd.configs.recommended");
    /\beslint\s+src\b/.test(JSON.stringify(pkg.scripts ?? {}))
      ? fail("lint script scoped to src only — package.json/manifest checks are skipped; use 'eslint .'")
      : pass("lint script not scoped to src only");
  } else {
    fail("eslint.config.mjs missing — community scanner rules not replicated locally");
  }
  // obsidian's npm package peer-pins @codemirror/* to EXACT versions. A caret
  // range on the same package resolves past the pin once a new CM release
  // lands, and CI `npm ci` fails ERESOLVE while local builds stay green.
  const obsidianPkgPath = join(root, "node_modules", "obsidian", "package.json");
  if (existsSync(obsidianPkgPath)) {
    const peers = JSON.parse(readFileSync(obsidianPkgPath, "utf8")).peerDependencies ?? {};
    for (const [name, pinned] of Object.entries(peers)) {
      const declared = pkg.dependencies?.[name];
      if (declared === undefined) continue; // not a direct dep: obsidian resolves it itself
      declared === pinned
        ? pass(`${name} exact-pinned to obsidian peer`, `${pinned}`)
        : fail(`${name} does not match obsidian's exact peer pin`, `declared ${declared}, obsidian pins ${pinned}`);
    }
  }
}

/* ---------- 5. README screenshot links (zero dead links) ---------- */
section("README screenshot links");
let checkedImages = 0;
let deadImages = 0;
for (const readme of ["README.md", "README.zh-CN.md"]) {
  if (!existsSync(join(root, readme))) continue;
  const text = readFileSync(join(root, readme), "utf8");
  const images = [
    ...text.matchAll(/!\[[^\]]*\]\(([^)]+)\)/g),
    ...text.matchAll(/<(?:img|source)\b[^>]*?\s(?:src|srcset)=["']([^"']+)["']/gi),
  ];
  for (const match of images) {
    // Validate this repository's raw main-branch images against the checkout.
    const target = match[1].split(/\s+/)[0].replace(
      /^https:\/\/raw\.githubusercontent\.com\/LuneVoilee\/obsidian-omni-office\/main\//i, "",
    );
    if (/^https?:\/\//i.test(target)) continue;
    checkedImages++;
    if (!existsSync(resolve(root, target))) {
      deadImages++;
      fail(`${readme} dead image link`, target);
    }
  }
}
checkedImages && deadImages === 0
  ? pass("all README image links resolve", `${checkedImages} images`)
  : !checkedImages
    ? fail("README contains no screenshots", "see README spec — screenshots before Features")
    : null;

/* ---------- 5b. README has a user-facing install path ---------- */
// Directory reviews reject "npm install && npm run build" as the only
// Installation section: store/manual users get no instructions. Require a
// release-download or plugins/<id> path, not just a build-from-source recipe.
section("README install path");
const readmeText = existsSync(join(root, "README.md"))
  ? readFileSync(join(root, "README.md"), "utf8")
  : "";
const installBlock = readmeText.split(/^##\s+.*[Ii]nstall.*$/m)[1]?.split(/^##\s/m)[0] ?? "";
if (!installBlock) {
  fail("README has no Installation section");
} else {
  const userPath = /releases\/(latest|download)|\.obsidian[\\/]plugins[\\/]|Community plugins|community plugin store|Browse community/i.test(installBlock);
  userPath
    ? pass("Installation offers a user-facing path (store / release files)")
    : fail("Installation only builds from source", "add store path and release three-file manual install (common rejection)");
}

/* ---------- 6. CI release workflow with attestation ---------- */
section("Release workflow");
const wfDir = join(root, ".github", "workflows");
let attested = false;
if (existsSync(wfDir)) {
  for (const f of readdirSync(wfDir)) {
    const text = readFileSync(join(wfDir, f), "utf8");
    if (/attest-build-provenance/.test(text)) attested = true;
  }
}
attested
  ? pass("release workflow has artifact attestation")
  : fail("no workflow with actions/attest-build-provenance (scanner Recommendation)");

/* ---------- 7. Build/test pipeline ---------- */
section("Build & test pipeline");
function run(label, command) {
  try {
    // execSync uses a shell, which resolves npm/npm.cmd on both Windows and
    // POSIX; execFileSync("npm", ...) fails with ENOENT on Windows.
    const output = execSync(command, {
      cwd: root,
      stdio: ["ignore", "pipe", "pipe"],
      encoding: "utf8",
      shell: true,
      maxBuffer: 32 * 1024 * 1024,
    });
    pass(label);
    // Never hide lint warnings behind a green PASS line: surface the tool's
    // own summary (e.g. "✖ 58 problems (0 errors, 58 warnings)") and count it.
    const combined = String(output ?? "");
    const summary = combined
      .split(/\r?\n/)
      .filter((line) => /problem|warning|✖|⚠/.test(line))
      .slice(-4);
    if (summary.length) {
      for (const line of summary) console.log(`        ${line.trim()}`);
      // Match the eslint summary line only, not the `line:column  warning`
      // entries (whose column number would otherwise be mistaken for a count).
      const count =
        /✖\s+\d+\s+problems?\s*\(\s*\d+\s+errors?,\s*(\d+)\s+warnings?\s*\)/.exec(combined) ??
        /(\d+)\s+warnings?\s+potentially fixable/.exec(combined);
      if (count) warnings.push(`${label}: ${count[1]} warnings`);
    }
  } catch (e) {
    const out = `${e.stdout ?? ""}${e.stderr ?? ""}`.trim().split("\n").slice(-12).join("\n");
    fail(label, out || "command failed");
  }
}
if (skipPipeline) {
  console.log("  SKIP  project pipeline checks (--skip-pipeline)");
} else {
  // CI parity: the release workflow runs `npm ci` from scratch. A local
  // `npm run build` reuses the existing node_modules and will not surface an
  // ERESOLVE peer conflict (obsidian pins @codemirror/* to EXACT peer versions;
  // caret direct deps can drift above them and break CI only). --dry-run
  // resolves without touching node_modules.
  if (existsSync(join(root, "package-lock.json"))) {
    run("npm ci --dry-run (CI install parity)", "npm ci --dry-run");
  } else {
    fail("package-lock.json missing", "CI npm ci will fail — commit the lockfile");
  }
  if (pkg?.scripts?.lint) run("npm run lint", "npm run lint");
  if (pkg?.scripts?.typecheck) run("npm run typecheck", "npm run typecheck");
  if (pkg?.scripts?.test) run("npm test", "npm test");
  if (pkg?.scripts?.build) run("npm run build", "npm run build");
}

/* ---------- 8. Clean working tree (before tagging) ---------- */
section("Git state");
if (skipGitClean) {
  console.log("  SKIP  git clean check (--skip-git-clean)");
} else {
  try {
    const status = execSync("git status --porcelain", {
      cwd: root, stdio: "pipe", encoding: "utf8", shell: true,
    }).trim();
    status === ""
      ? pass("working tree clean")
      : fail("working tree has uncommitted changes — commit before tagging", status.split("\n").slice(0, 8).join(", "));
  } catch (e) {
    fail("git status check", "not a git repository or git unavailable");
  }
}

/* ---------- Summary ---------- */
console.log(`\n===== Preflight result: ${passes.length} passed, ${failures.length} failed =====`);
if (warnings.length) {
  console.log("\nWarnings (non-blocking, shown for review):");
  for (const w of warnings) console.log("  - " + w);
}
if (failures.length) {
  console.log("\nFailures:");
  for (const f of failures) console.log("  - " + f);
  console.log("\nDo NOT tag or publish until every failure is fixed. No suppressions.");
  process.exit(1);
}
console.log(
  `All structural checks passed${warnings.length ? ` with ${warnings.length} warning group(s) listed above` : ""}. ` +
    "Local gate only: publish a GitHub Release on the bare X.Y.Z tag from the default branch so the Obsidian community directory can discover the plugin.",
);
