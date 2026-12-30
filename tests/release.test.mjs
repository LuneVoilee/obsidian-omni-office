import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";
import { spawnSync } from "node:child_process";
import { fileURLToPath } from "node:url";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const read = (rel) => fs.readFileSync(path.join(root, rel), "utf8");

test("THIRD_PARTY_LICENSES.md carries complete license texts for every bundled dependency", () => {
  const licensesPath = path.join(root, "THIRD_PARTY_LICENSES.md");
  assert.equal(fs.existsSync(licensesPath), true, "THIRD_PARTY_LICENSES.md is generated");
  const licenses = read("THIRD_PARTY_LICENSES.md");
  const notices = read("THIRD_PARTY_NOTICES.md");

  assert.equal(/none found|no license file|TODO|FIXME/i.test(licenses), false, "no missing license placeholders");
  assert.match(licenses, /## 1\. Runtime bundle packages/);
  for (const pkg of [
    "hyperformula", "chevrotain", "tiny-emitter", "regexp-to-ast",
    "jszip",
    "pdf-lib",
    "@pdf-lib/standard-fonts",
    "@pdf-lib/upng",
    "pako",
    "prosemirror-commands",
    "prosemirror-history",
    "prosemirror-inputrules",
    "prosemirror-keymap",
    "prosemirror-model",
    "prosemirror-schema-list",
    "prosemirror-state",
    "prosemirror-transform",
    "prosemirror-view",
    "orderedmap",
    "rope-sequence",
    "tslib",
    "w3c-keyname",
  ]) {
    assert.ok(licenses.includes(`## ${pkg} `), `license section for ${pkg}`);
  }
  assert.match(licenses, /SheetJS LLC/);
  assert.match(licenses, /## hyperformula 3\.5\.0/);
  assert.match(licenses, /Permission is hereby granted, free of charge/, "MIT license text present");
  assert.match(licenses, /Redistributions of source code must retain/, "BSD 3-Clause text present");
  assert.match(licenses, /GNU GENERAL PUBLIC LICENSE/, "GPL text present");
  assert.match(licenses, /Adobe CMap resources/, "Adobe CMap notice present");
  assert.match(licenses, /pdf\.js|pdfjs-dist/, "pdf.js reference license present");
  assert.match(notices, /THIRD_PARTY_LICENSES\.md/, "notices point at the full license file");
});

test("release workflow only ships from version tags and publishes runtime + compliance files", () => {
  const wf = read(".github/workflows/release.yml");
  assert.match(
    wf,
    /on:\s*\n\s*push:\s*\n\s*tags:[\s\S]*?-\s*"\[0-9\]\*\.\[0-9\]\*\.\[0-9\]\*"/,
    "triggered by bare X.Y.Z tags",
  );
  assert.equal(
    /expectedTag\s*=\s*`v\$\{manifest\.version\}`/.test(wf),
    false,
    "release tag must not carry a v prefix",
  );
  assert.equal(/^\s*branches:/m.test(wf), false, "branch pushes must not trigger a release");
  for (const artifact of [
    "THIRD_PARTY_NOTICES.md",
    "THIRD_PARTY_LICENSES.md",
    "LICENSE",
    "main.js",
    "manifest.json",
    "styles.css",
  ]) {
    assert.ok(wf.includes(artifact), `release workflow references ${artifact}`);
  }
  assert.match(wf, /preflight\.mjs --skip-git-clean --tag/, "preflight runs with the release tag");
  assert.match(wf, /merge-base --is-ancestor/, "release commit must be reachable from the default branch");
  assert.match(wf, /manifest\.version/, "manifest version validated against tag and default branch");
  assert.match(wf, /attest-build-provenance/, "artifact attestation present");
});

test("manifest, package.json and versions.json stay consistent for release", () => {
  const manifest = JSON.parse(read("manifest.json"));
  const versions = JSON.parse(read("versions.json"));
  const pkg = JSON.parse(read("package.json"));
  assert.equal(manifest.id, "omni-office");
  assert.equal(manifest.version, pkg.version);
  const lock = JSON.parse(read("package-lock.json"));
  assert.equal(lock.version, manifest.version);
  assert.equal(lock.packages[""].version, manifest.version);
  assert.match(manifest.version, /^\d+\.\d+\.\d+$/);
  assert.equal(versions[manifest.version], manifest.minAppVersion);
  assert.match(manifest.minAppVersion, /^\d+\.\d+\.\d+$/);
  assert.equal(/\bobsidian\b/i.test(manifest.description), false);
  assert.ok(manifest.authorUrl, "authorUrl is filled");
  // Obsidian community directory requires tag === manifest.version (no prefix).
});

test("preflight --tag rejects v-prefixed/mismatched tags and accepts manifest.version", () => {
  const manifest = JSON.parse(read("manifest.json"));
  const expected = String(manifest.version);
  const wrong = `v${manifest.version}`;
  const run = (tag) =>
    spawnSync(
      process.execPath,
      ["scripts/preflight.mjs", "--skip-git-clean", "--skip-pipeline", "--tag", tag],
      { cwd: root, encoding: "utf8" },
    );

  const failed = run(wrong);
  assert.equal(failed.status, 1, `wrong tag must fail:\n${failed.stdout}${failed.stderr}`);
  assert.match(failed.stdout, /FAIL  release tag matches manifest\.version exactly/);
  assert.ok(failed.stdout.includes(wrong), "failure names the mismatched tag");

  const passed = run(expected);
  assert.equal(passed.status, 0, `expected tag ${expected} must pass:\n${passed.stdout}${passed.stderr}`);
  assert.match(passed.stdout, /PASS  release tag matches manifest\.version exactly/);
  assert.match(passed.stdout, /PASS  local tags stay in the X\.Y\.Z release namespace/);
  assert.match(passed.stdout, /PASS  THIRD_PARTY_LICENSES\.md exists/);
  // A green local gate must not claim that GitHub Release / directory listing succeeded.
  assert.doesNotMatch(passed.stdout, /Safe to commit\/tag\/publish/);
  assert.match(passed.stdout, /Local gate only/);
  assert.match(passed.stdout, /community directory/);
});

test("release workflow only passes --tag to preflight on tag refs (manual branch dispatch)", () => {
  const wf = read(".github/workflows/release.yml");
  assert.match(
    wf,
    /if \[\[ "\$\{GITHUB_REF\}" == refs\/tags\/\* \]\]; then\s*\n\s*node scripts\/preflight\.mjs --skip-git-clean --tag "\$\{GITHUB_REF_NAME\}"\s*\n\s*else\s*\n\s*node scripts\/preflight\.mjs --skip-git-clean\s*\n\s*fi/,
    "quality gate branches on refs/tags/* and omits --tag on branch refs",
  );

  const manifest = JSON.parse(read("manifest.json"));
  const run = (args, env) =>
    spawnSync(
      process.execPath,
      ["scripts/preflight.mjs", "--skip-git-clean", "--skip-pipeline", ...args],
      {
        cwd: root,
        encoding: "utf8",
        env: { ...process.env, ...env },
      },
    );

  // Simulate workflow_dispatch on a release branch (P2-01).
  const branchEnv = { GITHUB_REF: "refs/heads/release/v1.0.0", GITHUB_REF_NAME: "release/v1.0.0" };
  const branchRun = run([], branchEnv);
  assert.equal(branchRun.status, 0, `branch dispatch without --tag must pass:\n${branchRun.stdout}${branchRun.stderr}`);
  assert.doesNotMatch(branchRun.stdout, /FAIL  release tag matches manifest\.version exactly/);

  // The old unconditional --tag "${GITHUB_REF_NAME}" is what broke manual dispatch.
  const legacyRun = run(["--tag", branchEnv.GITHUB_REF_NAME], branchEnv);
  assert.equal(legacyRun.status, 1, "branch name passed as --tag still fails as expected");
  assert.match(legacyRun.stdout, /FAIL  release tag matches manifest\.version exactly/);

  // Tag ref auto-detection via GITHUB_REF also validates manifest.version when --tag is omitted.
  const tagRun = run([], { GITHUB_REF: `refs/tags/${manifest.version}`, GITHUB_REF_NAME: manifest.version });
  assert.equal(tagRun.status, 0, `tag ref auto-detected tag must pass:\n${tagRun.stdout}${tagRun.stderr}`);
  assert.match(tagRun.stdout, /PASS  release tag matches manifest\.version exactly/);
});

test('CI and release export a Linux browser path before preflight', () => {
  for (const name of ['ci', 'release']) {
    const wf = read(`.github/workflows/${name}.yml`);
    const probe = wf.indexOf('command -v google-chrome');
    const exported = wf.indexOf('echo "CHROME_PATH=$browser" >> "$GITHUB_ENV"');
    assert.ok(probe >= 0 && exported > probe && exported < wf.indexOf('node scripts/preflight.mjs'), name);
    assert.match(wf, /command -v chromium\b/);
  }
});
