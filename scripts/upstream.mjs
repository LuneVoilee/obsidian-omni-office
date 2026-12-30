#!/usr/bin/env node
/**
 * Upstream sync helper for the two git subtrees.
 *
 * Commands:
 *   node scripts/upstream.mjs fetch                       Fetch both upstream remotes + tags
 *   node scripts/upstream.mjs status [--no-fetch]         Show unmerged upstream commits per subtree
 *   node scripts/upstream.mjs pull <target> [branch]      git subtree pull (merge all new commits)
 *   node scripts/upstream.mjs pick <target> <sha>         Merge ONLY one specific upstream commit
 *
 * <target> is "any-viewer" or "office-suite".
 */
import { execFileSync } from "node:child_process";
import { resolve } from "node:path";
import { fileURLToPath } from "node:url";

const root = resolve(fileURLToPath(new URL(".", import.meta.url)), "..");
const UPSTREAMS = {
  "any-viewer": { prefix: "vendor/any-viewer", remote: "upstream-any-viewer", branch: "main" },
  "office-suite": { prefix: "vendor/office-suite", remote: "upstream-office-suite", branch: "main" },
};

function git(...args) {
  return execFileSync("git", args, { cwd: root, encoding: "utf8", maxBuffer: 64 * 1024 * 1024 }).trim();
}
function gitBuffer(...args) {
  return execFileSync("git", args, { cwd: root, maxBuffer: 128 * 1024 * 1024 });
}

function getTarget(name) {
  if (!UPSTREAMS[name]) {
    console.error(`Unknown target "${name ?? ""}". Expected one of: ${Object.keys(UPSTREAMS).join(", ")}`);
    process.exit(2);
  }
  return UPSTREAMS[name];
}

const [cmd = "status", ...rest] = process.argv.slice(2);

try {
  if (cmd === "fetch") {
    for (const u of Object.values(UPSTREAMS)) {
      console.log(`$ git fetch ${u.remote} --tags`);
      execFileSync("git", ["fetch", u.remote, "--tags"], { cwd: root, stdio: "inherit" });
    }
  } else if (cmd === "status") {
    if (!rest.includes("--no-fetch")) {
      execFileSync("node", [fileURLToPath(import.meta.url), "fetch"], { cwd: root, stdio: "inherit" });
    }
    for (const [name, u] of Object.entries(UPSTREAMS)) {
      const ref = `${u.remote}/${u.branch}`;
      const count = Number(git("rev-list", "--count", ref, "^HEAD"));
      const mergeBase = git("merge-base", "HEAD", ref);
      const localBase = git("log", "-1", "--format=%h %ad %s", "--date=short", mergeBase);
      console.log(`\n=== ${name} (${u.prefix}) ===`);
      console.log(`Unmerged commits on ${ref}: ${count}`);
      console.log(`Merged upstream base: ${localBase}`);
      if (count > 0) {
        const log = git("log", "--oneline", "-n", "20", ref, "^HEAD");
        console.log(`Commits not yet merged (showing up to 20):\n${log}`);
      }
    }
    console.log(`\nMerge all new commits of one subtree:  node scripts/upstream.mjs pull <target>`);
    console.log(`Merge just ONE upstream commit:        node scripts/upstream.mjs pick <target> <sha>`);
    console.log(`(Upstream commits can be cherry-picked selectively because vendor/ files are kept unmodified.)`);
  } else if (cmd === "pull") {
    const u = getTarget(rest[0]);
    const branch = rest[1] || u.branch;
    console.log(`Pulling ${u.remote}/${branch} into ${u.prefix} ...`);
    execFileSync("git", ["subtree", "pull", "--prefix", u.prefix, `${u.remote}`, branch], { cwd: root, stdio: "inherit" });
    console.log("Subtree pull complete. Now run: npm run verify && npm run build");
  } else if (cmd === "pick") {
    const u = getTarget(rest[0]);
    const sha = rest[1];
    if (!sha) {
      console.error("Usage: node scripts/upstream.mjs pick <any-viewer|office-suite> <commit-sha>");
      process.exit(2);
    }
    const patch = gitBuffer("format-patch", "-1", sha, "--stdout");
    execFileSync("git", ["apply", "--3way", `--directory=${u.prefix}`], { cwd: root, input: patch, stdio: ["pipe", "inherit", "inherit"] });
    console.log(`Applied upstream commit ${sha} onto ${u.prefix}. Review with git status / git diff, then commit and run npm run verify.`);
  } else {
    console.error("Unknown command. Expected: fetch | status | pull | pick");
    process.exit(2);
  }
} catch (err) {
  console.error(err instanceof Error ? err.message : String(err));
  process.exit(1);
}
