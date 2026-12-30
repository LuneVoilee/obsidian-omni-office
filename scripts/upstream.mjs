#!/usr/bin/env node
/**
 * Upstream sync helper for the Office Suite engine subtree.
 *
 * Commands:
 *   node scripts/upstream.mjs fetch                       Fetch the upstream remote + tags
 *   node scripts/upstream.mjs status [--no-fetch]         Show unmerged upstream commits
 *   node scripts/upstream.mjs pull [branch]               git subtree pull (merge all new commits)
 *   node scripts/upstream.mjs pick <sha>                  Merge ONLY one specific upstream commit
 *
 * Only `office-suite` is tracked; Any Viewer was removed in v1.0.0.
 */
import { execFileSync } from "node:child_process";
import { resolve } from "node:path";
import { fileURLToPath } from "node:url";

const root = resolve(fileURLToPath(new URL(".", import.meta.url)), "..");
const UPSTREAM = {
  name: "office-suite",
  prefix: "vendor/office-suite",
  remote: "upstream-office-suite",
  branch: "main",
};

function git(...args) {
  return execFileSync("git", args, { cwd: root, encoding: "utf8", maxBuffer: 64 * 1024 * 1024 }).trim();
}
function gitBuffer(...args) {
  return execFileSync("git", args, { cwd: root, maxBuffer: 128 * 1024 * 1024 });
}

/** Accept an optional leading target name ("office-suite") before branch/sha. */
function dropTargetName(args) {
  if (args[0] === UPSTREAM.name) return args.slice(1);
  if (args[0] === "any-viewer") {
    console.error("Any Viewer was removed in v1.0.0; only the office-suite subtree is tracked.");
    process.exit(2);
  }
  return args;
}

const [cmd = "status", ...rawRest] = process.argv.slice(2);
const rest = dropTargetName(rawRest);

try {
  if (cmd === "fetch") {
    // Upstream tags are kept under an isolated namespace and never written to
    // refs/tags/*: the Omni Office release namespace (bare `X.Y.Z`) and the
    // upstream Office Suite tags (e.g. `1.0.0`, `2.2.1`) otherwise collide.
    const tagRefspec = `+refs/tags/*:refs/remotes/${UPSTREAM.remote}/tags/*`;
    const branchRefspec = `+refs/heads/*:refs/remotes/${UPSTREAM.remote}/*`;
    console.log(`$ git fetch ${UPSTREAM.remote} --no-tags ${branchRefspec} ${tagRefspec}`);
    execFileSync("git", ["fetch", UPSTREAM.remote, "--no-tags", branchRefspec, tagRefspec], {
      cwd: root,
      stdio: "inherit",
    });
    console.log(`Upstream tags are available as refs/remotes/${UPSTREAM.remote}/tags/<name>.`);
  } else if (cmd === "status") {
    if (!rest.includes("--no-fetch")) {
      execFileSync("node", [fileURLToPath(import.meta.url), "fetch"], { cwd: root, stdio: "inherit" });
    }
    const ref = `${UPSTREAM.remote}/${UPSTREAM.branch}`;
    const count = Number(git("rev-list", "--count", ref, "^HEAD"));
    const mergeBase = git("merge-base", "HEAD", ref);
    const localBase = git("log", "-1", "--format=%h %ad %s", "--date=short", mergeBase);
    console.log(`\n=== ${UPSTREAM.name} (${UPSTREAM.prefix}) ===`);
    console.log(`Unmerged commits on ${ref}: ${count}`);
    console.log(`Merged upstream base: ${localBase}`);
    if (count > 0) {
      const log = git("log", "--oneline", "-n", "20", ref, "^HEAD");
      console.log(`Commits not yet merged (showing up to 20):\n${log}`);
    }
    console.log(`\nMerge all new commits:   node scripts/upstream.mjs pull`);
    console.log(`Merge just ONE commit:  node scripts/upstream.mjs pick <sha>`);
    console.log(`(Upstream commits can be cherry-picked selectively because vendor/ files stay close to upstream.)`);
  } else if (cmd === "pull") {
    const branch = rest[0] || UPSTREAM.branch;
    console.log(`Pulling ${UPSTREAM.remote}/${branch} into ${UPSTREAM.prefix} ...`);
    execFileSync("git", ["subtree", "pull", "--prefix", UPSTREAM.prefix, UPSTREAM.remote, branch], {
      cwd: root,
      stdio: "inherit",
    });
    console.log("Subtree pull complete. Now run: npm run verify && npm run build");
  } else if (cmd === "pick") {
    const sha = rest[0];
    if (!sha) {
      console.error("Usage: node scripts/upstream.mjs pick <commit-sha>");
      process.exit(2);
    }
    const patch = gitBuffer("format-patch", "-1", sha, "--stdout");
    execFileSync("git", ["apply", "--3way", `--directory=${UPSTREAM.prefix}`], {
      cwd: root,
      input: patch,
      stdio: ["pipe", "inherit", "inherit"],
    });
    console.log(`Applied upstream commit ${sha} onto ${UPSTREAM.prefix}. Review with git status / git diff, then commit and run npm run verify.`);
  } else {
    console.error("Unknown command. Expected: fetch | status | pull | pick");
    process.exit(2);
  }
} catch (err) {
  console.error(err instanceof Error ? err.message : String(err));
  process.exit(1);
}
