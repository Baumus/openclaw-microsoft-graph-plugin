// Different host SDKs can emit different content-addressed UI entries.
// Retire only the unchanged previous output, never sweep the output tree.
import { execFileSync } from "node:child_process";
import { existsSync, readFileSync, realpathSync, unlinkSync } from "node:fs";
import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { resolve } from "node:path";

function entry() {
  const path = JSON.parse(readFileSync("openclaw.plugin.json", "utf8")).controlUi?.entry;
  if (!path || !/^dist\/control-ui\/[a-f0-9]{64}\/index\.js$/.test(path)) throw Error("invalid UI entry");
  if (existsSync(path) && realpathSync(path) !== resolve(path)) throw Error("linked UI output");
  return path;
}
// The lockfile CLI may be older than the operator's Gateway. Never use its state.
function runCli(args) {
  const home = mkdtempSync(resolve(tmpdir(), "graph-build-"));
  try {
    const state = resolve(home, "state");
    const env = {
      PATH: process.env.PATH, HOME: home, OPENCLAW_HOME: home,
      OPENCLAW_STATE_DIR: state, OPENCLAW_CONFIG_PATH: resolve(state, "openclaw.json"),
      XDG_CACHE_HOME: resolve(home, "cache"), XDG_CONFIG_HOME: resolve(home, "config"),
    };
    execFileSync("openclaw", ["plugins", ...args, "--root", ".", "--entry", "./dist/index.js"],
      { stdio: "inherit", env });
  } finally {
    rmSync(home, { recursive: true, force: true });
  }
}

function build() {
  const old = entry();
  const before = existsSync(old) ? readFileSync(old) : null;
  runCli(["build"]);
  const current = entry();
  if (!readFileSync(current).length) throw Error("empty UI output");
  if (before && old !== current && existsSync(old)) {
    if (realpathSync(old) !== resolve(old) || !readFileSync(old).equals(before)) throw Error("previous UI output changed");
    unlinkSync(old);
  }
}

switch (process.argv[2]) {
  case undefined: build(); break;
  case "check": runCli(["build", "--check"]); break;
  case "validate": runCli(["validate", "--json"]); break;
  default: throw Error("unknown build operation");
}
