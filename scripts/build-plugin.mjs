// Different host SDKs can emit different content-addressed UI entries.
// Retire only the unchanged previous output, never sweep the output tree.
import { execFileSync } from "node:child_process";
import { existsSync, readFileSync, realpathSync, unlinkSync } from "node:fs";
import { resolve } from "node:path";

function entry() {
  const path = JSON.parse(readFileSync("openclaw.plugin.json", "utf8")).controlUi?.entry;
  if (!path || !/^dist\/control-ui\/[a-f0-9]{64}\/index\.js$/.test(path)) throw Error("invalid UI entry");
  if (existsSync(path) && realpathSync(path) !== resolve(path)) throw Error("linked UI output");
  return path;
}
const old = entry();
const before = existsSync(old) ? readFileSync(old) : null;
execFileSync("openclaw", ["plugins", "build", "--root", ".", "--entry", "./dist/index.js"], { stdio: "inherit" });
const current = entry();
if (!readFileSync(current).length) throw Error("empty UI output");
if (before && old !== current && existsSync(old)) {
  if (realpathSync(old) !== resolve(old) || !readFileSync(old).equals(before)) throw Error("previous UI output changed");
  unlinkSync(old);
}
