import { execFileSync } from "node:child_process";
import { existsSync, lstatSync, mkdirSync, mkdtempSync, readdirSync, readFileSync, rmSync, symlinkSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";

function artifacts(root) {
  const files = new Map();
  function visit(path) {
    const absolute = join(root, path);
    const stat = lstatSync(absolute);
    if (stat.isFile()) files.set(path, readFileSync(absolute));
    else if (stat.isDirectory()) {
      for (const name of readdirSync(absolute)) visit(path + "/" + name);
    } else throw Error("not a regular artifact: " + JSON.stringify(path));
  }
  visit("package.json");
  visit("openclaw.plugin.json");
  if (existsSync(join(root, "dist"))) visit("dist");
  return files;
}

function compare(label, expected, actual) {
  const differences = [];
  for (const [path, bytes] of expected) {
    if (!actual.has(path)) differences.push(["missing", path]);
    else if (!bytes.equals(actual.get(path))) differences.push(["altered", path]);
  }
  for (const path of actual.keys()) {
    if (!expected.has(path)) differences.push(["stale", path]);
  }
  if (differences.length) throw Error(label + ": " + JSON.stringify(differences));
}

const commit = execFileSync("git", ["rev-parse", "--verify", "HEAD"], { encoding: "utf8" }).trim();
const temp = mkdtempSync(join(tmpdir(), "graph-artifacts-"));
try {
  const archive = join(temp, "source.tar");
  execFileSync("git", ["archive", "--format=tar", "--output", archive, commit]);
  function checkout(name) {
    const cwd = join(temp, name);
    mkdirSync(cwd);
    execFileSync("tar", ["-xf", archive, "-C", cwd]);
    return cwd;
  }
  const first = checkout("first");
  const second = checkout("second");
  const committed = artifacts(first);
  // Never borrow a stable-host installation or run install hooks.
  execFileSync("npm", ["ci", "--offline", "--ignore-scripts", "--no-audit", "--no-fund"],
    { cwd: first, stdio: "inherit" });
  symlinkSync(join(first, "node_modules"), join(second, "node_modules"), "dir");
  function rebuild(cwd) {
    rmSync(join(cwd, "dist"), { recursive: true, force: true });
    execFileSync("npm", ["run", "plugin:build"], { cwd, stdio: "inherit" });
    return artifacts(cwd);
  }
  const rebuilt = rebuild(first);
  compare("second build vs first", rebuilt, rebuild(second));
  compare("committed vs rebuilt", rebuilt, committed);
  console.log(commit + ": two clean builds match all " + rebuilt.size + " committed artifacts");
} finally {
  rmSync(temp, { recursive: true, force: true });
}
