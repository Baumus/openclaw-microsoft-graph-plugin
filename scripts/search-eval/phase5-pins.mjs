import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { digest } from "./phase5-corpus.mjs";

export function stageArchive(source, directory) {
  const path = join(directory, "candidate.tgz");
  const bytes = readFileSync(source);
  const hash = digest(bytes);
  writeFileSync(path, bytes, { flag: "wx", mode: 0o600 });
  return { path, hash, verify() {
    assert.equal(digest(readFileSync(path)), hash, "staged archive changed");
  } };
}

// Trusted npm pack output only. Inspect the same private copy npm will install.
export function checkArchiveEntries(path) {
  const read = (...args) => execFileSync("tar", args, { encoding: "utf8", maxBuffer: 1024 * 1024,
    env: { PATH: process.env.PATH, LC_ALL: "C" } });
  const entries = read("-tzf", path).trimEnd().split("\n");
  assert(entries.every(name => name.startsWith("package/") && !name.includes("\\") &&
    name.split("/").every(p => p && p !== "." && p !== "..")), "unsafe package entry");
  assert.equal(new Set(entries).size, entries.length, "duplicate package entry");
  assert(read("-tvzf", path).trimEnd().split("\n").every(line => line.startsWith("-")), "not a regular file");
  assert(!entries.some(name => /\.onnx$|^package\/dist\/onedrive-(semantic|integrity-worker)/.test(name)),
    "unexpected model runtime");
  function required(name) {
    assert(entries.includes("package/" + name), "missing package entry: " + name);
  }
  required("package.json");
  required("openclaw.plugin.json");
  required("dist/index.js");
  const json = name => JSON.parse(read("-xOzf", path, "package/" + name));
  const pkg = json("package.json");
  const current = JSON.parse(readFileSync(new URL("../../package.json", import.meta.url)));
  assert.equal(pkg.name, current.name);
  assert.equal(pkg.main, "./dist/index.js");
  assert.deepEqual(pkg.dependencies, current.dependencies, "offline dependency mismatch");
  const { controlUi } = json("openclaw.plugin.json");
  assert.match(controlUi.entry, /^dist\/control-ui\/[a-f0-9]{64}\/index\.js$/);
  required(controlUi.entry);
  for (const style of controlUi.styles ?? []) required(style);
  return pkg;
}
