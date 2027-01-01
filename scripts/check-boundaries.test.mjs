import { spawnSync } from "node:child_process";
import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";
import { afterEach, expect, it } from "vitest";
import { check } from "./check-boundaries.mjs";

let root;
afterEach(() => {
  if (root) rmSync(root, { recursive: true, force: true });
});

function fixture(files, accepted = []) {
  root = mkdtempSync(join(tmpdir(), "module-boundaries-"));
  writeFileSync(join(root, "tsconfig.json"), JSON.stringify({
    compilerOptions: { module: "NodeNext", paths: { "@core/*": ["./src/*"] } },
  }));
  for (const [file, text] of Object.entries(files)) {
    const path = join(root, "src", file);
    mkdirSync(join(path, ".."), { recursive: true });
    writeFileSync(path, text);
  }
  return check(root, new Map(accepted.map(key => [key, "fixture"])));
}

it("resolves aliases and distinguishes type, runtime and test references", () => {
  const { errors, edges } = fixture({
    "index.ts": 'export { value, type T } from "@core/domain.js";',
    "domain.ts": 'export type T = number; export const value = 1;',
    "types.ts": 'export { type T } from "./domain.js";',
    "entry.test.ts": 'import "./index.js"; import type { T } from "./domain.js";',
    "fixtures/setup.ts": 'import("../index.js");',
  });
  expect(errors).toEqual([]);
  expect([...edges.keys()].sort()).toEqual([
    "runtime src/index.ts -> src/domain.ts",
    "test-runtime src/entry.test.ts -> src/index.ts",
    "test-runtime src/fixtures/setup.ts -> src/index.ts",
    "test-type src/entry.test.ts -> src/domain.ts",
    "type src/types.ts -> src/domain.ts",
  ]);
});

it.each([
  ['import "@core/index.js";', "runtime"],
  ['export * from "./index.js";', "runtime"],
  ['import(`./index.js`);', "runtime"],
  ['type T = import("./index.js").T;', "type"],
])("rejects a domain dependency on registration: %s", (source, kind) => {
  expect(fixture({ "domain/mail.ts": source.replace("./index", "../index"), "index.ts": "export type T = string;" }).errors)
    .toEqual(["new forbidden " + kind + " src/domain/mail.ts -> src/index.ts"]);
});

it("rejects decision-to-adapter, host storage and production-to-test edges", () => {
  expect(fixture({
    "policy.ts": 'import "./graph.js"; import "node:fs";',
    "graph.ts": 'import "./graph.test.js";',
    "graph.test.ts": "",
  }).errors).toEqual([
    "new forbidden runtime src/graph.ts -> src/graph.test.ts",
    "new forbidden runtime src/policy.ts -> node:fs",
    "new forbidden runtime src/policy.ts -> src/graph.ts",
  ]);
});

const loop = [
  "runtime-cycle runtime src/a.ts -> src/b.ts",
  "runtime-cycle runtime src/b.ts -> src/a.ts",
];

it("rejects a new cycle", () => {
  expect(fixture({ "a.ts": 'import "./b.js";', "b.ts": 'import "./a.js";' }).errors)
    .toEqual(loop.map(key => "new " + key));
});

it("retains only the exact old edges when a cycle grows", () => {
  const result = fixture({
    "a.ts": 'import "./b.js";',
    "b.ts": 'import "./a.js"; export * from "./c.js";',
    "c.ts": 'import("./a.js");',
  }, loop);
  expect(result.debt).toEqual(loop);
  expect(result.errors).toEqual([
    "new runtime-cycle runtime src/b.ts -> src/c.ts",
    "new runtime-cycle runtime src/c.ts -> src/a.ts",
  ]);
});

it("reports stale exceptions even for surviving edges no longer in cycles", () => {
  expect(fixture({ "a.ts": 'import "./b.js";', "b.ts": "" }, loop).errors)
    .toEqual(loop.map(key => "stale " + key));
});

it("detects cycles closed by a type import without calling them runtime cycles", () => {
  expect(fixture({
    "a.ts": 'import "./b.js"; export type T = string;',
    "b.ts": 'import type { T } from "./a.js";',
  }).errors).toEqual(["new cycle runtime src/a.ts -> src/b.ts", "new cycle type src/b.ts -> src/a.ts"]);
});

it("fails closed on unresolved and computed production dependencies", () => {
  expect(fixture({ "a.ts": 'import "@core/missing.js"; import(name);' }).errors)
    .toEqual(["src/a.ts: computed dependency", "src/a.ts: unresolved @core/missing.js"]);
});

it("has no writable update mode", () => {
  const script = fileURLToPath(new URL("./check-boundaries.mjs", import.meta.url));
  const result = spawnSync(process.execPath, [script, "--update"], { encoding: "utf8" });
  expect(result.status).toBe(1);
  expect(result.stderr).toContain("Read-only check");
});
