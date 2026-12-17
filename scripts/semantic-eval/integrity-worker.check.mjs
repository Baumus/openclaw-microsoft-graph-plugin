import { createHash } from "node:crypto";
// Run after npm run build; exercise the actual shipped worker.
import { test } from "node:test";
import assert from "node:assert/strict";
import { mkdtempSync, writeFileSync, symlinkSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { preflightDigest as check } from "../../src/onedrive-integrity-preflight.ts";
import { runtimeDigest as serial } from "../../src/onedrive-semantic-integrity.ts";

async function runtimeDigest(root, signal) {
  const parts = await Promise.all([0, 1, 2].map(i => serial(root, signal, i)));
  return createHash("sha256").update(parts.join("")).digest("hex");
}

test("worker checks the whole tree and releases its slot after cancellation", async t => {
  const root = mkdtempSync(join(tmpdir(), "graph-integrity-"));
  t.after(() => rmSync(root, { recursive: true, force: true }));
  const signal = AbortSignal.timeout(10000);
  const model = join(root, "model");
  writeFileSync(model, "abc");
  const expected = await runtimeDigest(root, signal);
  assert.equal(await check(root, signal), expected);
  for (let i = 0; i < 16; ++i) {
    writeFileSync(model, String(i));
    assert.equal(await check(root, signal), await runtimeDigest(root, signal));
  }
  const other = mkdtempSync(join(tmpdir(), "graph-other-"));
  t.after(() => rmSync(other, { recursive: true, force: true }));
  assert.equal(await check(other, signal), await runtimeDigest(other, signal));
  assert.equal(await check(root, signal), await runtimeDigest(root, signal));
  const controller = new AbortController();
  const pending = check(root, controller.signal);
  await assert.rejects(check(root, signal), /semantic_unavailable/);
  controller.abort();
  await assert.rejects(pending, /semantic_unavailable/);
  await assert.rejects(check(root, controller.signal), /semantic_unavailable/);
  writeFileSync(model, "def");
  assert.notEqual(await check(root, signal), expected);
  for (const name of ["model_int8.onnx", "python", "unknown"]) {
    const before = await check(root, signal);
    writeFileSync(join(root, name), "changed");
    assert.notEqual(await check(root, signal), before);
  }
  symlinkSync(model, join(root, "link"));
  await assert.rejects(check(root, signal), /semantic_unavailable/);
});
