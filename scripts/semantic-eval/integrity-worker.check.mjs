// Run after npm run build; exercise the actual shipped worker.
import { test } from "node:test";
import assert from "node:assert/strict";
import { mkdtempSync, writeFileSync, symlinkSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { preflightDigest as check } from "../../src/onedrive-integrity-preflight.ts";
import { runtimeDigest } from "../../src/onedrive-semantic-integrity.ts";

test("worker checks the whole tree and releases its slot after cancellation", async t => {
  const root = mkdtempSync(join(tmpdir(), "graph-integrity-"));
  t.after(() => rmSync(root, { recursive: true, force: true }));
  const signal = AbortSignal.timeout(10000);
  const model = join(root, "model");
  writeFileSync(model, "abc");
  const expected = await runtimeDigest(root, signal);
  assert.equal(await check(root, signal), expected);
  const controller = new AbortController();
  const pending = check(root, controller.signal);
  await assert.rejects(check(root, signal), /semantic_unavailable/);
  controller.abort();
  await assert.rejects(pending, /semantic_unavailable/);
  await assert.rejects(check(root, controller.signal), /semantic_unavailable/);
  writeFileSync(model, "def");
  assert.notEqual(await check(root, signal), expected);
  symlinkSync(model, join(root, "link"));
  await assert.rejects(check(root, signal), /semantic_unavailable/);
});
