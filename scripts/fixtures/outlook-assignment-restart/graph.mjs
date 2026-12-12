// esbuild injects this binding only in the fixture bundle, not in Core.
import assert from "node:assert/strict";
import { appendFileSync } from "node:fs";
import { join } from "node:path";

export async function fetch(input, init) {
  const url = new URL(input);
  assert.equal(url.origin, "https://graph.microsoft.com");
  assert.equal(init.method, "GET");
  const [, folder, resource] = /^\/v1\.0\/me\/mailFolders\/(one|two)\/messages\/([a-z0-9]+)$/.exec(url.pathname);
  assert.ok(new Headers(init.headers).get("authorization") === "Bearer synthetic-" + folder);
  const phase = Number(process.env.PROOF_PHASE);
  // Phase 3 deliberately replays phase 2 with a fresh checkpoint.
  const id = folder + (phase === 4 ? "2" : "1");
  if (resource === "delta") {
    const cursor = url.searchParams.get("$deltatoken");
    const value = phase === 1 ? [] : [{ id }];
    appendFileSync(join(process.env.HOME, "reads"), JSON.stringify({ phase, folder, cursor, value }) + "\n");
    return Response.json({
      value,
      "@odata.deltaLink": url.origin + url.pathname + "?$deltatoken=round" + phase,
    });
  }
  appendFileSync(join(process.env.HOME, "effects"), JSON.stringify({ phase, read: resource }) + "\n");
  assert.equal(resource, id);
  return Response.json({
    id, parentFolderId: folder, subject: "Synthetic notice " + id,
    from: { emailAddress: { address: "fixture@example.invalid" } },
    body: { contentType: "text", content: "For review only. Please check batch " + id + " this week." },
  });
}
