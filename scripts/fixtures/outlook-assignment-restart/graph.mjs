// esbuild injects this binding only in the fixture bundle, not in Core.
import assert from "node:assert/strict";
import { appendFileSync } from "node:fs";
import { join } from "node:path";

export async function fetch(input, init) {
  const url = new URL(input);
  assert.equal(url.origin, "https://graph.microsoft.com");
  assert.equal(init.method, "GET");
  if (url.pathname === "/v1.0/me/mailFolders/msgfolderroot") {
    assert.match(new Headers(init.headers).get("authorization"), /^Bearer synthetic-(one|two)$/);
    return Response.json({ id: "root" });
  }
  const metadata = /^\/v1\.0\/me\/mailFolders\/(one|two)$/.exec(url.pathname);
  if (metadata) {
    const id = metadata[1];
    assert.ok(new Headers(init.headers).get("authorization") === "Bearer synthetic-" + id);
    return Response.json({ id, displayName: id, parentFolderId: "root" });
  }
  const [, folder, resource] = /^\/v1\.0\/me\/mailFolders\/(one|two)\/messages\/([a-z0-9]+)$/.exec(url.pathname);
  assert.ok(new Headers(init.headers).get("authorization") === "Bearer synthetic-" + folder);
  const phase = Number(process.env.PROOF_PHASE);
  // Phase 3 deliberately replays phase 2 with a fresh checkpoint.
  const id = phase === 1 ? "one0" : folder + (phase === 4 ? "2" : "1");
  if (resource === "delta") {
    const cursor = url.searchParams.get("$deltatoken");
    const value = phase === 1 ? [] : [{ id }];
    appendFileSync(join(process.env.HOME, "reads"), JSON.stringify({ phase, folder, cursor, value }) + "\n");
    return Response.json({
      value,
      "@odata.deltaLink": url.origin + url.pathname + "?$deltatoken=round" + phase,
    });
  }
  if (phase === 1) assert.equal(folder, "one");
  const effect = phase === 1 ? { phase, sampleRead: resource } : { phase, read: resource };
  appendFileSync(join(process.env.HOME, "effects"), JSON.stringify(effect) + "\n");
  assert.equal(resource, id);
  return Response.json({
    id, parentFolderId: folder, subject: "Synthetic notice " + id,
    from: { emailAddress: { address: "fixture@example.invalid" } },
    body: { contentType: "text", content: "For review only. Please check batch " + id + " this week." },
  });
}
