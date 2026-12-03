import { randomBytes } from "node:crypto";
import { lstat, mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { setTimeout as delay } from "node:timers/promises";
import { expect, it, vi } from "vitest";
import { accountStateDir } from "./accounts.js";
import { clearAccessTokenCacheForTests } from "./credential.js";
import { createVaultCredential, readVaultCredential, vaultQuarantinePath } from "./credential-vault.js";
import { graphPolicyFixture } from "./fixtures/graph-access-policy.js";
import entry from "./index.js";

it("keeps normal OneDrive read available when the optional index refresh outlasts the probe", async () => {
  const state = await mkdtemp(join(tmpdir(), "msgraph-library-refresh-"));
  const resolverKey = Symbol.for("@baumus/openclaw-microsoft-graph/plugin-state-dir-resolver");
  const globals = globalThis as Record<symbol, unknown>;
  const oldResolver = globals[resolverKey];
  const accountId = "fixture";
  const stateDir = accountStateDir(state, accountId);
  const credentialVaultKey = randomBytes(32).toString("base64url");
  const policy = graphPolicyFixture();
  const rootLabel = policy.services.onedrive.allowed_roots[0]!.label;
  const selector = { accountId, rootLabel };
  let broadAborted = false;
  const scopes: string[] = [];
  let libraryRequests = 0;
  let fallbackRequests = 0;
  let broadFinished = false;
  try {
    await createVaultCredential(stateDir, {
      clientId: "fixture-client", tenant: "fixture-tenant", refreshToken: "fixture-original",
      scopes: ["Files.Read", "Files.Read.All", "offline_access"],
    }, credentialVaultKey);
    globals[resolverKey] = () => state;
    vi.stubEnv("OPENCLAW_ONEDRIVE_LIBRARY_INDEX_PROBE", accountId + ":" + rootLabel);
    vi.spyOn(globalThis, "fetch").mockImplementation(async (input, init) => {
      const url = new URL(String(input));
      if (url.hostname === "login.microsoftonline.com") {
        const form = new URLSearchParams(String(init?.body));
        const scope = form.get("scope")!;
        scopes.push(scope);
        if (scope === "Files.Read.All") {
          try { await delay(3900, undefined, { signal: init?.signal ?? undefined }); }
          catch (error) { broadAborted = true; throw error; }
          broadFinished = true;
          return Response.json({ access_token: "fixture-broad", refresh_token: "fixture-rotated", expires_in: 3600 });
        }
        expect(scope).toBe("Files.Read");
        expect(form.get("refresh_token")).toBe(broadFinished ? "fixture-rotated" : "fixture-original");
        return Response.json({ access_token: "fixture-narrow", expires_in: 3600 });
      }
      expect(url.origin).toBe("https://graph.microsoft.com");
      if (url.pathname.endsWith("/search/query")) { libraryRequests++; return Response.json({ value: [] }); }
      expect(new Headers(init?.headers).get("authorization")).toBe("Bearer fixture-narrow");
      if (url.pathname.includes("/search(") || url.pathname.endsWith("/children")) {
        fallbackRequests++;
        return Response.json({ value: [] });
      }
      if (url.pathname.endsWith(":/Shared:")) return Response.json({
        id: "shared", name: "Shared", folder: {}, webUrl: "https://fixture.sharepoint.com/sites/Team/Documents/Shared",
        parentReference: { id: "synthetic-root", driveId: "synthetic-drive" },
      });
      if (url.pathname.endsWith("/content")) return new Response("hello");
      if (url.pathname.endsWith(":/Manual.txt:")) return Response.json({
        id: "manual", name: "Manual.txt", size: 5, file: { mimeType: "text/plain" },
        parentReference: { id: "synthetic-root", driveId: "synthetic-drive" },
      });
      throw new Error("unexpected synthetic path: " + url.pathname);
    });
    const factories: Array<(ctx: any) => any> = [];
    entry.register({
      pluginConfig: { enabled: true, credentialVaultKey, accounts: { fixture: policy } },
      registerTool: (factory: any) => factories.push(typeof factory === "function" ? factory : factory.create),
      on: vi.fn(), logger: { info: vi.fn(), warn: vi.fn(), error: vi.fn() },
    } as any);
    const tools = factories.map(create => create({ agentId: "fixture-reader", sessionId: "fixture-library-refresh" }));
    const search = tools.find(t => t?.name === "onedrive_search");
    const read = tools.find(t => t?.name === "onedrive_read");
    expect((await search.execute("search", { ...selector, relativePath: "Shared", mode: "full_text", query: "fixture phrase" })).details).toMatchObject({ ok: true });
    expect(scopes).toEqual(["Files.Read", "Files.Read.All"]);
    expect(fallbackRequests).toBeGreaterThan(0);
    expect(libraryRequests).toBe(0);
    expect(broadFinished).toBe(false);

    expect((await read.execute("read", { ...selector, relativePath: "Manual.txt", mode: "text" })).details)
      .toMatchObject({ ok: true, content_text: "hello" });
    expect(broadAborted).toBe(false);
    expect(scopes).toEqual(["Files.Read", "Files.Read.All", "Files.Read"]);
    expect((await readVaultCredential(stateDir, credentialVaultKey)).credential.refreshToken).toBe("fixture-rotated");
    await expect(lstat(vaultQuarantinePath(stateDir))).rejects.toMatchObject({ code: "ENOENT" });
  } finally {
    if (oldResolver === undefined) delete globals[resolverKey]; else globals[resolverKey] = oldResolver;
    vi.unstubAllEnvs();
    vi.restoreAllMocks();
    clearAccessTokenCacheForTests();
    await rm(state, { recursive: true, force: true });
  }
}, 10000);
