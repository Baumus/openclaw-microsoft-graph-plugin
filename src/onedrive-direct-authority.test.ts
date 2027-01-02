import * as transfers from "./transfer-cleanup.js";
import { spawnSync } from "node:child_process";
import { link, mkdir, mkdtemp, readFile, readdir, rename, rm, stat, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, expect, it, vi } from "vitest";
import * as pluginState from "./plugin-state.js";
import * as documents from "./documents.js";
import { graphPolicyFixture } from "./fixtures/graph-access-policy.js";
import { accountStateDir } from "./accounts.js";
import { createVaultCredential, refreshVaultCredential, replaceVaultCredentialAfterReauthorization, vaultRecordBinding } from "./credential-vault.js";
import { openConnectionStorage } from "./connection-storage.js";
import { ContinuationStore } from "./continuation.js";
import entry from "./index.js";

vi.mock("./credential.js", () => ({
  tokenForAuthorizedOperation: async () => "synthetic",
}));

const journal = vi.hoisted(() => ({ pause: undefined as undefined | (() => Promise<void>) }));
vi.mock("@openclaw/fs-safe", async actual => {
  const fs = await actual<typeof import("@openclaw/fs-safe")>();
  return { ...fs, root: async (...args: Parameters<typeof fs.root>) => {
    const state = await fs.root(...args);
    if (!journal.pause) return state;
    return new Proxy(state, { get(target, prop) {
      if (prop !== "write") return Reflect.get(target, prop);
      return async (...args: Parameters<typeof state.write>) => {
        const result = await state.write(...args);
        if (String(args[1]).includes('"status":"download"')) await journal.pause?.();
        return result;
      };
    } });
  } };
});

afterEach(() => {
  journal.pause = undefined;
  vi.restoreAllMocks();
  vi.unstubAllEnvs();
});

function latch() {
  let resolve!: () => void;
  const promise = new Promise<void>(done => { resolve = done; });
  return { promise, resolve };
}

for (const mode of ["metadata", "text", "download"]) {
  it.each(["unchanged", "revoke", "switch", ...(mode === "download" ? ["revoke-after-save", "persist", "shortcut"] : mode === "metadata" ? ["replace", "refresh", "epoch"] : [])])("451: registered " + mode + " after %s during Graph work", async change => {
    const dir = await mkdtemp(join(tmpdir(), "direct-authority-"));
    try {
      vi.stubEnv("OPENCLAW_STATE_DIR", dir);
      vi.spyOn(pluginState, "getResolvePluginStateDir").mockReturnValue(() => dir);
      const policy = graphPolicyFixture();
      const root = policy.services.onedrive.allowed_roots[0];
      delete root.agents_instructions;
      const agentId = "fixture-reader", sessionKey = "fixture-session";
      const route = { agentId, sessionKey, accountId: "work" };
      const key = Buffer.alloc(32, 7).toString("base64url");
      const state = accountStateDir(dir, "work");
      const credential = { clientId: "synthetic-client", refreshToken: "synthetic-refresh", tenant: "synthetic-tenant", scopes: ["Files.Read", "offline_access"] };
      const record = ["replace", "refresh"].includes(change) ? await createVaultCredential(state, credential, key) : undefined;
      if (change === "epoch") openConnectionStorage(dir, "work", key, "a".repeat(64)).close();
      const shortcut = change === "shortcut";
      if (shortcut) Object.assign(root, { shortcut_bindings: [], include_descendants: true });
      const pluginConfig = { enabled: true, credentialVaultKey: key, policy, accounts: { work: policy, other: structuredClone(policy) },
        sessionAccounts: [route] };
      const factories: any[] = [];
      entry.register({
        pluginConfig, logger: { info: vi.fn(), warn: vi.fn(), error: vi.fn() }, on: vi.fn(),
        registerTool: (factory: any) => factories.push(typeof factory === "function" ? factory : factory.create),
      } as any);
      const run = vi.fn(async () => ({ code: 0 }));
      const admit = vi.spyOn(documents, "admitDownload");
      const download = mode === "download";
      const tool = factories.map(factory => factory({ agentId, sessionKey, sessionId: "fixture",
        assertInvocationCurrent: () => {}, sandbox: { run } }))
        .find(tool => tool?.name === (download ? "onedrive_download" : "onedrive_read"));
      const paused = latch(), resume = latch();
      const persist = change === "persist";
      if (persist) journal.pause = async () => { paused.resolve(); await resume.promise; };
      const bindVersion = change === "revoke-after-save" || shortcut;
      let contents = 0;
      const bytes = "synthetic body";
      const provider = vi.spyOn(globalThis, "fetch").mockImplementation(async url => {
        const content = String(url).endsWith("/content");
        if (shortcut || mode === "metadata" || (!persist && content && ++contents === (bindVersion ? 2 : 1))) {
          paused.resolve();
          await resume.promise;
        }
        if (shortcut) return Response.json({ id: "local", name: "Local", folder: {}, eTag: "v1",
          parentReference: { driveId: root.drive_id, id: root.item_id } });
        return content ? new Response(bytes) : Response.json({
          id: "synthetic-item", eTag: "v1", parentReference: { driveId: root.drive_id }, name: "hidden.txt", file: { mimeType: "text/plain" }, size: bytes.length,
        });
      });
      const pending = tool.execute("direct", { rootLabel: root.label, relativePath: shortcut ? "Local/hidden.txt" : "hidden.txt",
        ...(download ? { sandboxCopy: !persist, bindVersion } : { mode }) });
      await Promise.race([paused.promise, pending.then(() => { throw Error("provider not reached"); })]);
      const requests = provider.mock.calls.length;
      if (change === "replace") await replaceVaultCredentialAfterReauthorization(state, key, vaultRecordBinding(record!).binding,
        { ...credential, refreshToken: "synthetic-replacement" });
      if (change === "refresh") await refreshVaultCredential({ stateDir: state, key,
        exchange: async () => ({ accessToken: "synthetic", replacementRefreshToken: "synthetic-rotation" }) });
      if (change === "epoch") openConnectionStorage(dir, "work", key, "b".repeat(64)).close();
      if (persist || change === "revoke-after-save") expect(await readdir(join(dir, "media", "inbound"))).toHaveLength(1);
      if (change === "revoke" || persist || bindVersion) root.agents[agentId].permissions.read = false;
      if (change === "switch") route.accountId = "other";
      resume.resolve();
      const response = await pending;
      if (change === "unchanged" || change === "refresh") {
        expect(response.details.ok).toBe(true);
        if (download) {
          expect(response.details.sandboxCopy.ok).toBe(true);
          expect(admit).toHaveBeenCalledOnce();
        }
      } else {
        expect.soft(response.details).toMatchObject({ ok: false, error: "access_denied" });
        expect.soft(JSON.stringify(response)).not.toMatch(/hidden.txt|synthetic body|synthetic-item|media:\/\//);
        expect.soft(provider).toHaveBeenCalledTimes(requests);
        if (!persist) expect.soft(admit).not.toHaveBeenCalled();
        expect.soft(run).not.toHaveBeenCalled();
        expect(await readdir(join(dir, "media", "inbound")).catch(error => {
          if (error.code === "ENOENT") return [];
          throw error;
        })).toEqual([]);
      }
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  });
}

it.each(["write failure", "journal denial", "outer denial"])("451: undo only the failed download on %s", async failure => {
  const dir = await mkdtemp(join(tmpdir(), "direct-commit-"));
  const sessionId = "synthetic-commit";
  try {
    vi.stubEnv("OPENCLAW_STATE_DIR", dir);
    vi.spyOn(pluginState, "getResolvePluginStateDir").mockReturnValue(() => dir);
    const policy = graphPolicyFixture();
    const root = policy.services.onedrive.allowed_roots[0];
    delete root.agents_instructions;
    const agentId = "fixture-reader";
    const factories: any[] = [];
    entry.register({
      pluginConfig: { enabled: true, policy, documentRuntime: {
        agents: [agentId], image: "a".repeat(64), trustedDedicatedHost: true,
      } },
      logger: { info: vi.fn(), warn: vi.fn(), error: vi.fn() }, on: vi.fn(),
      registerTool: (factory: any) => factories.push(typeof factory === "function" ? factory : factory.create),
    } as any);
    const tool = factories.map(factory => factory({ agentId, sessionId, sessionKey: "fixture",
      requesterSenderId: "synthetic", runId: "run", assertInvocationCurrent: () => {} }))
      .find(tool => tool?.name === "onedrive_download");
    vi.spyOn(globalThis, "fetch").mockImplementation(async url => String(url).endsWith("/content")
      ? new Response("hello") : Response.json({ id: "item", name: "same.txt", size: 5,
        file: { mimeType: "text/plain" }, parentReference: { driveId: root.drive_id } }));
    const download = () => tool.execute("direct", { rootLabel: root.label, relativePath: "same.txt", sandboxCopy: false });
    const first = (await download()).details;
    expect(first).toMatchObject({ ok: true, documentId: expect.any(String) });
    const { sources } = (globalThis as any)[Symbol.for("@baumus/graph/documents/v1")] as { sources: Map<string, unknown> };
    const prior = new Map(sources);
    expect(prior.has(first.documentId)).toBe(true);
    const inbound = () => readdir(join(dir, "media", "inbound"));
    const batches = () => readdir(join(dir, "baumus-msgraph-transfers-v1"));
    const files = await inbound(), records = await batches();
    expect(files).toHaveLength(1);
    expect(records).toHaveLength(1);
    let admitted = false, finished = false;
    const revoke = () => { root.agents[agentId].permissions.read = false; };
    journal.pause = async () => {
      admitted = sources.size === prior.size + 1;
      if (failure === "write failure") throw Error("synthetic write failure");
      if (failure === "journal denial") revoke();
    };
    if (failure === "outer denial") {
      const transfer = transfers.withTransfer;
      vi.spyOn(transfers, "withTransfer").mockImplementation(async (...args) => {
        const result = await transfer(...args);
        finished = true;
        revoke();
        return result;
      });
    }
    const failed = (await download()).details;
    expect(admitted).toBe(true);
    expect(finished).toBe(failure === "outer denial");
    expect(failed.ok).toBe(false);
    if (failure !== "write failure") expect(failed.error).toBe("access_denied");
    expect.soft(sources).toEqual(prior);
    expect.soft(await inbound()).toEqual(files);
    expect.soft(await batches()).toEqual(records);
  } finally {
    documents.endDocuments(sessionId);
    await rm(dir, { recursive: true, force: true });
  }
});

it.each(["revoke", "unchanged"])("451: registered sandboxCopy with %s access during first append", async change => {
  const dir = await mkdtemp(join(tmpdir(), "direct-append-"));
  const sessionId = "synthetic-append";
  try {
    vi.stubEnv("OPENCLAW_STATE_DIR", dir);
    vi.spyOn(pluginState, "getResolvePluginStateDir").mockReturnValue(() => dir);
    const policy = graphPolicyFixture();
    const root = policy.services.onedrive.allowed_roots[0];
    delete root.agents_instructions;
    const agentId = "fixture-reader";
    const factories: any[] = [];
    entry.register({
      pluginConfig: { enabled: true, policy, documentRuntime: {
        agents: [agentId], image: "a".repeat(64), trustedDedicatedHost: true,
      } },
      logger: { info: vi.fn(), warn: vi.fn(), error: vi.fn() }, on: vi.fn(),
      registerTool: (factory: any) => factories.push(typeof factory === "function" ? factory : factory.create),
    } as any);
    const { sources } = (globalThis as any)[Symbol.for("@baumus/graph/documents/v1")] as { sources: Map<string, unknown> };
    const prior = new Map(sources);
    const operations: string[] = [];
    const chunks: [number, number][] = [];
    let admitted: string[] = [];
    const run = async ({ argv, input }: { argv: string[]; input?: string }) => {
      const op = argv[4];
      operations.push(op);
      if (op === "append") {
        chunks.push([Number(argv[6]), Buffer.from(input ?? "", "base64").length]);
        if (chunks.length === 1) {
          admitted = [...sources.keys()].filter(id => !prior.has(id));
          if (change === "revoke") root.agents[agentId].permissions.read = false;
        }
      }
      return { code: 0, stdout: "", stderr: "" };
    };
    const tool = factories.map(factory => factory({ agentId, sessionId, sessionKey: "fixture",
      requesterSenderId: "synthetic", runId: "run", assertInvocationCurrent: () => {}, sandbox: { run } }))
      .find(tool => tool?.name === "onedrive_download");
    const bytes = "a".repeat(1_300_000);
    vi.spyOn(globalThis, "fetch").mockImplementation(async url => String(url).endsWith("/content")
      ? new Response(bytes) : Response.json({ id: "item", name: "large.txt", size: bytes.length,
        file: { mimeType: "text/plain" }, parentReference: { driveId: root.drive_id } }));
    const result = (await tool.execute("direct", { rootLabel: root.label, relativePath: "large.txt", sandboxCopy: true })).details;
    expect(admitted).toHaveLength(1);
    const chunk = 1024 * 1024;
    if (change === "revoke") {
      expect(operations).toEqual(["start", "append", "cleanup"]);
      expect(chunks).toEqual([[0, chunk]]);
      expect(result).toMatchObject({ ok: false, error: "access_denied" });
      expect(result).not.toHaveProperty("documentId");
      expect(result).not.toHaveProperty("artifact");
      expect(sources).toEqual(prior);
    } else {
      expect(operations).toEqual(["start", "append", "append", "finish"]);
      expect(chunks).toEqual([[0, chunk], [chunk, bytes.length - chunk]]);
      expect(result).toMatchObject({ ok: true, documentId: admitted[0], sandboxCopy: { ok: true, bytes: bytes.length } });
      expect(sources.has(admitted[0])).toBe(true);
    }
  } finally {
    documents.endDocuments(sessionId);
    await rm(dir, { recursive: true, force: true });
  }
});

it.each(["finish denial", "journal denial", "journal failure", "replacement", "partial replacement",
  "partial collision", "final collision", "outer denial", "modified", "hardlinked", "success"])("451: sandbox publication on %s", async change => {
  const dir = await mkdtemp(join(tmpdir(), "direct-publish-"));
  const sessionId = "synthetic-publish";
  try {
    vi.stubEnv("OPENCLAW_STATE_DIR", dir);
    vi.spyOn(pluginState, "getResolvePluginStateDir").mockReturnValue(() => dir);
    const policy = graphPolicyFixture();
    const root = policy.services.onedrive.allowed_roots[0];
    delete root.agents_instructions;
    const agentId = "fixture-reader";
    const factories: any[] = [];
    entry.register({
      pluginConfig: { enabled: true, policy, documentRuntime: {
        agents: [agentId], image: "a".repeat(64), trustedDedicatedHost: true,
      } },
      logger: { info: vi.fn(), warn: vi.fn(), error: vi.fn() }, on: vi.fn(),
      registerTool: (factory: any) => factories.push(typeof factory === "function" ? factory : factory.create),
    } as any);
    const folder = join(dir, "graph-transfer");
    await mkdir(folder);
    await writeFile(join(folder, "unrelated"), "keep");
    const bytes = "synthetic";
    const revoke = () => { root.agents[agentId].permissions.read = false; };
    let final = "", partial = "", preserved = "", inode = 0, published = false;
    const run = async ({ argv, input }: { argv: readonly string[]; input?: string }) => {
      const op = argv[4];
      final = join(folder, argv[5]);
      partial = join(folder, "." + argv[5] + ".partial");
      const preserve = async (path: string) => {
        preserved = path;
        await writeFile(path, bytes, { flag: "wx" });
        inode = (await stat(path)).ino;
      };
      if (op === "start" && change === "partial collision") await preserve(partial);
      if (op === "finish" && change === "final collision") await preserve(final);
      const result = spawnSync(argv[0], argv.slice(1), { cwd: dir, input, encoding: "utf8" });
      if (result.status === 0 && op === "append" && change === "partial replacement") {
        await rename(partial, join(folder, "moved"));
        await preserve(partial);
        revoke();
      }
      if (result.status === 0 && op === "finish") {
        published = (await readFile(final, "utf8")) === bytes;
        if (change === "replacement") {
          await rename(final, join(folder, "moved"));
          await preserve(final);
        }
        if (change === "modified" || change === "hardlinked") {
          preserved = final;
          inode = (await stat(final)).ino;
          if (change === "modified") await writeFile(final, "different");
          else await link(final, join(folder, "other-link"));
          revoke();
        }
        if (change === "finish denial" || change === "replacement") revoke();
      }
      return { code: result.status ?? -1, stdout: result.stdout, stderr: result.stderr };
    };
    const tool = factories.map(factory => factory({ agentId, sessionId, sessionKey: "fixture",
      requesterSenderId: "synthetic", runId: "run", assertInvocationCurrent: () => {}, sandbox: { run } }))
      .find(tool => tool?.name === "onedrive_download");
    vi.spyOn(globalThis, "fetch").mockImplementation(async url => String(url).endsWith("/content")
      ? new Response(bytes) : Response.json({ id: "item", name: "copy.txt", size: bytes.length,
        file: { mimeType: "text/plain" }, parentReference: { driveId: root.drive_id } }));
    if (change === "outer denial") {
      const transfer = transfers.withTransfer;
      vi.spyOn(transfers, "withTransfer").mockImplementation(async (...args) => {
        const result = await transfer(...args);
        revoke();
        return result;
      });
    }
    let persisted = false;
    if (change.startsWith("journal")) journal.pause = async () => {
      persisted = published;
      if (change === "journal failure") throw Error("synthetic write failure");
      revoke();
    };
    const result = (await tool.execute("direct", { rootLabel: root.label, relativePath: "copy.txt", sandboxCopy: true })).details;
    expect(await readFile(join(folder, "unrelated"), "utf8")).toBe("keep");
    expect(published).toBe(!change.includes("collision") && change !== "partial replacement");
    expect(persisted).toBe(change.startsWith("journal"));
    if (change === "success") {
      expect(result).toMatchObject({ ok: true, sandboxCopy: { ok: true } });
      expect(await readFile(join(dir, result.sandboxCopy.relativePath), "utf8")).toBe(bytes);
    } else if (change.includes("collision")) {
      expect(result).toMatchObject({ ok: true, sandboxCopy: { ok: false } });
    } else {
      expect(result.ok).toBe(false);
      if (change !== "journal failure") expect(result.error).toBe("access_denied");
    }
    if (change.includes("replacement") || change.includes("collision") || change === "modified" || change === "hardlinked") {
      expect(inode).toBeGreaterThan(0);
      expect((await stat(preserved)).ino).toBe(inode);
      expect(await readFile(preserved, "utf8")).toBe(change === "modified" ? "different" : bytes);
    }
    if (change !== "success" && final !== preserved) await expect(stat(final)).rejects.toMatchObject({ code: "ENOENT" });
    if (partial !== preserved) await expect(stat(partial)).rejects.toMatchObject({ code: "ENOENT" });
  } finally {
    documents.endDocuments(sessionId);
    await rm(dir, { recursive: true, force: true });
  }
});

for (const operation of ["instructions", "hook", "preflight", "search", "list", "resume"]) {
  it.each(["legacy revoke", "named switch", "named unchanged"])("451: disclosure " + operation + " during %s", async change => {
    const dir = await mkdtemp(join(tmpdir(), "disclosure-"));
    try {
      vi.spyOn(pluginState, "getResolvePluginStateDir").mockReturnValue(() => dir);
      const policy = graphPolicyFixture();
      const root = policy.services.onedrive.allowed_roots[0];
      const listing = operation === "list" || operation === "resume";
      if (listing) delete root.agents_instructions;
      const ctx = { agentId: "fixture-reader", sessionKey: "fixture-session", sessionId: dir };
      const route = { agentId: ctx.agentId, sessionKey: ctx.sessionKey, accountId: "work" };
      const pluginConfig = { enabled: true, policy, ...(change.startsWith("named") ? {
        accounts: { work: policy, other: structuredClone(policy) }, sessionAccounts: [route],
      } : {}) };
      const factories: any[] = [];
      const hooks: Record<string, Function> = {};
      entry.register({
        pluginConfig, logger: { info: vi.fn(), warn: vi.fn(), error: vi.fn() },
        on: (name: string, handler: Function) => { hooks[name] = handler; },
        registerTool: (factory: any) => factories.push(typeof factory === "function" ? factory : factory.create),
      } as any);
      const toolName = operation === "instructions" ? "onedrive_agents_instructions" : operation === "search" ? "onedrive_search" : "onedrive_list";
      const tool = factories.map(factory => factory(ctx)).find(tool => tool?.name === toolName);
      const params: { rootLabel: string; continuation?: string; query?: string } = { rootLabel: root.label, ...(operation === "search" && { query: "fixture" }) };
      const call = () => operation === "hook" ? hooks.before_tool_call({ toolName, params }, ctx)
        : tool.execute("fixture", params);
      const paused = latch(), resume = latch();
      const issue = vi.spyOn(ContinuationStore.prototype, "issue");
      let pause = operation !== "resume";
      const provider = vi.spyOn(globalThis, "fetch").mockImplementation(async url => {
        const body = !listing ? "hidden instruction" : JSON.stringify({ value: [{ id: "hidden-item", name: "hidden.txt", file: {},
          parentReference: { driveId: root.drive_id, id: root.item_id } }],
          "@odata.nextLink": String(url).split("?")[0] + "?$skiptoken=hidden-page" });
        // Reroute after fetch returns headers, while Graph is reading the body.
        if (pause && change === "named switch") return new Response(new ReadableStream({
          async pull(controller) {
            paused.resolve();
            await resume.promise;
            controller.enqueue(new TextEncoder().encode(body));
            controller.close();
          },
        }, { highWaterMark: 0 }));
        if (pause) { paused.resolve(); await resume.promise; }
        return new Response(body);
      });
      if (!pause) {
        params.continuation = (await call()).details.continuation;
        expect(params.continuation).toEqual(expect.any(String));
        issue.mockClear();
        pause = true;
      }
      const pending = call();
      await Promise.race([paused.promise, pending.then(() => { throw Error("provider not reached"); })]);
      if (change === "legacy revoke") root.agents[ctx.agentId].permissions.read = false;
      if (change === "named switch") route.accountId = "other";
      resume.resolve();
      const response = await pending;
      if (change === "named unchanged") {
        expect(JSON.stringify(response)).toContain(listing ? "hidden.txt" : "hidden instruction");
        if (listing) expect(response.details.continuation).toEqual(expect.any(String));
      } else {
        expect.soft(operation === "hook" ? response : response.details).toEqual(operation === "hook"
          ? { block: true, blockReason: "access_denied" } : { ok: false, error: "access_denied",
            code: "access_denied", phase: "failed", failureCategory: "local_policy", retrySafety: "safe",
            mutationApplied: false, nextAction: expect.stringContaining("microsoft_graph_capabilities") });
        expect.soft(issue).not.toHaveBeenCalled();
        expect.soft(JSON.stringify(response)).not.toMatch(/hidden|continuation|acknowledgement|cacheHit|scanned/);
        if (!listing) {
          route.accountId = "work";
          root.agents[ctx.agentId].permissions.read = true;
          provider.mockResolvedValueOnce(new Response("fresh instruction"));
          expect(JSON.stringify(await call())).toContain("fresh instruction");
        }
      }
      hooks.session_end({}, ctx);
    } finally { await rm(dir, { recursive: true, force: true }); }
  });
}
