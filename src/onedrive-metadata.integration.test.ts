import { afterEach, expect, it, vi } from "vitest";

const token = vi.hoisted(() => vi.fn(async () => "synthetic-token"));
vi.mock("./credential.js", async (actual) => ({
  ...await actual<typeof import("./credential.js")>(), tokenForAuthorizedOperation: token,
}));
import entry, { enforceOneDriveInstructionPreflight, oneDriveAgentsInstructions } from "./index.js";
import { graphPolicyFixture } from "./fixtures/graph-access-policy.js";
import { OneDriveAgentsSessionCache } from "./onedrive-agents-instructions.js";
import { driveRead, graphOperationSignal } from "./graph.js";

const name = "Ü # Plan.zip";
const relativePath = "Delivery/" + name;
const rootLabel = "synthetic_documents";
const params = { rootLabel, relativePath, mode: "metadata" };
const modified = "2026-12-11T14:20:00+01:00";
const file = { id: "original", name, size: 0, file: { mimeType: "application/zip", hashes: { sha1Hash: "secret" } },
  lastModifiedDateTime: modified, eTag: 'W/"opaque"', description: "secret", webUrl: "secret", parentReference: { path: "secret" } };

function setup(named = false, trusted = false) {
  const policy = graphPolicyFixture();
  const root = policy.services.onedrive.allowed_roots[0]!;
  if (!trusted) delete root.agents_instructions;
  const context = { agentId: "fixture-reader", sessionId: "synthetic-inspection" };
  const registry: Record<string, any> = {};
  entry.register({
    pluginConfig: { enabled: true, policy, ...(named ? { accounts: { work: policy } } : {}) },
    runtime: { state: { resolveStateDir: () => "/synthetic-graph-state" } },
    registerTool: (factory: any) => {
      const tool = (typeof factory === "function" ? factory : factory.create)(context);
      registry[tool.name] = tool;
    },
    on: vi.fn(), logger: { info: vi.fn(), warn: vi.fn(), error: vi.fn() },
  } as any);
  const request = vi.fn<typeof fetch>(async () => Response.json(file));
  vi.stubGlobal("fetch", request);
  const tool = registry.onedrive_read;
  const read = async (extra = {}) => (await tool.execute("inspect", { ...params, ...(named ? { accountId: "work" } : {}), ...extra })).details;
  return { read, root, request, tool };
}
afterEach(() => { vi.unstubAllGlobals(); token.mockClear(); });

it.each([false, true])("uses existing read authority and only one exact metadata GET (named=%s)", async named => {
  const { read, request, root, tool } = setup(named);
  expect(tool.description).toContain("mode metadata");
  expect(tool.parameters.properties.mode.anyOf.map((x: any) => x.const)).toEqual(["text", "digest", "metadata"]);
  const result = await read();
  expect(result).toMatchObject({ ok: true, operation: "read", mode: "metadata" });
  expect(token).toHaveBeenCalledWith(expect.objectContaining({ allowedScopes: ["Files.Read"],
    ...(named ? { stateDir: expect.stringMatching(/\/accounts\/work$/) } : {}) }));
  expect(result.item).toEqual({ root_label: rootLabel, relative_path: relativePath, id: file.id, name, size: 0,
    is_folder: false, last_modified: modified, mime_type: "application/zip", child_count: null, etag: file.eTag });
  expect(JSON.stringify(result)).not.toContain("secret");
  expect(request).toHaveBeenCalledTimes(1);
  const [input, init] = request.mock.calls[0]!;
  const url = new URL(String(input));
  expect(url.pathname).toBe("/v1.0/drives/synthetic-drive/items/synthetic-root:/Delivery/" + encodeURIComponent(name) + ":");
  expect([...url.searchParams]).toEqual([["$select", "id,name,size,file,folder,package,lastModifiedDateTime,eTag,parentReference,remoteItem"]]);
  expect(init?.method ?? "GET").toBe("GET");
  request.mockResolvedValueOnce(Response.json({ name: "Empty", id: "folder", folder: { childCount: 0 }, size: 123 }));
  expect((await read({ relativePath: "Empty" })).item).toEqual({ root_label: rootLabel, relative_path: "Empty", id: "folder",
    name: "Empty", is_folder: true, size: null, mime_type: null, child_count: 0, last_modified: null, etag: null });
  if (named) expect((await read({ accountId: "missing" })).ok).toBe(false);
  expect((await read({ rootLabel: "elsewhere" })).ok).toBe(false);
  root.agents["fixture-reader"]!.permissions.read = false;
  expect((await read()).ok).toBe(false);
  expect(request).toHaveBeenCalledTimes(2);
});

it("reports observations without guessing replacement or freshness", async () => {
  const { request, read } = setup();
  for (const [id, eTag] of [["first", "a"], ["first", "b"], ["second", "b"]]) {
    request.mockResolvedValueOnce(Response.json({ ...file, id, eTag, size: 2 ** 40 }));
    expect((await read()).item).toMatchObject({ id, etag: eTag, size: 2 ** 40 });
  }
  for (const size of [-1, "0", 0.1, 2 ** 53]) {
    request.mockResolvedValueOnce(Response.json({ ...file, size, file: { mimeType: "bad" }, lastModifiedDateTime: "2026-02-31T12:00:00Z", eTag: "" }));
    expect((await read()).item).toMatchObject({ size: null, mime_type: null, last_modified: null, etag: null });
  }
  expect(request).toHaveBeenCalledTimes(7);
});

it("rejects malformed or unverified objects and invalid paths without falling back", async () => {
  const { read, request } = setup();
  for (const path of ["", " ./ ", "/a", "../a", "https://example.test/a", "C:/file", "a".repeat(1025)])
    expect((await read({ relativePath: path })).ok).toBe(false);
  expect((await read({ itemId: "id" })).ok).toBe(false);
  expect(request).not.toHaveBeenCalled();
  for (const bad of [{ id: undefined }, { name: "" }, { package: {} }, { folder: {} }, { file: null },
    { file: [] }, { remoteItem: {} }, { parentReference: { driveId: "other" } }]) {
    request.mockResolvedValueOnce(Response.json({ ...file, ...bad }));
    expect(await read()).toMatchObject({ ok: false, code: "invalid_provider_response" });
  }
  expect(request).toHaveBeenCalledTimes(8);
});

it("does not automatically open an instruction target, including on a warm unacknowledged cache", async () => {
  const config = { enabled: true, policy: graphPolicyFixture() };
  const context = { sessionId: "synthetic", agentId: "fixture-reader" };
  const candidateReader = vi.fn(async () => new TextEncoder().encode("instruction"));
  const deps = { cache: new OneDriveAgentsSessionCache(), candidateReader,
    credentialReader: async () => ({ clientId: "client", refreshToken: "refresh", tenant: "tenant", scopes: ["Files.Read"] }),
    tokenExchange: async () => "token" };
  const check = (ack?: string, sessionId = context.sessionId) => enforceOneDriveInstructionPreflight(config, { ...context, sessionId },
    "onedrive_read", { ...params, relativePath: "Delivery/agents.MD", agentsInstructionAck: ack }, undefined, deps);
  const blocked = { block: true, blockReason: "onedrive_agents_instructions_required" };
  expect(await check()).toEqual(blocked);
  expect(candidateReader).toHaveBeenCalledTimes(1);
  const explicit = await oneDriveAgentsInstructions(config, context, { rootLabel, relativeDirectory: "Delivery" }, undefined, deps);
  expect(await check()).toEqual(blocked);
  expect(await check("foreign")).toMatchObject({ blockReason: "instruction_acknowledgement_invalid" });
  expect(await check(explicit.acknowledgement)).toBeUndefined();
  expect(await check()).toBeUndefined();
  expect(candidateReader).toHaveBeenCalledTimes(2);
  expect(await check(explicit.acknowledgement, "other")).toEqual(blocked);
  const { read, request } = setup(false, true);
  expect((await read({ relativePath: "AGENTS.md" })).ok).toBe(false);
  expect(request).not.toHaveBeenCalled();
});

it.each([[403, "provider_access_denied"], [404, "item_not_found"], [429, "provider_throttled"], [503, "provider_error_503"]] as const)(
  "preserves provider failure %i without broadening the request", async (status, code) => {
    const { read, request } = setup();
    request.mockImplementation(async () => new Response(null, { status, headers: { "Retry-After": "120" } }));
    expect(await read()).toMatchObject({ ok: false, code });
    expect(request).toHaveBeenCalledTimes(1);
  });

it("limits throttling retries to the same metadata URL", async () => {
  const { read, request } = setup();
  request.mockImplementation(async () => new Response(null, { status: 429, headers: { "Retry-After": "0" } }));
  expect(await read()).toMatchObject({ ok: false, code: "provider_throttled", attempts: 3 });
  expect(request).toHaveBeenCalledTimes(3);
  expect(new Set(request.mock.calls.map(([url]) => String(url))).size).toBe(1);
});

it("stops an in-flight lookup at the operation deadline", async () => {
  const { root, request } = setup();
  request.mockImplementation((_url, init) => new Promise((_resolve, reject) => {
    init!.signal!.addEventListener("abort", () => reject(init!.signal!.reason), { once: true });
  }));
  await expect(driveRead(root, relativePath, "mock", "metadata", 1, graphOperationSignal(undefined, 50, 500), request))
    .rejects.toMatchObject({ name: "TimeoutError" });
  expect(request).toHaveBeenCalledTimes(1);
});

it("preserves cancellation and timeout without probing another path", async () => {
  const { root, request } = setup();
  for (const reason of ["AbortError", "TimeoutError"]) {
    const signal = AbortSignal.abort(new DOMException(reason, reason));
    await expect(driveRead(root, relativePath, "mock", "metadata", 1, signal, request)).rejects.toThrow();
  }
  expect(request).not.toHaveBeenCalled();
});
