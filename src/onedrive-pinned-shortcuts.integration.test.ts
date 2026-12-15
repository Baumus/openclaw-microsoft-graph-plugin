import { afterEach, expect, it, vi } from "vitest";

const token = vi.hoisted(() => vi.fn(async () => "synthetic-token"));
vi.mock("./credential.js", async (actual) => ({
  ...await actual<typeof import("./credential.js")>(), tokenForAuthorizedOperation: token,
}));
vi.mock("./transfer-cleanup.js", async actual => ({
  ...await actual<typeof import("./transfer-cleanup.js")>(),
  withTransfer: async (_kind: string, run: Function) => run(async (stream: AsyncIterable<Uint8Array>) => {
    let size = 0;
    for await (const chunk of stream) size += chunk.length;
    return { id: "synthetic.txt", size };
  }),
}));
import entry, { oneDriveAgentsInstructions } from "./index.js";
import { graphPolicyFixture } from "./fixtures/graph-access-policy.js";
import { validatePolicy } from "./policy.js";

const logical = "Local/Shared/Deep/Report.txt";
const bindings = [{ path: "Local/Shared", alias_drive_id: "one", alias_item_id: "alias", drive_id: "sp", item_id: "library" }];
function setup(options: { readOnly?: boolean; mount?: "changed" | "cycle" | "replaced" | "missing" | "new"; status?: number; outside?: boolean; wrongDrive?: boolean } = {}) {
  const policy = graphPolicyFixture();
  const root = policy.services.onedrive.allowed_roots[0]!;
  Object.assign(root, {
    drive_id: "one", item_id: "root", shortcut_bindings: options.mount === "new" ? [] : options.mount === "cycle" ? [{ ...bindings[0]!, drive_id: "one", item_id: "root" }] : structuredClone(bindings),
    permissions: { read: true, write: true, delete: true },
    agents: { main: { permissions: { read: true, write: !options.readOnly, delete: !options.readOnly } } },
  });
  delete root.agents_instructions;
  const factories: Array<(context: any) => any> = [];
  let before: any;
  entry.register({
    pluginConfig: { enabled: true, policy },
    registerTool: (factory: any) => factories.push(typeof factory === "function" ? factory : factory.create),
    on: (name: string, handler: any) => { if (name === "before_tool_call") before = handler; },
    logger: { info: vi.fn(), warn: vi.fn(), error: vi.fn() },
  } as any);
  const context = { agentId: "main", sessionId: "synthetic-pinned-mount" };
  const registry = Object.fromEntries(factories.map(f => { const t = f(context); return [t.name, t]; }));
  const folder = (id: string, name: string, driveId: string, parent: string, path?: string) =>
    ({ id, name, folder: {}, eTag: '"v1"', parentReference: { driveId, id: parent, path } });
  const file = (id: string, driveId: string, parent: string, path: string) =>
    ({ id, name: "Report.txt", size: 5, file: { mimeType: "text/plain" }, eTag: '"v1"', parentReference: { driveId, id: parent, path } });
  const alias = {
    ...folder(options.mount === "replaced" ? "other-alias" : "alias", "Shared", "one", "local"),
    ...(options.mount === "missing" ? {} : { remoteItem: {
      id: options.mount === "cycle" ? "root" : options.mount === "changed" ? "other" : "library",
      parentReference: { driveId: options.mount === "cycle" ? "one" : "sp" }, folder: {},
    } }),
  };
  const deep = folder("deep", "Deep", "sp", "library");
  const report = file("report", "sp", options.outside ? "sibling" : "deep", "/drives/sp/root:/Site/Library/Deep");
  const localDeep = folder("localdeep", "Deep", "one", "local");
  const localReport = file("localreport", "one", "localdeep", "/drives/one/root:/Root/Local/Deep");
  const items = new Map<string, unknown>([
    ["/drives/one/items/root", folder("root", "Root", "one", "drive-root", "/drives/one/root:")],
    ["/drives/one/items/root/children", { value: [folder("local", "Local", "one", "root")] }],
    ["/drives/one/items/root:/Local:", folder("local", "Local", "one", "root")],
    ["/drives/one/items/local/children", { value: [localDeep, alias] }],
    ["/drives/one/items/local:/Deep:", localDeep],
    ["/drives/one/items/localdeep/children", { value: [localReport] }],
    ["/drives/one/items/localdeep:/Report.txt:", localReport],
    ["/drives/one/items/local:/Shared:", alias],
    ["/drives/sp/items/library", folder("library", "Library", options.wrongDrive ? "other" : "sp", "site", "/drives/sp/root:/Site")],
    ["/drives/sp/items/library:/Deep:", deep],
    ["/drives/sp/items/library/children", { value: [deep] }],
    ["/drives/sp/items/deep/children", { value: [report] }],
    ["/drives/sp/items/deep:/Report.txt:", report],
  ]);
  const requests: Array<{ method: string; path: string; ifMatch: string | null }> = [];
  vi.stubGlobal("fetch", vi.fn<typeof fetch>(async (input, init) => {
    const url = new URL(String(input));
    expect(url.origin).toBe("https://graph.microsoft.com");
    const path = decodeURIComponent(url.pathname.replace(/^\/v1\.0/, ""));
    const method = init?.method ?? "GET";
    requests.push({ method, path, ifMatch: new Headers(init?.headers).get("If-Match") });
    if (path === "/drives/sp/items/library" && options.status === 401) return new Response(null, { status: 401 });
    if (method === "DELETE" || method === "PATCH" || method === "POST") {
      if (options.status) return new Response(null, { status: options.status });
      return method === "DELETE" ? new Response(null, { status: 204 }) : Response.json(report);
    }
    if (path.endsWith("/content")) return new Response("hello");
    if (path.includes("/search(")) return Response.json({ value: path.includes("/library/") ? [report] : [] });
    return items.has(path) ? Response.json(items.get(path)) : new Response(null, { status: 404 });
  }));
  let sequence = 0;
  async function call(toolName: string, params: Record<string, unknown>, decision: "allow-once" | "deny" = "allow-once") {
    const toolCallId = "pinned-" + ++sequence;
    const input = { rootLabel: root.label, ...params };
    const gate = await before({ toolName, toolCallId, params: input }, context);
    if (gate?.block) return { ok: false, error: gate.blockReason };
    if (gate?.requireApproval) {
      if (toolName === "onedrive_delete") expect(gate.requireApproval.allowedDecisions).toEqual(["allow-once", "deny"]);
      await gate.requireApproval.onResolution(decision);
      if (decision === "deny") return { ok: false, error: "denied_by_host" };
    }
    return (await registry[toolName].execute(toolCallId, gate?.params ?? input)).details;
  }
  return { call, requests, root, policy, items };
}

it.each([true, false])("does not import instructions across a linked folder (explicit: %s)", async explicit => {
  const { root, requests, policy } = setup({ readOnly: true });
  root.agents_instructions = "trusted";
  if (!explicit) { root.path = "/"; delete root.shortcut_bindings; }
  const result = await oneDriveAgentsInstructions({ enabled: true, policy },
    { agentId: "main", sessionId: "instructions-" + explicit },
    { rootLabel: root.label, relativeDirectory: "Local/Shared/Deep" });
  expect(result.instructionsIncluded).toBe(false);
  expect(requests.some(r => r.path.includes("AGENTS.md"))).toBe(true);
  expect(requests.every(r => !r.path.includes("/drives/sp/") && !r.path.includes("/content"))).toBe(true);
});

it("round-trips an authorized nested search result and denies stale or foreign routes before transfer", async () => {
  const { call, requests, root, items } = setup({ readOnly: true });
  root.shortcut_bindings!.push({ path: "Local/Shared/Deep", alias_drive_id: "sp", alias_item_id: "deep", drive_id: "third", item_id: "target" });
  const deep = { id: "deep", name: "Deep", folder: {}, parentReference: { driveId: "sp", id: "library" },
    remoteItem: { id: "target", parentReference: { driveId: "third" } } };
  const report = { id: "report", name: "Report.txt", size: 5, file: { mimeType: "text/plain" }, parentReference: { driveId: "third", id: "target" } };
  items.set("/drives/sp/items/library/children", { value: [deep] });
  items.set("/drives/sp/items/library:/Deep:", deep);
  items.set("/drives/third/items/target", { id: "target", name: "Physical", folder: {}, parentReference: { driveId: "third" } });
  items.set("/drives/third/items/target/children", { value: [report] });
  items.set("/drives/third/items/target:/Report.txt:", report);
  const search = { relativePath: "Local/Shared", query: "Report.txt", mode: "filename_exact", exhaustive: true };
  expect(await call("onedrive_search", { ...search, directOnly: true })).toMatchObject({ items: [] });
  expect(requests.some(r => r.path.includes("third"))).toBe(false);
  const found = await call("onedrive_search", search);
  expect(found).toMatchObject({ items: [{ relative_path: logical, id: "report" }] });
  const relativePath = found.items[0].relative_path;
  expect(await call("onedrive_list", { relativePath: "Local/Shared/Deep" })).toMatchObject({ items: [{ relative_path: relativePath }] });
  expect(await call("onedrive_read", { relativePath, mode: "metadata" })).toMatchObject({ ok: true, item: { relative_path: relativePath, id: "report" } });
  expect(await call("onedrive_download", { relativePath })).toMatchObject({ ok: true, bytes: 5, item: { relative_path: relativePath } });
  expect(requests.at(-1)?.path).toBe("/drives/third/items/report/content");
  requests.length = 0;
  token.mockClear();
  expect(await call("onedrive_download", { relativePath, accountId: "foreign" })).toMatchObject({ ok: false });
  expect(token).not.toHaveBeenCalled();
  expect(requests).toEqual([]);
  deep.remoteItem.id = "sibling";
  expect(await call("onedrive_download", { relativePath })).toMatchObject({ ok: false });
  items.delete("/drives/one/items/local:/Shared:");
  expect(await call("onedrive_read", { relativePath, mode: "metadata" })).toMatchObject({ ok: false });
  expect(requests.every(r => !/content|third|sibling/.test(r.path))).toBe(true);
});

it("inspects nested pinned aliases once, preserving only logical names and verified IDs", async () => {
  const { call, requests, root, items } = setup({ readOnly: true });
  root.shortcut_bindings!.push({ path: "Local/Shared/Deep", alias_drive_id: "sp", alias_item_id: "deep", drive_id: "third", item_id: "target" });
  items.set("/drives/sp/items/library:/Deep:", { id: "deep", name: "Deep", folder: {}, parentReference: { driveId: "sp", id: "library" },
    remoteItem: { id: "target", parentReference: { driveId: "third" } } });
  items.set("/drives/third/items/target", { id: "target", name: "Physical", folder: {}, parentReference: { driveId: "third" } });
  const result = await call("onedrive_read", { relativePath: "Local/Shared/Deep", mode: "metadata" });
  expect(result).toMatchObject({ ok: true, item: { relative_path: "Local/Shared/Deep", name: "Deep", id: "target", is_folder: true } });
  expect(JSON.stringify(result)).not.toContain("Physical");
  expect(requests.map(r => [r.method, r.path])).toEqual(["/drives/one/items/root:/Local:", "/drives/one/items/local:/Shared:",
    "/drives/sp/items/library", "/drives/sp/items/library:/Deep:", "/drives/third/items/target"].map(path => ["GET", path]));
});

it.each([{ mount: "new" }, { mount: "changed" }, { mount: "replaced" }, { mount: "missing" }, { mount: "cycle" },
  { outside: true }, { wrongDrive: true }] as const)("fails closed during metadata verification: %j", async options => {
  const { call, requests } = setup(options);
  const result = await call("onedrive_read", { relativePath: logical, mode: "metadata" });
  expect(result.ok).toBe(false);
  expect(result.item).toBeUndefined();
  expect(requests.every(r => r.method === "GET" && !/content|children|search/.test(r.path))).toBe(true);
});
afterEach(() => { vi.unstubAllGlobals(); token.mockClear(); });

it("lists, searches and reads both deep local and original SharePoint children under one root label", async () => {
  const { call, root } = setup();
  for (const relativePath of ["Local/Deep", "Local/Shared/Deep"]) {
    expect(await call("onedrive_list", { relativePath })).toMatchObject({
      ok: true, root_label: root.label, items: [{ relative_path: relativePath + "/Report.txt" }],
    });
    expect(await call("onedrive_read", { relativePath: relativePath + "/Report.txt", mode: "text" })).toMatchObject({ ok: true });
  }
  const found = await call("onedrive_search", { relativePath: "Local", query: "Report.txt", mode: "filename_exact", exhaustive: true });
  expect(found).toMatchObject({ ok: true, items: [{ relative_path: "Local/Deep/Report.txt" }, { relative_path: logical }] });
  expect(await call("onedrive_search", { query: "needle", mode: "full_text" })).toMatchObject({
    ok: true, items: [{ relative_path: logical }],
  });
});

it("reconciles an omitted nested alias in listing and root index discovery without widening scope", async () => {
  const { call, items, requests } = setup({ readOnly: true });
  items.set("/drives/one/items/local/children", { value: [] });
  expect(await call("onedrive_list", { relativePath: "Local" })).toMatchObject({
    ok: true, items: [{ id: "library", relative_path: "Local/Shared" }],
  });
  expect(await call("onedrive_search", { query: "needle", mode: "full_text" })).toMatchObject({
    ok: true, items: [{ id: "report", relative_path: logical }],
  });
  expect(requests.every(r => r.method === "GET" && !r.path.endsWith("/content"))).toBe(true);
});

it("uses the original IDs for write and critical, ETag-bound delete", async () => {
  const { call, requests } = setup();
  expect(await call("onedrive_create_folder", { parentRelativePath: "Local/Shared/Deep", name: "New" })).toMatchObject({ ok: true });
  expect(await call("onedrive_metadata_update", { relativePath: logical, name: "Renamed.txt" })).toMatchObject({ ok: true });
  expect(await call("onedrive_delete", { relativePath: logical }, "deny")).toMatchObject({ ok: false });
  expect(requests.some(r => r.method === "DELETE")).toBe(false);
  expect(await call("onedrive_delete", { relativePath: logical })).toMatchObject({ ok: true });
  expect(requests.filter(r => r.method !== "GET")).toEqual([
    { method: "POST", path: "/drives/sp/items/deep/children", ifMatch: null },
    { method: "PATCH", path: "/drives/sp/items/report", ifMatch: '"v1"' },
    { method: "DELETE", path: "/drives/sp/items/report", ifMatch: '"v1"' },
  ]);
});

it("keeps agent read-only and root-denied operations away from Microsoft", async () => {
  const { call, requests, root } = setup({ readOnly: true });
  expect(await call("onedrive_delete", { relativePath: logical })).toMatchObject({ ok: false, error: "access_denied" });
  expect(await call("onedrive_create_folder", { parentRelativePath: "Local/Shared/Deep", name: "New" })).toMatchObject({ ok: false, error: "access_denied" });
  root.agents.main!.permissions.delete = true;
  root.permissions.delete = false;
  expect(await call("onedrive_delete", { relativePath: logical })).toMatchObject({ ok: false, error: "access_denied" });
  expect(requests).toEqual([]);
  expect(token).not.toHaveBeenCalled();
  expect(await call("onedrive_read", { relativePath: logical, mode: "text" })).toMatchObject({ ok: true });
});

it("preserves Microsoft's independent denial of write and delete", async () => {
  const { call } = setup({ status: 403 });
  expect(await call("onedrive_create_folder", { parentRelativePath: "Local/Shared/Deep", name: "New" })).toMatchObject({ ok: false, error: "provider_access_denied" });
  expect(await call("onedrive_delete", { relativePath: logical })).toMatchObject({ ok: false, error: "provider_access_denied" });
});

it.each(["changed", "replaced", "missing", "new", "cycle"] as const)("fails closed when the shortcut is %s", async mount => {
  const { call, requests } = setup({ mount });
  expect(await call("onedrive_read", { relativePath: logical, mode: "text" })).toMatchObject({ ok: false });
  expect(await call("onedrive_delete", { relativePath: logical })).toMatchObject({ ok: false });
  expect(requests.some(r => r.path.startsWith("/drives/sp/") || r.method !== "GET")).toBe(false);
});

it("rejects an outside item, a different target drive, traversal, and a revoked pin", async () => {
  for (const options of [{ outside: true }, { wrongDrive: true }]) {
    const { call, requests } = setup(options);
    expect(await call("onedrive_delete", { relativePath: logical })).toMatchObject({ ok: false });
    expect(requests.some(r => r.method === "DELETE")).toBe(false);
  }
  const { call, requests, root } = setup();
  expect(await call("onedrive_read", { relativePath: "../Sibling", mode: "text" })).toMatchObject({ ok: false });
  expect(requests).toEqual([]);
  root.shortcut_bindings = [];
  expect(await call("onedrive_read", { relativePath: logical, mode: "text" })).toMatchObject({ ok: false });
});

it("rejects duplicate, traversal and URL-derived policy IDs", () => {
  const { policy, root } = setup();
  for (const bad of [[bindings[0]!, bindings[0]!], [{ ...bindings[0]!, path: "Local/../Elsewhere" }], [{ ...bindings[0]!, drive_id: "https://example.com/tenant" }]]) {
    root.shortcut_bindings = bad;
    expect(() => validatePolicy(policy)).toThrow();
  }
});
