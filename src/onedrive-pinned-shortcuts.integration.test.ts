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
function setup(options: { bypass?: boolean; afterApproval?: () => void; readOnly?: boolean; mount?: "changed" | "cycle" | "replaced" | "missing" | "new"; status?: number; outside?: boolean; wrongDrive?: boolean } = {}) {
  const policy = graphPolicyFixture();
  if (options.bypass) Object.assign(policy.rules, { criticalApprovalsByService: { onedrive: false } });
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
    if (path.includes("/search(")) return Response.json(items.get("index") ?? { value: path.includes("/library/") ? [report] : [] });
    return items.has(path) ? Response.json(items.get(path)) : new Response(null, { status: 404 });
  }));
  const descriptions: string[] = [];
  let sequence = 0;
  async function call(toolName: string, params: Record<string, unknown>, decision: "allow-once" | "deny" = "allow-once") {
    const toolCallId = "pinned-" + ++sequence;
    const input = { rootLabel: root.label, ...params };
    const gate = await before({ toolName, toolCallId, params: input }, context);
    if (gate?.block) return { ok: false, error: gate.blockReason };
    if (gate?.requireApproval) {
      descriptions.push(gate.requireApproval.description);
      if (toolName === "onedrive_delete") expect(gate.requireApproval.allowedDecisions).toEqual(["allow-once", "deny"]);
      expect(options.bypass).not.toBe(true);
      await gate.requireApproval.onResolution(decision);
      options.afterApproval?.();
      if (decision === "deny") return { ok: false, error: "denied_by_host" };
    }
    return (await registry[toolName].execute(toolCallId, gate?.params ?? input)).details;
  }
  return { call, requests, root, policy, items, descriptions };
}

it.each(["full_text", "provider"])("downloads a %s hit using live ancestry without path hints", async mode => {
  const { call, items, root, requests } = setup({ readOnly: true });
  delete root.shortcut_bindings;
  root.path = "/Projects";
  const name = "Müller #10%.txt";
  const file = { id: "hit", name, size: 5, file: { mimeType: "text/plain" },
    parentReference: { driveId: "one", id: "folder" } };
  items.set("index", { value: [{ ...file, webUrl: "https://example.sharepoint.com/Excluded/fake" }] });
  items.set("/drives/one/items/hit", file);
  items.set("/drives/one/items/folder", { id: "folder", name: "2025", folder: {},
    parentReference: { driveId: "one", id: "root" } });
  items.set("/drives/one/items/root:/2025/" + name + ":", file);
  const found = await call("onedrive_search", { query: "needle", mode });
  expect(found).toMatchObject({ ok: true, items: [{ root_label: root.label, relative_path: "2025/" + name,
    downloadable: true, source: "provider_index", verification: "scope_only", is_folder: false }] });
  expect(requests).toHaveLength(4); // index + leaf + parent + root, no extra path calls
  const hit = found.items[0];
  expect(await call("onedrive_download", { rootLabel: hit.root_label, relativePath: hit.relative_path }))
    .toMatchObject({ ok: true, bytes: 5 });
  expect(requests.filter(r => r.path.includes("/search("))).toHaveLength(1);
});

it("marks missing live names partial, keeps folders distinct and hides foreign hits", async () => {
  const { call, items, root } = setup({ readOnly: true });
  delete root.shortcut_bindings;
  root.path = "/Projects";
  const parentReference = { driveId: "one", id: "root" };
  const folder = { id: "folder", name: "2025", folder: {}, parentReference };
  const file = { id: "hit", file: {}, parentReference };
  items.set("index", { value: [folder, { ...file, name: "receipt.txt", webUrl: "https://example.sharepoint.com/secret" },
    { id: "excluded", name: "secret", parentReference: { driveId: "foreign" } }] });
  items.set("/drives/one/items/hit", file);
  items.set("/drives/one/items/folder", folder);
  const found = await call("onedrive_search", { query: "needle", mode: "full_text" });
  expect(found).toMatchObject({ scan_complete: false, coverage: { status: "partial", unresolved_paths: 1 },
    items: [{ is_folder: true, downloadable: false, relative_path: "2025" },
      { downloadable: false, relative_path: null, recovery: expect.stringContaining("onedrive_list") }] });
  expect(JSON.stringify(found)).not.toContain("secret");
});

it("resolves a missing shortcut parent hint by ID then verifies the alias forward", async () => {
  const { call, items, requests } = setup({ readOnly: true });
  items.set("index", { value: [{ id: "report", name: "Report.txt", parentReference: { driveId: "sp", id: "deep" } }] });
  items.set("/drives/sp/items/deep", items.get("/drives/sp/items/library:/Deep:"));
  const found = await call("onedrive_search", { query: "needle", mode: "full_text", relativePath: "Local/Shared" });
  expect(found.items[0]).toMatchObject({ downloadable: true, relative_path: logical });
  expect(requests.filter(r => r.path === "/drives/sp/items/deep")).toHaveLength(1);
  expect(await call("onedrive_download", { relativePath: found.items[0].relative_path })).toMatchObject({ ok: true, bytes: 5 });
});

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

it.each([true, false])("recycles a linked folder using the common delete grant (empty: %s)", async empty => {
  const { call, requests, items } = setup();
  const deep = items.get("/drives/sp/items/library:/Deep:") as any;
  deep.folder.childCount = empty ? 0 : 1;
  if (empty) items.set("/drives/sp/items/deep/children", { value: [] });
  const params = { relativePath: "Local/Shared/Deep", folder: true };
  expect(await call("onedrive_delete", params, "deny")).toMatchObject({ error: "denied_by_host" });
  expect(await call("onedrive_delete", { relativePath: params.relativePath })).toMatchObject({ ok: false });
  expect(await call("onedrive_delete", params)).toMatchObject({ ok: true });
  expect(requests.filter(r => r.method === "DELETE")).toEqual([{ method: "DELETE", path: "/drives/sp/items/deep", ifMatch: '"v1"' }]);
});

it.each(["bypass", "drift", "denied", "mount", "incomplete", "nested link"])("folder delete: %s", async mode => {
  const { call, items, requests } = setup({ bypass: mode === "bypass", readOnly: mode === "denied",
    afterApproval: () => { if (mode === "drift") (items.get("/drives/sp/items/deep/children") as any).value[0].eTag = '"changed"'; } });
  (items.get("/drives/sp/items/library:/Deep:") as any).folder.childCount = mode === "incomplete" ? 2 : 1;
  if (mode === "nested link") (items.get("/drives/sp/items/deep/children") as any).value[0].remoteItem = {};
  const result = await call("onedrive_delete", { relativePath: mode === "mount" ? "Local/Shared" : "Local/Shared/Deep", folder: true });
  expect(result.ok).toBe(mode === "bypass");
  expect(requests.filter(r => r.method === "DELETE")).toHaveLength(mode === "bypass" ? 1 : 0);
});

it.each(["文", "a"])("bounds the final linked folder delete prompt without hiding the leaf or scope (%s)", async character => {
  const { call, items, descriptions, requests, root } = setup();
  const mount = "Shared" + "x".repeat(220);
  root.shortcut_bindings![0]!.path = "Local/" + mount;
  const alias = items.get("/drives/one/items/local:/Shared:") as any;
  alias.name = mount;
  items.set("/drives/one/items/local:/" + mount + ":", alias);
  const leaf = character.repeat(165) + "-Test";
  const deep = items.get("/drives/sp/items/library:/Deep:") as any;
  deep.name = leaf;
  deep.folder.childCount = 0;
  items.set("/drives/sp/items/library:/" + leaf + ":", deep);
  items.set("/drives/sp/items/deep/children", { value: [] });
  expect(await call("onedrive_delete", { relativePath: "Local/" + mount + "/" + leaf, folder: true }, "deny"))
    .toMatchObject({ error: "denied_by_host" });
  expect(requests.some(r => r.method === "DELETE")).toBe(false);
  expect(requests.some(r => r.path === "/drives/one/items/local:/" + mount + ":")).toBe(true);
  expect(requests.some(r => r.path === "/drives/sp/items/library:/" + leaf + ":")).toBe(true);
  const card = descriptions[0]!;
  expect(card.length).toBeLessThanOrEqual(512);
  expect(Buffer.byteLength(card)).toBeLessThanOrEqual(512);
  for (const part of ["-Test", "ALL contents", "0 descendants", "original", "Local/Shared", "Connection:"])
    expect(card).toContain(part);
});

it.each([true, false])("405: deduplicates linked aliases but not same-ID local hits (omitted=%s)", async omitted => {
  const { call, items, root, requests } = setup({ readOnly: true });
  const children = items.get("/drives/one/items/local/children") as { value: unknown[] };
  const mirror = { ...items.get("/drives/one/items/local:/Shared:") as object, id: "mirror", name: "Mirror" };
  items.set("/drives/one/items/local:/Mirror:", mirror);
  root.shortcut_bindings!.push({ ...bindings[0]!, path: "Local/Mirror", alias_item_id: "mirror" });
  if (!omitted) children.value.push(mirror);
  Object.assign(items.get("/drives/one/items/localdeep:/Report.txt:") as object, { id: "report" });
  const params = { query: "Report.txt", mode: "filename_exact", findAll: true, limit: 1 };
  const paths: string[] = [];
  let continuation: string | undefined;
  do {
    const page = await call("onedrive_search", { ...params, ...(continuation ? { continuation } : {}) });
    expect(page.ok).toBe(true);
    for (const hit of page.items) {
      expect(hit.id).toBe("report");
      paths.push(hit.relative_path);
    }
    continuation = page.continuation;
    expect(requests.length).toBeLessThan(200);
  } while (continuation);
  expect(paths).toHaveLength(2);
  expect(paths).toContain("Local/Deep/Report.txt");
  expect(paths.some(path => /^Local\/(Shared|Mirror)\/Deep\/Report\.txt$/.test(path))).toBe(true);
  expect(requests.some(r => r.path === "/drives/one/items/local:/Mirror:")).toBe(true);
  expect(requests.every(r => r.method === "GET" && !r.path.endsWith("/content"))).toBe(true);
});

it.each([false, true])("405: cold exact root lookup reconciles an omitted sole binding (retargeted=%s)", async changed => {
  const { call, items, requests } = setup({ readOnly: true, ...(changed ? { mount: "changed" as const } : {}) });
  const children = items.get("/drives/one/items/local/children") as { value: unknown[] };
  children.value.pop();
  const result = await call("onedrive_search", { query: "Report.txt", mode: "filename_exact", findAll: true });
  expect(result).toMatchObject({ ok: true, items: changed
    ? [{ relative_path: "Local/Deep/Report.txt" }]
    : [{ relative_path: "Local/Deep/Report.txt" }, { relative_path: logical }] });
  expect(requests.some(r => r.path === "/drives/one/items/local:/Shared:")).toBe(true);
  if (changed) {
    expect(result.scan_complete).toBe(false);
    expect(requests.some(r => r.path.startsWith("/drives/sp/"))).toBe(false);
  }
});
it.each([true, false])("reuses a listed SharePoint DOCX path for reads (name lookup: %s)", async byName => {
  const { call, items, requests } = setup({ readOnly: true });
  const doc = { name: "Guide résumé.docx", id: "doc@1", size: 5, parentReference: { driveId: "sp", id: "deep" },
    file: { mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" } };
  items.set("/drives/sp/items/deep/children", { value: [doc] });
  if (byName) items.set("/drives/sp/items/deep:/" + doc.name + ":", doc);
  items.set("/drives/sp/items/doc@1", doc);
  const listed = await call("onedrive_list", { relativePath: "Local/Shared/Deep" });
  const relativePath = listed.items[0].relative_path;
  expect(relativePath).toBe("Local/Shared/Deep/" + doc.name);
  expect(await call("onedrive_read", { relativePath, mode: "metadata" })).toMatchObject({
    ok: true, item: { id: doc.id, relative_path: relativePath },
  });
  expect(await call("onedrive_read", { relativePath, mode: "digest" })).toMatchObject({
    ok: true, sha256: "2cf24dba5fb0a30e26e83b2ac5b9e29e1b161e5c1fa7425e73043362938b9824",
  });
  expect(await call("onedrive_download", { relativePath })).toMatchObject({ ok: true, bytes: 5 });
  expect(requests.filter(r => r.path.endsWith("/content")).map(r => r.path))
    .toEqual(Array(2).fill("/drives/sp/items/doc@1/content"));
  if (!byName) {
    items.set("/drives/sp/items/doc@1", { ...doc, parentReference: { driveId: "sp", id: "other" } });
    requests.length = 0;
    expect(await call("onedrive_download", { relativePath })).toMatchObject({ ok: false });
    expect(requests.some(r => r.path.endsWith("/content"))).toBe(false);
  }
});

it("does not recover a forbidden SharePoint leaf from its parent listing", async () => {
  const { call, requests } = setup({ readOnly: true });
  const provider = vi.mocked(fetch).getMockImplementation()!;
  vi.mocked(fetch).mockImplementation((input, init) =>
    decodeURIComponent(String(input)).includes("/items/deep:/Report.txt:")
      ? Promise.resolve(new Response(null, { status: 403 })) : provider(input, init));
  expect(await call("onedrive_download", { relativePath: logical })).toMatchObject({ ok: false });
  expect(requests.some(r => /children|content/.test(r.path))).toBe(false);
});

it("rejects ambiguous SharePoint leaf identities before reading content", async () => {
  const { call, items, requests } = setup({ readOnly: true });
  const path = "/drives/sp/items/deep:/Report.txt:";
  const file = items.get(path) as object;
  items.delete(path);
  items.set("/drives/sp/items/deep/children", { value: [file, { ...file, id: "another" }] });
  expect(await call("onedrive_read", { relativePath: logical, mode: "digest" })).toMatchObject({ ok: false });
  expect(requests.some(r => r.path === "/drives/sp/items/deep/children")).toBe(true);
  expect(requests.some(r => r.path.endsWith("/content"))).toBe(false);
});
