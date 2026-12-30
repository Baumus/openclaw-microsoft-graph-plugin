import { randomBytes } from "node:crypto";
import { mkdtempSync, readFileSync, readdirSync, realpathSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, beforeEach, expect, it, vi } from "vitest";
import { catalogReadScope, manageOneDriveCatalog as manage, readOneDriveCatalog as read } from "./onedrive-catalog.js";
import { syncOneDriveCatalog as sync, inspectOneDriveCatalog as inspect, inspectDiscoveryWindow, type SyncAccess } from "./onedrive-sync.js";

const graph = "https://graph.microsoft.com/v1.0";
const root = "/drives/A/root/delta";
const linked = "/drives/B/items/b/children";
const nested = "/drives/C/items/c/delta";
const child = "/drives/B/items/sub/children";
const attempted: string[] = [];
let access: SyncAccess;
let allowed = true;
let replies: Response[];
const opts = { token: "fixture", fetchFn: (async (input, init) => {
  attempted.push(String(input));
  if (init?.redirect !== "error" || init.method !== "GET" || !replies.length) throw Error();
  return replies.shift()!;
}) as typeof fetch };
beforeEach(() => {
  attempted.length = 0;
  replies = [];
  allowed = true;
  access = {
    directory: realpathSync(mkdtempSync(join(tmpdir(), "sync-test-"))), key: randomBytes(32),
    account: "example", root: "root", agent: "agent", sessionGrant: "session",
    bindingRevision: "pins", policyRevision: "policy", principal: "principal",
    anchor: { drive: "A", item: "a" },
    authorized: () => allowed,
    grant: ({ target, source }) => {
      if (!source && target.drive === "A" && target.item === "a") return "root";
      if (source?.drive === "A" && target.drive === "B" && target.item === "b") return "children";
      if (source?.drive === "B" && target.drive === "C" && target.item === "c") return "subtree";
    },
    contains: (_, folder) => folder.drive === "B" && ["b", "sub"].includes(folder.item),
  };
});
afterEach(() => {
  vi.useRealTimers();
  rmSync(access.directory, { force: true, recursive: true });
});

function item(id: string, parent: string, name: string, kind = "file") {
  return { id, parentReference: { id: parent }, name, lastModifiedDateTime: "2026-01-01T00:00:00Z", eTag: "v1",
    ...(kind === "file" ? { file: {} } : kind === "folder" ? { folder: {} }
      : { remoteItem: { folder: {}, id: kind.toLowerCase(), parentReference: { driveId: kind } } }) };
}
function delta(path: string, value: unknown[]) {
  return Response.json({ value, "@odata.deltaLink": graph + path + "(token='position')" });
}
function children(value: unknown[]) { return Response.json({ value }); }
function paths() { return attempted.map(url => url.split("?")[0].split("(")[0]); }

it.each(["file", "folder"])("does not claim complete coverage for an omitted remote %s", async kind => {
  manage(access, "enable");
  const remoteItem = { [kind]: {}, id: "other", parentReference: { driveId: "D" } };
  replies.push(delta(root, [{ ...item("alias", "a", "Alias"), remoteItem }]));
  expect((await sync(access, opts)).status).toBe("fresh");
  expect(read(access)).toMatchObject({ items: [], targets: [{ coverage: "partial" }] });
  expect(paths()).toEqual([graph + root]);
});

it("compares replay with a fresh independent tree walk after each change", async () => {
  manage(access, "enable");
  const tree: Record<string, ReturnType<typeof item>[]> = {
    a: [item("one", "a", "One", "B"), item("two", "a", "Two", "B"), item("p", "a", "Old", "folder")],
    p: [item("doc", "p", "Local")],
    b: [item("sub", "b", "Sub", "folder")],
    sub: [item("link", "sub", "Nested", "C")],
    c: [item("deep", "c", "Before")],
  };
  function walk(id: string, prefix = ""): string[] {
    return tree[id].flatMap(row => {
      const path = prefix + row.name;
      if ("remoteItem" in row) return walk(row.remoteItem.id, path + "/");
      return "folder" in row ? [path, ...walk(row.id, path + "/")] : [path];
    });
  }
  async function replay(changes: unknown[], deep: unknown[]) {
    attempted.length = 0;
    replies.push(delta(root, changes), children(tree.b), children(tree.sub), delta(nested, deep));
    expect((await sync(access, opts)).status).toBe("fresh");
    expect(paths()).toEqual([root, linked, child, nested].map(path => graph + path));
    expect(read(access)?.items.flatMap(row => row.aliases).sort()).toEqual(walk("a").sort());
    expect(read(access)?.targets.map(t => t.coverage)).toEqual(["complete", "partial", "complete"]);
  }
  await replay([...tree.a, ...tree.p], tree.c);
  tree.c[0].name = "OnlyLinked";
  await replay([], tree.c);
  expect(attempted[0]).toBe(graph + root + "(token='position')");
  tree.a[2].name = "New";
  await replay([tree.a[2], tree.a[2]], []);
  const moved = item("doc", "a", "Moved");
  tree.p = [];
  tree.a.splice(2, 1, moved);
  await replay([{ id: "p", deleted: {} }, moved], []);
  tree.c = [];
  await replay([], [{ id: "deep", deleted: {} }]);
  replies.push(delta(root, [item("one", "a", "One", "X"), { id: "two", deleted: {} }]));
  attempted.length = 0;
  expect((await sync(access, opts)).status).toBe("fresh");
  expect(paths()).toEqual([graph + root]);
  expect(read(access)?.targets).toHaveLength(1);
  expect(read(access)?.items.map(x => x.name)).toEqual(["Moved"]);
});

it("resumes sealed pages, rechecks revoked authority and never enables itself", async () => {
  expect((await sync(access, opts)).status).toBe("disabled");
  expect(readdirSync(access.directory)).toEqual([]);
  manage(access, "enable");
  expect(inspect(access).status).toBe("missing");
  expect((await sync(access, { ...opts, maintenance: true })).status).toBe("disabled");
  expect(attempted).toEqual([]);
  replies.push(Response.json({ value: [item("x", "a", "Secret")], "@odata.nextLink": graph + root + "?token=private" }));
  expect((await sync(access, { ...opts, pages: 1 })).status).toBe("rebuilding");
  expect(read(access)).toBeUndefined();
  const bytes = readFileSync(join(access.directory, readdirSync(access.directory)[0]));
  for (const word of ["Secret", "private"]) expect(bytes.includes(word)).toBe(false);
  replies.push(delta(root, []));
  expect((await sync({ ...access }, opts)).status).toBe("fresh");
  expect(attempted[1]).toBe(graph + root + "?token=private");
  expect(read(access)?.items[0].name).toBe("Secret");
  allowed = false;
  expect(read(access)).toBeUndefined();
  expect((await sync(access, opts)).status).toBe("unavailable");
  expect(attempted).toHaveLength(2);
});

it("suppresses a revoked link before a read or maintenance status and drops its unit on refresh", async () => {
  manage(access, "enable");
  replies.push(delta(root, [item("one", "a", "One", "B")]), children([item("doc", "b", "Hidden")]));
  expect((await sync(access, opts)).status).toBe("fresh");
  access.grant = route => route.source ? undefined : "root";
  expect(read(access)).toBeUndefined();
  expect(inspect(access)).toEqual({ status: "missing" });
  replies.push(delta(root, []));
  expect((await sync(access, { ...opts, maintenance: true, allowMaintenance: true })).status).toBe("fresh");
  expect(paths()).toEqual([graph + root, graph + linked, graph + root]);
  expect(read(access)?.items).toEqual([]);
});

it("does not restore disabled state after an in-flight response", async () => {
  manage(access, "enable");
  const fetchFn = async () => {
    manage(access, "disable");
    return delta(root, [item("x", "a", "Hidden")]);
  };
  expect((await sync(access, { ...opts, fetchFn })).status).toBe("unavailable");
  expect(inspect(access)).toEqual({ status: "disabled" });
  expect(readdirSync(access.directory)).toEqual([]);
});

it("drops a prior successful snapshot on 403", async () => {
  manage(access, "enable");
  replies.push(delta(root, [item("x", "a", "Hidden")]), new Response(null, { status: 403 }));
  await sync(access, opts);
  expect((await sync(access, opts)).status).toBe("unavailable");
  expect(read(access)).toBeUndefined();
  expect(inspect(access).status).toBe("missing");
});

it("stops a repeated cursor and does not commit its page", async () => {
  manage(access, "enable");
  for (let i = 0; i < 2; i++) replies.push(Response.json({
    value: [item(String(i), "a", "Item" + i)], "@odata.nextLink": graph + root + "?token=loop",
  }));
  expect((await sync(access, opts)).status).toBe("unavailable");
  expect(attempted).toHaveLength(2);
  expect(read(access)).toBeUndefined();
  replies.push(delta(root, []));
  await sync(access, opts);
  expect(read(access)?.items.map(x => x.name)).toEqual(["Item0"]);
});

function folderOnly() {
  access.anchor = { drive: "B", item: "b" };
  access.grant = () => "children";
  manage(access, "enable");
}
it.each([graph + root + "?token=x", graph + linked + "?$skiptoken=z&$expand=children",
  graph + linked + "?$skiptoken=z#x", graph + child + "?$skiptoken=x",
  "https://example.invalid" + linked + "?$skiptoken=x", graph + linked + "/../children?$skiptoken=x",
])("rejects foreign continuation %s before attempting it", async url => {
  folderOnly();
  replies.push(Response.json({ value: [], "@odata.nextLink": url }));
  expect((await sync(access, opts)).status).toBe("unavailable");
  expect(paths()).toEqual([graph + linked]);
  expect(read(access)).toBeUndefined();
});

it("reconciles paged children without root probes and blocks moved folders", async () => {
  folderOnly();
  replies.push(Response.json({ value: [item("x", "b", "File")], "@odata.nextLink": graph + linked + "?$skiptoken=t" }),
    children([item("sub", "b", "Folder", "folder")]));
  expect((await sync(access, { ...opts, pages: 2 })).status).toBe("rebuilding");
  expect(attempted[1]).toBe(graph + linked + "?$skiptoken=t");
  access.contains = () => false;
  expect((await sync(access, opts)).status).toBe("unavailable");
  expect(paths()).toEqual([graph + linked, graph + linked]);
  expect(read(access)).toBeUndefined();
});

it("bounds maintenance, honors 429 across restart, ignores 410 Location and starts clean", async () => {
  vi.useFakeTimers({ toFake: ["Date"] });
  manage(access, "enable");
  replies.push(delta(root, [item("x", "a", "Old")]), new Response(null, { status: 429, headers: { "Retry-After": "9" } }),
    new Response(null, { status: 410, headers: { Location: graph + linked } }), delta(root, []));
  const run = () => sync(access, { ...opts, maintenance: true, allowMaintenance: true });
  await run(); await run();
  expect(attempted).toHaveLength(1);
  vi.setSystemTime(Date.now() + 300_000);
  expect(inspect(access).status).toBe("stale");
  expect(read(access)).toBeUndefined();
  expect((await run()).status).toBe("throttled");
  vi.setSystemTime(Date.now() + 8000);
  expect((await run()).status).toBe("throttled");
  expect(attempted).toHaveLength(2);
  vi.setSystemTime(Date.now() + 1000);
  expect((await run()).status).toBe("rebuilding");
  expect(read(access)).toBeUndefined();
  expect((await run()).status).toBe("fresh");
  expect(attempted[3]).toBe(attempted[0]);
  expect(read(access)?.items).toEqual([]);
});

it("reserves discovery time without changing read expiry or starting I/O", async () => {
  vi.useFakeTimers({ toFake: ["Date"] });
  manage(access, "enable");
  replies.push(delta(root, [item("x", "a", "Old")]));
  expect((await sync(access, opts)).status).toBe("fresh");
  vi.setSystemTime(Date.now() + 284_999);
  expect(inspectDiscoveryWindow(access).status).toBe("fresh");
  vi.setSystemTime(Date.now() + 1);
  expect(inspectDiscoveryWindow(access).status).toBe("stale");
  expect(inspect(access).status).toBe("fresh");
  expect(read(access)?.items).toHaveLength(1);
  expect(attempted).toHaveLength(1);
  vi.setSystemTime(Date.now() + 15_000);
  expect(read(access)).toBeUndefined();
});

it.each([429, 410])("identifies checkpoint failure while handling HTTP %i", async status => {
  manage(access, "enable");
  const fetchFn = async () => {
    allowed = false;
    return Response.json({ error: "fixture" }, { status });
  };
  expect(await sync(access, { ...opts, fetchFn, maintenance: true, allowMaintenance: true }))
    .toEqual({ status: "unavailable", stage: "checkpoint" });
});

it("persists HTTP 503 Retry-After across maintenance restarts", async () => {
  vi.useFakeTimers({ toFake: ["Date"] });
  manage(access, "enable");
  replies.push(new Response(null, {status:503, headers:{"Retry-After":"9"}}), delta(root, []));
  const run = () => sync(access, {...opts, maintenance:true, allowMaintenance:true});
  const deadline = Date.now()+9000;
  expect(await run()).toMatchObject({status:"throttled", retryAt:deadline});
  vi.setSystemTime(deadline-1);
  expect(await run()).toMatchObject({status:"throttled"});
  expect(attempted).toHaveLength(1);
  vi.setSystemTime(deadline);
  await run();
  expect(attempted).toHaveLength(2);
});

it("406: resumes a throttled source independently while its sibling finishes", async () => {
  vi.useFakeTimers({ toFake: ["Date"] });
  const grant = access.grant;
  access.grant = route => route.source?.drive === "A" && route.target.drive === "C" &&
    route.target.item === "c" ? "subtree" : grant(route);
  manage(access, "enable");
  replies.push(delta(root, [item("x", "a", "Local"), item("one", "a", "One", "B"), item("two", "a", "Two", "C")]),
    new Response(null, {status: 429, headers: {"Retry-After": "9"}}),
    delta(nested, [item("doc", "c", "Sibling")]), children([item("doc", "b", "Recovered")]));
  const preview = { ...access, sessionGrant: "preview" };
  const deadline = Date.now() + 9000;
  expect(await sync(access, { ...opts, preview })).toMatchObject({ status: "throttled", retryAt: deadline });
  expect(paths()).toEqual([graph + root, graph + linked, graph + nested]);
  expect(await sync({...access}, { ...opts, preview })).toMatchObject({ status: "throttled", retryAt: deadline });
  expect(attempted).toHaveLength(3);
  expect(read(preview)?.items.filter(row => row.kind === "file").map(row => row.name).sort())
    .toEqual(["Local", "Sibling"]);
  expect(read(preview)?.targets.every(t => t.coverage === "partial")).toBe(true);
  vi.setSystemTime(deadline);
  expect((await sync({...access}, { ...opts, preview })).status).toBe("fresh");
  expect(paths()).toEqual([graph + root, graph + linked, graph + nested, graph + linked]);
  expect(read(access)?.items.filter(row => row.kind === "file").map(row => row.name).sort())
    .toEqual(["Local", "Recovered", "Sibling"]);
});

it.each([false,true])("407: switches generations without extending freshness (expire=%s)", async expire => {
  vi.useFakeTimers({toFake:["Date"]});
  const initial = Date.now();
  manage(access,"enable");
  replies.push(delta(root,[item("x","a","Same"),item("y","a","Old"),item("z","a","Delete")]));
  expect((await sync(access,opts)).status).toBe("fresh");
  const names = () => read(catalogReadScope(access))?.items.map(i=>i.aliases[0]).sort();
  expect(names()).toEqual(["Delete","Old","Same"]);
  vi.setSystemTime(initial + 60000);
  replies.push(Response.json({value:[item("new","a","New"),item("dir","a","Folder","folder"),
    item("y","dir","Moved"),{id:"z",deleted:{}}],"@odata.nextLink":graph+root+"?token=more"}));
  expect((await sync(access,{...opts,pages:1})).status).toBe("rebuilding");
  expect(names()).toEqual(["Delete","Old","Same"]);
  if (expire) {
    vi.setSystemTime(initial + 300000);
    expect(names()).toBeUndefined();
  }
  replies.push(delta(root,[]));
  expect((await sync({...access},opts)).status).toBe("fresh");
  expect(names()).toEqual(["Folder","Folder/Moved","New","Same"]);
});

import { maintenanceTransport } from "./maintenance-transport.js";
import { catalogFreshMs } from "./onedrive-catalog.js";

it("453: mixed replay and live pages expire at the original batch deadline", async () => {
  vi.useFakeTimers();
  const pool = maintenanceTransport(), generation = Symbol();
  const original = Date.now();
  const follower = {...access, agent:"peer", directory:realpathSync(mkdtempSync(join(tmpdir(),"sync-peer-")))};
  vi.stubGlobal("fetch", opts.fetchFn);
  try {
    manage(access, "enable");
    manage(follower, "enable");
    const first = delta(root, [item("alias","a","Alias","B")]);
    first.headers.set("Date", new Date(original + 86400000).toUTCString());
    replies.push(first, children([item("old","b","Old")]), children([item("new","b","New")]));
    const leader = pool.begin(generation, access.root, access.agent, () => true);
    const maintenance = {token:opts.token, maintenance:true, allowMaintenance:true};
    const recorded = await sync(access, {...maintenance, fetchFn:leader.request, observationCeiling:leader.startedAt});
    expect(recorded.status).toBe("fresh");
    leader.finish(recorded.status === "fresh");
    expect(paths()).toEqual([graph + root, graph + linked]);
    await vi.advanceTimersByTimeAsync(4000);
    const peer = pool.begin(generation, follower.root, follower.agent, () => true);
    const mixed = await sync(follower, {...maintenance, observationCeiling:peer.startedAt,
      fetchFn:(url,init) => peer.request(url, String(url).startsWith(graph + linked)
        ? {...init, headers:{...init?.headers, Prefer:"synthetic"}} : init)});
    peer.finish(mixed.status === "fresh");
    expect(mixed.status).toBe("fresh");
    expect(paths()).toEqual([graph + root, graph + linked, graph + linked]);
    expect(read(follower)?.items.flatMap(i=>i.aliases)).toContain("Alias/New");
    expect(read(follower)?.targets.map(t=>t.observedAt)).toEqual([original,original]);
    vi.setSystemTime(original + catalogFreshMs - 1);
    expect(read(follower)).toBeDefined();
    vi.setSystemTime(original + catalogFreshMs);
    expect(read(follower)).toBeUndefined();
    expect(inspect(follower)).toMatchObject({status:"stale", lastSync:original,
      units:[{status:"stale"},{status:"stale"}]});
  } finally {
    pool.clear();
    vi.unstubAllGlobals();
    rmSync(follower.directory,{force:true,recursive:true});
  }
});
