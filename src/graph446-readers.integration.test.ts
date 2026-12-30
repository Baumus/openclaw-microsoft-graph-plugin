import { performance } from "node:perf_hooks";
import * as credentialProof from "./credential.js";
import {randomBytes} from "node:crypto";
import {mkdirSync,realpathSync, mkdtempSync, rmSync} from "node:fs";
import entry from "./index.js";
import {oneDriveAgentsSessionCache as instructions} from "./onedrive-agents-instructions.js";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, expect, it, vi } from "vitest";
import { graphPolicyFixture } from "./fixtures/graph-access-policy.js";

const publishedFeed = vi.hoisted(()=>vi.fn());
vi.mock(import("./connection-feed.js"),async importOriginal=>{
  const original=await importOriginal();
  return {...original,stageFeed:(host,base)=>original.stageFeed({...host,commit:(...args)=>{
    const accepted=host.commit(...args);
    if(accepted) publishedFeed();
    return accepted;
  }},base)};
});
import { DatabaseSync } from "node:sqlite";
const isolated = vi.hoisted(()=>vi.fn<typeof import("./connection-host.js").isolatedGeneration>());
function syntheticLease(){
  vi.spyOn(credentialProof,"catalogPrincipal").mockImplementation((_signal,token)=>token==="test-only" ? "fixture" : undefined);
  const db=new DatabaseSync(":memory:");
  isolated.mockReturnValue(Object.freeze({account:"work",tenant:"demo",principal:"fixture",epoch:"one",db,key:randomBytes(32)}));
  return db;
}
vi.mock("./connection-host.js",()=>({isolatedGeneration:isolated}));
const tpm = vi.hoisted(() => vi.fn<(action: string, id: string, input: Buffer) => Buffer | undefined>());
vi.mock("./onedrive-search-tpm.js", () => ({ tpmCredential: tpm }));
vi.mock("./credential.js", async actual => ({
  ...await actual<typeof import("./credential.js")>(),
  tokenForAuthorizedOperation: vi.fn(async () => "test-only"),
}));
const dirs: string[] = [];
afterEach(() => {
  instructions.clear();
  tpm.mockReset();
  isolated.mockReset();
  vi.unstubAllGlobals();
  vi.unstubAllEnvs();
  vi.restoreAllMocks();
  for (const dir of dirs.splice(0)) rmSync(dir, { recursive: true });
});


const shared = "fixture-reader";
const peer = "peer-reader";
const duplicate = "Twin.pdf";
const hidden = "Private.pdf";

it.each([0, 32])("453: shared maintenance and isolated readers, width=$0", async width => {
  vi.useFakeTimers();
  try {
    const baseline = await exercise(width, "one");
    expect.soft(await exercise(width, "identical")).toEqual(baseline);
    expect.soft(await exercise(width, "overlap")).toEqual(baseline);
  } finally {
    vi.useRealTimers();
  }
});

async function exercise(width: number, kind: "one" | "identical" | "overlap") {
  instructions.clear();
  publishedFeed.mockClear();
  const policy = graphPolicyFixture();
  for (const name of ["calendar", "mail", "todo"] as const) policy.services[name].agents = {};
  const roots = policy.services.onedrive.allowed_roots;
  const readers = kind === "one" ? [shared] : [shared, peer];
  const grant = roots[0].agents[shared];
  const drives = ["A", "B"];
  const stamp = { eTag: "v1", lastModifiedDateTime: "2026-03-01T00:00:00Z" };
  const routes = new Map<string, unknown>();
  const feeds: string[] = [];
  for (const drive of drives) {
    const id = drive.toLowerCase();
    const allowed = drive === "B" && kind === "overlap" ? [shared] : readers;
    const root = { ...roots[0], drive_id: drive, item_id: id, path: "/", label: "library_" + id,
      agents: Object.fromEntries(allowed.map(reader => [reader, grant])) };
    root.permissions.write = false;
    delete root.shortcut_bindings;
    if (drive === "A") roots[0] = root;
    else roots.push(root);

    const base = "/drives/" + drive + "/items/" + id;
    const names = ["AGENTS.md", duplicate, ...(drive === "B" ? [hidden] : []),
      ...Array.from({ length: width }, (_, index) => "Sibling" + index + ".txt")];
    const value = names.map((name, index) => ({ ...stamp, id: id + index, name, size: 20,
      file: {}, parentReference: { driveId: drive, id } }));
    routes.set(base, { ...stamp, id, name: "Library", folder: {}, parentReference: { driveId: drive, id: "parent" } });
    routes.set(base + "/children", { value });
    feeds.push(base + "/delta");
    routes.set(base + "/delta", { value, "@odata.deltaLink": "https://graph.microsoft.com/v1.0" + base + "/delta?token=done" });
    for (const row of value) {
      routes.set(base + ":/" + row.name + ":", row);
      routes.set("/drives/" + drive + "/items/" + row.id, row);
    }
    routes.set(base + ":/AGENTS.md:/content", "Fixture instructions");
    routes.set(base + "0/content", "Fixture instructions");
  }

  const calls: string[] = [];
  const unexpected: string[] = [];
  vi.stubGlobal("fetch", async (input: string) => {
    const path = decodeURIComponent(new URL(input).pathname.slice(5));
    calls.push(path);
    const row = routes.get(path);
    if (!row) unexpected.push(path);
    return typeof row === "string" ? new Response(row) : Response.json(row ?? {}, { status: row ? 200 : 404 });
  });
  const dir = realpathSync(mkdtempSync(join(process.platform === "linux" ? "/tmp" : tmpdir(), "graph453-")));
  dirs.push(dir);
  const stateDir = join(dir, "private");
  mkdirSync(stateDir, { mode: 0o700 });
  const db = syntheticLease();
  const tools: Record<string, Record<string, any>> = Object.fromEntries(readers.map(id => [id, {}]));
  let service: any;
  entry.register({
    registerService(s: any) { service = s; }, registerGatewayMethod: vi.fn(),
    runtime: { state: { resolveStateDir: () => stateDir } },
    pluginConfig: { enabled: true, accounts: { work: policy } },
    registerTool(factory: any) {
      for (const agentId of readers) {
        const tool = (typeof factory === "function" ? factory : factory.create)({
          agentId, sessionId: "session-" + agentId, sessionKey: "key-" + agentId });
        tools[agentId][tool.name] = tool;
      }
    },
    on: vi.fn(), logger: { info: vi.fn(), warn: vi.fn(), error: vi.fn() },
  } as any);
  try {
    service.start();
    await vi.advanceTimersByTimeAsync(15000);
    const background = calls.splice(0).sort();
    expect(background.filter(p => p.endsWith("/delta"))).toEqual(feeds);
    expect(background.some(p => p.endsWith("/content"))).toBe(false);
    expect(publishedFeed).toHaveBeenCalledTimes(2);
    for (const reader of readers) {
      const { onedrive_search: search, onedrive_agents_instructions: ack } = tools[reader];
      for (const root of roots) {
        const scope = { accountId: "work", rootLabel: root.label };
        const params = { ...scope, mode: "filename_exact", findAll: false, search_strategy: "fast" };
        if (!root.agents[reader]) {
          const denied = await search.execute("blocked", { ...params, query: duplicate });
          expect(denied.details).toMatchObject({ ok: false, error: "access_denied" });
          expect(calls).toEqual([]);
          continue;
        }
        const first = (await ack.execute("instructions", scope)).details;
        expect(first.acknowledgementRequired).toBe(true);
        const done = (await ack.execute("accept", { ...scope, acknowledgement: first.acknowledgement })).details;
        expect(done).toMatchObject({ ok: true, acknowledgementRequired: false });
        const drive = root.drive_id;
        const pre = calls.splice(0);
        expect(pre.every(p => p.startsWith("/drives/" + drive + "/items/") && !/\/(children|delta)$/.test(p))).toBe(true);
        const times: number[] = [];
        async function run(query: string) {
          const start = performance.now();
          const result = await search.execute("lookup", { ...params, query });
          times.push(performance.now() - start);
          const paths = calls.splice(0);
          expect(paths.every(p => p.startsWith("/drives/" + drive + "/items/") && !/\/(children|delta)$/.test(p))).toBe(true);
          expect(paths).toHaveLength(query === duplicate || (drive === "B" && query === hidden) ? 3 : 2);
          expect(result.details.ok).toBe(true);
          return { result, paths };
        }
        const absent = await run("Missing.pdf");
        expect(absent.result.details).toMatchObject({ items: [], coverage: { catalog_status: "synced", catalog_no_match: true } });
        const privateOnly = await run(hidden);
        if (drive === "A") {
          expect(privateOnly.paths).toEqual(absent.paths);
          expect(privateOnly.result).toEqual(absent.result);
        } else {
          expect(privateOnly.result.details.items).toMatchObject([{ relative_path: hidden }]);
        }
        const twin = await run(duplicate);
        expect(twin.result.details.items).toMatchObject([{ relative_path: duplicate, id: root.item_id + "1", source: "catalog" }]);
        expect(twin.result.details.continuation).toBeUndefined();
        expect(twin.paths).toContain("/drives/" + drive + "/items/" + root.item_id + ":/" + duplicate + ":");
        console.log(JSON.stringify({ width, kind, reader, drive, background: background.length, pre: pre.length,
          requests: [absent, privateOnly, twin].map(x => x.paths.length), ms: times.map(t => +t.toFixed(2)) }));
      }
    }
    expect(unexpected).toEqual([]);
    return background;
  } finally {
    await service.stop();
    db.close();
  }
}


import { maintenanceTransport } from "./maintenance-transport.js";

const endpoint = "https://graph.microsoft.com/v1.0/drives/A/items/a";
const get = { method: "GET", headers: { authorization: "Bearer synthetic" } };

it("453: containment probes retain distinct observations and never loop within a build", async () => {
  const pool = maintenanceTransport();
  const generation = Symbol();
  let count = 0;
  vi.stubGlobal("fetch", async () => Response.json(++count));
  try {
    for (const reader of [shared, peer]) {
      const job = pool.begin(generation, "root", reader, () => true);
      expect(await (await job.request(endpoint, get)).json()).toBe(1);
      expect(await (await job.request(endpoint, get)).json()).toBe(2);
      if (reader === peer) expect(await (await job.request(endpoint, get)).json()).toBe(3);
      job.finish(true);
    }
    expect(count).toBe(3);
  } finally { pool.clear(); }
});

it.each(["generation", "reader", "root", "auth", "prefer", "query", "failed", "expired", "disposed",
  "unverified", "throttle", "size"])("453: no maintenance reuse after %s", async change => {
  vi.useFakeTimers();
  const pool = maintenanceTransport();
  const generation = Symbol();
  const provider = vi.fn()
    .mockResolvedValueOnce(new Response(change === "size" ? new Uint8Array(4194305) : "first",
      {status:change === "throttle" ? 429 : 200}))
    .mockResolvedValueOnce(new Response("second"));
  vi.stubGlobal("fetch", provider);
  try {
    const first = pool.begin(generation, "root", shared, () => true);
    await (await first.request(endpoint, get)).arrayBuffer();
    first.finish(change !== "failed");
    if (change === "disposed") pool.clear();
    if (change === "expired") await vi.advanceTimersByTimeAsync(5000);
    const next = pool.begin(change === "generation" ? Symbol() : generation,
      change === "root" ? "other" : "root", change === "reader" ? shared : peer, () => change !== "unverified");
    const headers = change === "auth" ? { authorization: "Bearer other" }
      : change === "prefer" ? { ...get.headers, Prefer: "Include-Feature=AddToOneDrive" } : get.headers;
    expect(await (await next.request(endpoint + (change === "query" ? "?changed" : ""), { ...get, headers })).text()).toBe("second");
    expect(provider).toHaveBeenCalledTimes(2);
    next.finish(true);
  } finally { pool.clear(); vi.useRealTimers(); }
});

it.each(["abort", "revoke", "short", "error", "cancel"])("453: discard interrupted recording: %s", async reason => {
  const pool = maintenanceTransport(), generation = Symbol(), abort = new AbortController();
  let current = true;
  let source!: ReadableStreamDefaultController<Uint8Array>;
  const stream = new ReadableStream<Uint8Array>({ start(c) { source = c; c.enqueue(Uint8Array.of(65)); } });
  const provider = vi.fn().mockResolvedValueOnce(new Response(stream, {headers:{"content-length":"2"}}))
    .mockResolvedValueOnce(new Response("fresh"));
  vi.stubGlobal("fetch", provider);
  try {
    const job = pool.begin(generation, "root", shared, () => current);
    const reader = (await job.request(endpoint, {...get, signal:abort.signal})).body!.getReader();
    expect((await reader.read()).value).toEqual(Uint8Array.of(65));
    if (reason === "cancel") await reader.cancel();
    else if (reason === "revoke") {
      current = false;
      source.enqueue(Uint8Array.of(66));
      source.close();
      await reader.read();
      expect((await reader.read()).done).toBe(true);
      current = true;
    } else {
      if (reason === "abort") abort.abort();
      else if (reason === "error") source.error(Error("broken"));
      else source.close();
      await expect(reader.read()).rejects.toThrow();
    }
    job.finish(true); // even an optimistic caller cannot publish a torn recording
    const next = pool.begin(generation, "root", peer, () => true);
    expect(await (await next.request(endpoint, get)).text()).toBe("fresh");
    expect(provider).toHaveBeenCalledTimes(2);
  } finally { pool.clear(); }
});

it.each(["before", "during", "cancel", "revoke", "unread"])("453: interrupt replay: %s", async reason => {
  const pool = maintenanceTransport(), generation = Symbol(), abort = new AbortController();
  let current = true;
  const provider = vi.fn().mockResolvedValueOnce(new Response(new ReadableStream({
    start(c) { c.enqueue(Uint8Array.of(65)); c.enqueue(Uint8Array.of(66)); c.close(); }
  }))).mockResolvedValueOnce(new Response("fresh"));
  vi.stubGlobal("fetch", provider);
  try {
    const first = pool.begin(generation, "root", shared, () => true);
    expect(await (await first.request(endpoint, get)).text()).toBe("AB");
    first.finish(true);
    const next = pool.begin(generation, "root", peer, () => current);
    if (reason === "before") abort.abort();
    const response = next.request(endpoint, {...get, signal:abort.signal});
    if (reason === "before") await expect(response).rejects.toThrow();
    else if (reason === "unread") await response;
    else {
      const reader = (await response).body!.getReader();
      expect((await reader.read()).value).toEqual(Uint8Array.of(65));
      if (reason === "cancel") await reader.cancel();
      else {
        if (reason === "during") abort.abort();
        else current = false;
        await expect(reader.read()).rejects.toThrow();
      }
    }
    expect(provider).toHaveBeenCalledTimes(1);
    next.finish(true);
    const third = pool.begin(generation, "root", "third", () => true);
    expect(await (await third.request(endpoint, get)).text()).toBe("fresh");
  } finally { pool.clear(); }
});

import { catalogWorker } from "./catalog-worker.js";
import { createHash } from "node:crypto";
import { writeFileSync } from "node:fs";
function privateState() {
  const dir = realpathSync(mkdtempSync(join(process.platform === "linux" ? "/tmp" : tmpdir(), "graph453-")));
  dirs.push(dir);
  return dir;
}

it("453: stop clears a populated worker even when restarted with identical generation", async () => {
  vi.useFakeTimers();
  const generation = Symbol(), stateDir = privateState();
  let agent = shared;
  const seen: string[] = [];
  vi.stubGlobal("fetch", async () => new Response(agent));
  const worker = catalogWorker(() => [{stateDir, account:"work", root:"library", agent}], () => "rev",
    async (scope, _signal, current, transport) => {
      const job = transport!.begin(generation, scope.root, scope.agent, current);
      seen.push(await (await job.request(endpoint, get)).text());
      job.finish(true);
      return {state:"ready", freshness:"fresh", complete:true, files:0, lastSync:Date.now()};
    });
  try {
    worker.service.start();
    await vi.advanceTimersByTimeAsync(1000);
    expect(seen).toEqual([shared]);
    await worker.service.stop();
    agent = peer;
    worker.service.start();
    await vi.advanceTimersByTimeAsync(1000);
    expect(seen).toEqual([shared, peer]);
  } finally { await worker.service.stop(); vi.useRealTimers(); }
});

import * as catalog from "./onedrive-catalog.js";
import {searchMode} from "./onedrive-search-setup.js";

it.each(["control", "accounts", "principal", "revoked", "managed", "disabled", "truncated", "broken"])(
  "453: registered worker boundary: %s", async scenario => {
  vi.useFakeTimers();
  const stateDir = privateState();
  const publications: string[] = [];
  const observations: { started: number; unit: number; target: number; attempt?: number }[] = [];
  publishedFeed.mockClear();
  const save = catalog.saveCatalogProgress;
  vi.spyOn(catalog, "saveCatalogProgress").mockImplementation((scope, snapshot, expected) => {
    const accepted = save(scope, snapshot, expected);
    if (accepted && snapshot.items.some(i => i.name === duplicate)) {
      publications.push(scope.account + "/" + scope.agent);
      const sync = snapshot.sync!;
      observations.push({started:sync.started, unit:sync.units[0].observedAt,
        target:snapshot.targets[0].observedAt, attempt:sync.units[0].lastAttempt});
    }
    return accepted;
  });
  const label = "library_a";
  function account(readers: string[]) {
    const policy = graphPolicyFixture();
    for (const name of ["calendar", "mail", "todo"] as const) policy.services[name].agents = {};
    const root = policy.services.onedrive.allowed_roots[0];
    const grant = root.agents[shared];
    Object.assign(root, {drive_id:"A", item_id:"a", path:"/", label,
      agents:Object.fromEntries(readers.map(id => [id,grant]))});
    root.permissions.write = false;
    delete root.shortcut_bindings;
    policy.services.onedrive.allowed_roots = [root];
    return policy;
  }
  const work = account(scenario === "accounts" ? [shared] : [shared,peer]);
  const accounts = scenario === "accounts" ? {work, other:account([peer])} : {work};
  const leases = new Map(Object.keys(accounts).map(id => [id, Object.freeze({
    account:id, tenant:"demo", principal:"fixture", epoch:"one", key:randomBytes(32), db:new DatabaseSync(":memory:")
  })]));
  isolated.mockImplementation((_dir,id) => leases.get(id));
  let principal = "fixture";
  vi.spyOn(credentialProof,"catalogPrincipal").mockImplementation(() => principal);
  if (scenario === "managed" || scenario === "disabled") {
    const id = createHash("sha256").update(JSON.stringify(["work", label, peer])).digest("hex");
    writeFileSync(join(stateDir,"onedrive-search-"+id),scenario,{mode:0o600});
    expect(searchMode({stateDir, account:"work", agent:peer, root:label})).toBe(scenario);
  }
  const base = "/drives/A/items/a";
  const stamp = {eTag:"v1", lastModifiedDateTime:"2026-03-01T00:00:00Z"};
  const value = [{...stamp, id:"a1", name:duplicate, file:{}, size:20, parentReference:{driveId:"A",id:"a"}}];
  let listings = 0, probes = 0;
  const unexpected:string[] = [];
  vi.stubGlobal("fetch", async (input:string) => {
    const path = new URL(input).pathname.slice(5);
    if (path === base + "/delta") return Response.json({value,
      "@odata.deltaLink":"https://graph.microsoft.com/v1.0"+base+"/delta?token=done"});
    if (path === base) {
      probes++;
      return Response.json({...stamp, id:"a", name:"Library", folder:{}, parentReference:{driveId:"A",id:"parent"}});
    }
    if (path === base + "/children") {
      listings++;
      if (listings === 1 && scenario === "truncated")
        return Response.json({value},{headers:{"content-length":"9999"}});
      if (listings === 1 && scenario === "broken") return new Response(new ReadableStream({
        start(c) { c.enqueue(new TextEncoder().encode(JSON.stringify({value}))); },
        pull(c) { c.error(Error("broken")); }
      }));
      return Response.json({value});
    }
    unexpected.push(path);
    return new Response(null,{status:404});
  });
  let service!: ReturnType<typeof catalogWorker>["service"];
  entry.register({
    registerService(s:typeof service) { service=s; }, registerGatewayMethod:vi.fn(), registerTool:vi.fn(),
    runtime:{state:{resolveStateDir:()=>stateDir}}, pluginConfig:{enabled:true, accounts},
    on:vi.fn(), logger:{info:vi.fn(),warn:vi.fn(),error:vi.fn()}
  } as any);
  try {
    service.start();
    await vi.advanceTimersByTimeAsync(2000);
    const interrupted = scenario === "truncated" || scenario === "broken";
    expect(listings).toBe(1);
    expect(publications).toEqual(interrupted ? [] : ["work/"+shared]);
    const recordedAt = Date.now();
    // Simulate an additional scheduling delay inside the five-second batch.
    if (scenario === "control" || scenario === "managed") vi.setSystemTime(recordedAt + 2500);
    if (scenario === "revoked") delete work.services.onedrive.allowed_roots[0].agents[peer];
    if (scenario === "principal") principal = "different";
    await vi.advanceTimersByTimeAsync(3000);
    if (scenario === "control" || scenario === "managed") {
      const attemptedAt = recordedAt + 3500;
      const observedAt = scenario === "control" ? recordedAt : attemptedAt;
      expect(observations).toEqual([
        {started:recordedAt, unit:recordedAt, target:recordedAt, attempt:recordedAt},
        {started:observedAt, unit:observedAt, target:observedAt, attempt:attemptedAt}
      ]);
    }
    if (scenario === "accounts") expect(publishedFeed).toHaveBeenCalledTimes(2);
    const blocked = scenario === "disabled" || scenario === "revoked";
    const live = !blocked && scenario !== "control";
    expect(listings).toBe(live ? 2 : 1);
    if (!interrupted) expect(probes).toBe(live ? 6 : 3);
    expect(publications).toEqual([
      ...(interrupted ? [] : ["work/"+shared]),
      ...(blocked ? [] : [(scenario === "accounts" ? "other/" : "work/")+peer])
    ]);
    expect(unexpected).toEqual([]);
  } finally {
    await service.stop();
    for (const lease of leases.values()) lease.db.close();
    vi.useRealTimers();
  }
});
