import {it,expect,vi,afterEach} from "vitest";
import {createHash,randomBytes,createHmac} from "node:crypto";
import {readFileSync, readdirSync, mkdirSync, writeFileSync, mkdtempSync, realpathSync, rmSync,statSync} from "node:fs";
import {tmpdir} from "node:os";
import {join} from "node:path";
import {createVaultCredential} from "./credential-vault.js";
import {graphPolicyFixture} from "./fixtures/graph-access-policy.js";
const mod=process.env.RC_ENTRY ? await import(process.env.RC_ENTRY) : {};
const previous=process.env.RC_PREVIOUS ? await import(process.env.RC_PREVIOUS) : undefined;
const {default:entry,manageOneDriveCatalog,bindOneDriveCatalogSearch}=mod;
const dirs:string[]=[];
afterEach(()=>{vi.useRealTimers();vi.unstubAllGlobals();vi.unstubAllEnvs();for(const dir of dirs)rmSync(dir,{recursive:true,force:true})});
const key=randomBytes(32).toString("base64url");
let rotations=0;
function fixture(enabled = true, aliases = false, installed = false,
  legacy?: { label: string; storageAccount?: string; unpinned?: boolean; policyOnly?: boolean }, automatic = false) {
  const policy = graphPolicyFixture();
  const root = policy.services.onedrive.allowed_roots[0];
  delete root.agents_instructions;
  if (installed && !enabled) {
    for (const service of ["calendar", "mail", "todo"] as const) policy.services[service].agents = {};
    delete root.agents.main;
    root.permissions.write = false;
  }
  const paths = aliases ? ["Shared", "Mirror"] : [];
  Object.assign(root, { drive_id: "A", item_id: "a", shortcut_bindings: paths.map(path => ({
    path, alias_drive_id: "A", alias_item_id: path, drive_id: "B", item_id: "b",
  })) });
  if (legacy) root.label = legacy.label;
  if (legacy?.unpinned) {
    root.path = "/";
    delete root.shortcut_bindings;
  }
  const outer = realpathSync(mkdtempSync(join(process.platform === "linux" ? "/tmp" : tmpdir(), "catalog-search-")));
  const directory = join(outer, "private");
  mkdirSync(directory, { mode: 0o700 });
  dirs.push(outer);
  const binding = { account: legacy ? legacy.storageAccount ?? "@legacy" : "work", agent: "fixture-reader", sessionId: "test-session",
    principal: "fixture", root: root.label, sessionGrant: "epoch", key: randomBytes(32), directory,
    subtreeFeeds: [{ drive: "A", item: "a" }, { drive: "B", item: "b" }] };
  const stateDir = directory;
  if (installed && enabled) {
    const hash = createHash("sha256").update(JSON.stringify([binding.account, binding.root, binding.agent])).digest("hex");
    binding.directory = join(stateDir, "onedrive-catalog-" + hash);
    mkdirSync(binding.directory, { mode: 0o700 });
    writeFileSync(binding.directory + ".key", binding.key, { mode: 0o600 });
  }
  if (enabled) expect(manageOneDriveCatalog(binding, "enable")).toBe("enabled");
  const calls: string[] = [];
  const deltaQueries: string[] = [];
  const stamp = { eTag: "v1", lastModifiedDateTime: "2026-03-01T00:00:00Z" };
  const folder = (driveId: string) => ({ id: driveId.toLowerCase(), folder: {}, name: "Library",
    parentReference: { driveId, id: "parent" }, ...stamp });
  const files = ["Müller-007.txt", "Mueller 007.txt", "Muller_007.txt", "007 Müller.txt",
    "Müllre-007.txt", "Müller-7.txt", "Müller-007.csv", "Müller-008.txt"].map((name, i) => ({
      ...stamp, id: "f" + i, name, file: {}, parentReference: aliases ? { driveId: "B", id: "b" } : { driveId: "A", id: "a" },
    }));
  const edges = paths.map(name => ({ ...stamp, id: name, name, folder: {}, remoteItem: folder("B"),
    parentReference: { driveId: "A", id: "a" } }));
  let moved = false, failDelta = false, revoke = false, delay = 0;
  vi.stubGlobal("fetch", async (input: string) => {
    const url = new URL(input);
    if(url.hostname==="login.microsoftonline.com") return Response.json({access_token:"test-"+(++rotations),expires_in:30,scope:"Files.Read",client_info:Buffer.from(JSON.stringify({uid:"11111111-1111-4111-8111-111111111111",utid:"22222222-2222-4222-8222-222222222222"})).toString("base64url")});
    const path = decodeURIComponent(url.pathname.slice("/v1.0".length));
    calls.push(path);
    if (path.endsWith("/delta")) deltaQueries.push(url.search);
    if (delay) await new Promise(resolve => setTimeout(resolve, delay));
    if (path === "/drives/B/items/f0/content") return new Response("hello");
    if (path === "/drives/A/items/f0/children") return Response.json({ value: [] });
    if (revoke && path.includes(":/")) root.agents["fixture-reader"].permissions.read = false;
    for (const drive of ["A", "B"]) {
      const base = "/drives/" + drive + "/items/" + drive.toLowerCase();
      const rows = aliases && drive === "A" ? edges : files;
      if (path === base) return Response.json(folder(drive));
      if (path === base + "/delta" && failDelta) return Response.json({}, { status: 410 });
      if (path === base + "/delta") return Response.json({ value: rows, "@odata.deltaLink": url.origin + url.pathname + "?token=done" });
      if (path === base + "/children") return Response.json({ value: moved ? [] : rows });
      for (const row of rows) if (path === base + ":/" + row.name + ":")
        return Response.json(moved ? { ...row, parentReference: { driveId: drive, id: "outside" } } : row);
    }
    throw Error("unexpected request");
  });
  let tool: any, downloadTool: any;
  const context = { agentId: binding.agent, sessionId: binding.sessionId, sessionKey: "fixture-key" };
  let setup: any;
  const rpc = async (action: string, extra = {}) => {
    const respond = vi.fn();
    await setup({ params: { action, accountId: binding.account, rootLabel: binding.root, agentId: binding.agent, ...extra }, respond });
    return respond.mock.calls[0];
  };
  let service: any;
  const api = {
    ...(automatic ? {registerService(value: any) {service = value;}} : {}),
    registerGatewayMethod(name: string, handler: unknown) {
      if (name === "microsoft-graph.search.setup") setup = handler;
    },
    ...(installed ? { runtime: { state: { resolveStateDir: () => stateDir } } } : {}),
    pluginConfig: { enabled: true, credentialVaultKey:key, ...(legacy
      ? { policy, ...(!legacy.policyOnly && { accounts: { legacy: policy } }) } : { accounts: { work: policy } }) },
    registerTool(factory: any) {
      const t = (typeof factory === "function" ? factory : factory.create)(context);
      if (t.name === "onedrive_search") tool = t;
      if (t.name === "onedrive_download") downloadTool = t;
    },
    on: vi.fn(), logger: { info: vi.fn(), warn: vi.fn(), error: vi.fn() },
  };
  if (!installed) bindOneDriveCatalogSearch(api, [binding]);
  entry.register(api as any);
  const run = async (params: object = {}, signal?: AbortSignal) => (await tool.execute("search", {
    ...(legacy ? { rootLabel: root.label } : { location: "Documents" }),
    query: "MU\u0308LLER-007.txt", findAll: true, ...params,
  }, signal)).details;
  const download = async (hit: any) => (await downloadTool.execute("download", {
    accountId: hit.accountId, rootLabel: hit.root_label, relativePath: hit.relative_path,
  })).details;
  return { service: () => service, config: api.pluginConfig, run, download, rpc, stateDir, calls, deltaQueries, edges, restart: (plugin=entry) => plugin.register({ ...api } as any), root, binding, files, context, slow: () => { delay = 5; }, revokeOnHit: () => { revoke = true; }, move: () => { moved = true; }, expire: () => { failDelta = true; } };
}

it.skipIf(!process.env.RC_ENTRY)("runs packaged worker",async()=>{
 const f=fixture(false,false,true,{label:"library",policyOnly:true},true);
 vi.stubEnv("OPENCLAW_STATE_DIR",f.stateDir);
 await createVaultCredential(f.stateDir,{tenant:"common",clientId:"test",refreshToken:"fixture",scopes:["Files.Read","offline_access"]},key);
 const wait=setTimeout;
 vi.useFakeTimers({toFake:["Date","setTimeout","clearTimeout"]});
 vi.setSystemTime(new Date("2026-12-01T10:00:00Z"));
 const start=Date.now();
 const advance=async(ms:number)=>{await vi.advanceTimersByTimeAsync(ms);await new Promise(r=>wait(r,350))};
 const pages=()=>f.calls.filter(x=>x.endsWith("/children")).length;
 try {
 f.service().start();
 await advance(1000);
 const cold=(await f.rpc("status"))[1];
 expect(cold.catalog.state).toBe("ready");
 const dir=join(f.stateDir,readdirSync(f.stateDir).find(x=>/^onedrive-catalog-[a-f0-9]{64}$/.test(x))!);
 const db=join(dir,readdirSync(dir).find(x=>x.endsWith(".sqlite"))!);
 const writes=()=>readFileSync(db).readUInt32BE(24);
 const initial=writes();
 const built=pages();
 await advance(60000);
 const refresh=pages()-built;
 const changes=writes()-initial;
 const first=await f.run({mode:"filename_ranked",findAll:false,limit:2});
 expect(first.items?.length).toBeGreaterThan(0);
 console.log("cold",JSON.stringify({ready:cold.catalog.lastSync-start,age:Date.now()-cold.catalog.lastSync,rotations,built,refresh,changes,pages:pages(),writes:writes(),allocated:statSync(db).size,first:first.freshness}));
 if (previous) {
   expect(refresh).toBe(0);
   expect(changes).toBe(0);
   expect(first.freshness).toBe("catalog_snapshot");
   await f.service().stop();
   f.restart(previous.default);
   f.service().start();
   await advance(1000);
   expect((await f.rpc("status"))[1].catalog.state).toBe("ready");
   await f.service().stop();
   f.restart();
   f.service().start();
   await advance(1000);
   expect((await f.rpc("status"))[1].catalog.state).toBe("ready");
   expect((await f.rpc("disable"))[1].status).toBe("disabled");
   await f.service().stop();
   const marker=join(f.stateDir,readdirSync(f.stateDir).find(x=>/^onedrive-search-[a-f0-9]{64}$/.test(x))!);
   const disabled=readFileSync(marker,"utf8");
   f.calls.length=0;
   vi.setSystemTime(Date.now()+168*3600000);
   for(const plugin of [entry,previous.default,entry]) {
     f.restart(plugin);
     f.service().start();
     await advance(2000);
     await f.service().stop();
     expect(statSync(db,{throwIfNoEntry:false})).toBeUndefined();
     expect(readFileSync(marker,"utf8")).toBe(disabled);
     expect(f.calls).toHaveLength(0);
   }
 }
 }finally{await f.service().stop()}
},30000);

it.skipIf(!previous)("fences revocation while a packaged page is pending", async()=>{
 const f=fixture(false,false,true,{label:"library",policyOnly:true},true);
 vi.stubEnv("OPENCLAW_STATE_DIR",f.stateDir);
 await createVaultCredential(f.stateDir,{tenant:"common",clientId:"test",refreshToken:"fixture",scopes:["Files.Read","offline_access"]},key);
 const original=fetch, wait=setTimeout;
 let revoked=false;
 vi.stubGlobal("fetch",async(input:string,options:any)=>{
   const response=await original(input,options);
   if(input.includes("/children")){
     f.root.agents["fixture-reader"].permissions.read=false;
     revoked=true;
   }
   return response;
 });
 vi.useFakeTimers({toFake:["Date","setTimeout","clearTimeout"]});
 try {
   f.service().start();
   await vi.advanceTimersByTimeAsync(1000);
   await new Promise(r=>wait(r,750));
   expect(revoked).toBe(true);
   await vi.advanceTimersByTimeAsync(16000);
   expect(readdirSync(f.stateDir).filter(n=>n.startsWith("onedrive-catalog-"))).toEqual([]);
 } finally {await f.service().stop()}
});
