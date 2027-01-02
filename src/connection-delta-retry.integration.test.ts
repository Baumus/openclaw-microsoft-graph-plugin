import { randomBytes } from "node:crypto";
import { mkdirSync, mkdtempSync, realpathSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { DatabaseSync } from "node:sqlite";
import { expect, it, vi } from "vitest";
import * as queues from "./connection-queue.js";
import entry from "./index.js";
import { oneDriveAgentsSessionCache as instructions } from "./onedrive-agents-instructions.js";
import { graphPolicyFixture } from "./fixtures/graph-access-policy.js";

const isolated = vi.hoisted(() => vi.fn<typeof import("./connection-host.js").isolatedGeneration>());
vi.mock("./connection-host.js", () => ({ isolatedGeneration: isolated }));
vi.mock("./onedrive-search-tpm.js", () => ({ tpmCredential: vi.fn() }));
vi.mock("./credential.js", async actual => ({
  ...await actual<typeof import("./credential.js")>(),
  tokenForAuthorizedOperation: vi.fn(async () => "test-only"),
  catalogPrincipal: (_signal: unknown, token: string) => token === "test-only" ? "fixture" : undefined,
}));

it.each([
  {seeded:false, retries:1, delay:0},
  {seeded:true, retries:1, delay:0},
  {seeded:false, retries:2, delay:2000},
])("450: registered delta retry seeded=$seeded retries=$retries", async ({seeded,retries,delay}) => {
  const factory=vi.spyOn(queues,"connectionQueue");
  vi.useFakeTimers({toFake:["Date","setTimeout","clearTimeout","setInterval","clearInterval"]});
  const outer = realpathSync(mkdtempSync(join(process.platform === "linux" ? "/tmp" : tmpdir(), "long-feed-")));
  const stateDir = join(outer, "private");
  mkdirSync(stateDir, {mode:0o700});
  vi.stubEnv("OPENCLAW_STATE_DIR", stateDir);
  const db = new DatabaseSync(":memory:");
  isolated.mockReturnValue(Object.freeze({account:"work", tenant:"demo", principal:"fixture", epoch:"one", db, key:randomBytes(32)}));
  const policy = graphPolicyFixture();
  const root = policy.services.onedrive.allowed_roots[0]!;
  for (const service of ["calendar","mail","todo"] as const) policy.services[service].agents = {};
  delete root.agents.main;
  root.permissions.write = false;
  Object.assign(root, {drive_id:"A", item_id:"a", path:"/", agents_instructions:"trusted"});
  delete root.shortcut_bindings;
  const agentId = "fixture-reader";
  const scope = {accountId:"work", rootLabel:root.label};
  const stamp = {eTag:"v1", lastModifiedDateTime:"2026-03-01T00:00:00Z"};
  const folder = (driveId:string) => ({...stamp, id:driveId.toLowerCase(), name:"Library", folder:{}, parentReference:{driveId,id:"parent"}});
  const parentReference = {driveId:"A", id:"a"};
  const link = {...stamp, id:"alias", name:"Shared", folder:{}, remoteItem:folder("B"), parentReference};
  const rule = {...stamp, id:"rule", name:"AGENTS.md", file:{}, size:20, parentReference};
  vi.setSystemTime(new Date("2026-04-01T00:00:00Z"));
  // Only numbered B requests incur simulated latency. Page 0 denotes the
  // unchanged follow-up delta; the optional seed is a real terminal response.
  const start = Date.now();
  const elapsed = () => Date.now()-start;
  const roots:number[] = [];
  const pages:{page:number; at:number}[] = [];
  const seeds:number[] = [];
  const bases:string[] = [];
  const failures:number[]=[];
  const file=(page:number)=>({...stamp,id:"p"+page,name:"p"+page+".pdf",file:{},size:1,
    parentReference:{driveId:"B",id:"b"}});
  const listings:string[] = [];
  const unexpected:string[] = [];
  vi.stubGlobal("fetch", async (input:string) => {
    const url = new URL(input);
    const path = decodeURIComponent(url.pathname.slice(5));
    if (/\/(children|delta)$/.test(path)) listings.push(path);
    for (const drive of ["A","B"]) {
      const base = "/drives/"+drive+"/items/"+drive.toLowerCase();
      if (path === base+"/children") return Response.json({value:drive==="A" ? [rule,link] : []});
      if (path === base) return Response.json(folder(drive));
      if (path === base+"/delta") {
        const follow = url.searchParams.get("token")==="done";
        const page = follow ? 0 : Number(url.searchParams.get("page") ?? 1);
        if (drive==="A") roots.push(elapsed());
        else {
          if (seeded && !url.searchParams.has("token") && !url.searchParams.has("page")) {
            seeds.push(elapsed());
            return Response.json({value:[file(0)], "@odata.deltaLink":url.origin+url.pathname+"?token=base"});
          }
          if (page===1) bases.push(url.searchParams.get("token") ?? "initial");
          pages.push({page,at:elapsed()});
          if (delay && page) await new Promise(resolve=>setTimeout(resolve,delay));
          if (page===100 && failures.length<retries) {
            failures.push(elapsed());
            return Response.json({error:{code:"TooManyRequests"}},{status:429,headers:{"Retry-After":"37"}});
          }
        }
        const terminal = drive==="A" || follow || page===120;
        return Response.json({value:follow ? [] : drive==="A" ? [rule,link] : [file(page)],
          [terminal ? "@odata.deltaLink" : "@odata.nextLink"]:url.origin+url.pathname+(terminal ? "?token=done" : "?page="+(page+1))});
      }
    }
    if (path === "/drives/A/items/a:/AGENTS.md:/content" || path === "/drives/A/items/rule/content")
      return new Response("Fixture instructions");
    for (const row of [rule,link])
      if (path === "/drives/A/items/a:/"+row.name+":" || path === "/drives/A/items/"+row.id) return Response.json(row);
    if (!path.includes("AGENTS.md")) unexpected.push(path);
    return Response.json({error:{code:"itemNotFound"}},{status:404});
  });
  let service:any, search:any, ack:any;
  try {
    entry.register({
      registerService(s:any){service=s;}, registerGatewayMethod:vi.fn(),
      runtime:{state:{resolveStateDir:()=>stateDir}},
      pluginConfig:{enabled:true,accounts:{work:policy}},
      registerTool(factory:any){
        const t = (typeof factory==="function" ? factory : factory.create)({agentId,sessionId:"test-session",sessionKey:"fixture-key"});
        if (t.name==="onedrive_search") search=t;
        if (t.name==="onedrive_agents_instructions") ack=t;
      },
      on:vi.fn(), logger:{info:vi.fn(),warn:vi.fn(),error:vi.fn()},
    } as any);
    service.start();
    const until = async (target:number) => {
      for (let i=0; i<2000 && pages.at(-1)?.page!==target; i++) await vi.advanceTimersByTimeAsync(1000);
      if (target && delay) await vi.advanceTimersByTimeAsync(delay);
      expect(pages.at(-1)?.page).toBe(target);
    };
    await until(100);
    for (const relativeDirectory of ["","Shared"]) {
      const params = {...scope,relativeDirectory};
      const first = (await ack.execute("instructions",params)).details;
      if (!relativeDirectory) expect(first.acknowledgementRequired).toBe(true);
      const done = first.acknowledgementRequired ?
        (await ack.execute("instructions",{...params,acknowledgement:first.acknowledgement})).details : first;
      expect(done).toMatchObject({ok:true,acknowledgementRequired:false});
    }
    const miss = async () => {
      const before = listings.length;
      const result = await search.execute("search",{...scope,query:"Absent.pdf",mode:"filename_exact",directOnly:false,findAll:false,search_strategy:"fast"});
      expect(listings.slice(before)).toEqual([]);
      expect(result.details).toMatchObject({ok:true,items:[],scan_complete:false,coverage:{includes_descendants:true}});
      return result.details;
    };
    const undated=async()=>{
      const coverage=(await miss()).coverage;
      expect(coverage.catalog_no_match).toBeUndefined();
      expect(coverage.catalog_as_of).toBeUndefined();
    };
    await undated();
    await vi.advanceTimersByTimeAsync(36999);
    expect(pages).toHaveLength(100);
    await vi.advanceTimersByTimeAsync(1);
    await until(119);
    await undated();
    await until(120);
    const sequence=Array.from({length:120},(_,i)=>i+1);
    sequence.splice(99,0,...Array<number>(retries).fill(100));
    expect(pages.map(p=>p.page)).toEqual(sequence);
    expect(seeds).toHaveLength(seeded ? 1 : 0);
    expect(bases).toEqual([seeded ? "base" : "initial"]);
    expect(failures).toHaveLength(retries);
    for(const [i,at] of failures.entries()) {
      expect(pages[100+i]!.at-at).toBeGreaterThanOrEqual(37000);
      expect(roots.filter(t=>t>=at && t<at+37000)).toEqual([]);
    }
    const paths:string[]=[];
    expect(factory).toHaveBeenCalledOnce();
    factory.mock.results[0]!.value.proveMiss({drive:"A",item:"a"},()=>true,()=>true,
      (path:string,drive:string)=>{if(drive==="B") paths.push(path);return false;});
    const expected=Array.from({length:120},(_,i)=>"Shared/p"+(i+1)+".pdf");
    if(seeded) expected.push("Shared/p0.pdf");
    expect(paths.sort()).toEqual(expected.sort());
    if(delay) {
      expect((await miss()).coverage).toMatchObject({catalog_status:"stale",
        catalog_oldest_contribution:new Date(start+pages[0]!.at).toISOString()});
      await undated();
      await until(0);
    }
    expect((await miss()).coverage).toMatchObject({catalog_status:"synced",catalog_no_match:true,
      catalog_as_of:expect.any(String)});
    expect(unexpected).toEqual([]);
  } finally {
    await service?.stop();
    instructions.clear();
    db.close();
    isolated.mockReset();
    vi.restoreAllMocks();
    vi.unstubAllGlobals();
    vi.unstubAllEnvs();
    vi.useRealTimers();
    rmSync(outer,{recursive:true});
  }
});
