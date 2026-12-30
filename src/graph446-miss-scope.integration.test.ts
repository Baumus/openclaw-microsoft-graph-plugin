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
const generation = vi.hoisted(()=>({revision:0,observed:vi.fn()}));
vi.mock(import("./connection-queue.js"),async importOriginal=>{
  const original=await importOriginal();
  return {...original,connectionQueue:(...args)=>{
    const queue=original.connectionQueue(...args);
    const read=queue.pageGeneration;
    queue.pageGeneration=()=>{
      generation.observed(generation.revision);
      return read()+":"+generation.revision;
    };
    return queue;
  }};
});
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
  generation.revision=0;
  generation.observed.mockClear();
  instructions.clear();
  tpm.mockReset();
  isolated.mockReset();
  vi.unstubAllGlobals();
  vi.unstubAllEnvs();
  vi.restoreAllMocks();
  for (const dir of dirs.splice(0)) rmSync(dir, { recursive: true });
});


const targets = ["Control.pdf","First.pdf","Second.pdf"];
const scopes = ["","Shared","Mirror"];
const healthy = scopes.flatMap((relativePath) =>
  [true, false].map(directOnly => ({ relativePath, directOnly, query: "Absent.pdf", nested: false, outcome: "miss" })));
const cases = [
  ...healthy,
  // A fresh Delta tree includes an unvisited ordinary directory with no rule.
  { relativePath: "", directOnly: false, query: "Absent.pdf", nested: "empty", outcome: "miss" },
  ...["live-rule","failure","malformed","session","revoked","expired","generation","restart"].map(nested=>({
    relativePath:"", directOnly:false, query:"Absent.pdf", nested, outcome:"guarded"
  })),
  ...scopes.map((relativePath,i) => ({
    relativePath, directOnly: true, query: targets[(i+1)%3], nested: false, outcome: "miss"
  })),
  { relativePath: "", directOnly: false, query: targets[1], nested: false, outcome: "hit" },
  { relativePath: "Missing", directOnly: false, query: "Absent.pdf", nested: false, outcome: "unsupported" },
  ...scopes.map(relativePath => ({
    relativePath, directOnly: true, query: "Absent.pdf", nested: true, outcome: "miss"
  })),
  { relativePath: "", directOnly: false, query: "Absent.pdf", nested: true, outcome: "blocked" },
];

it.each(cases)("446 fast exact $outcome: /$relativePath direct=$directOnly $query nested=$nested",
async ({relativePath,directOnly,query,nested,outcome})=>{
  vi.useFakeTimers();
  publishedFeed.mockClear();
  const policy=graphPolicyFixture();
  const root=policy.services.onedrive.allowed_roots[0];
  for(const name of ["calendar","mail","todo"] as const) policy.services[name].agents={};
  delete root.agents.main;
  root.permissions.write=false;
  Object.assign(root,{drive_id:"A",item_id:"a",path:"/",agents_instructions:"trusted"});
  delete root.shortcut_bindings;
  const outer=realpathSync(mkdtempSync(join(process.platform==="linux"?"/tmp":tmpdir(),"graph446-")));
  dirs.push(outer);
  const stateDir=join(outer,"private");mkdirSync(stateDir,{mode:0o700});
  const db=syntheticLease();
  const calls:string[]=[];
  const unknown:string[]=[];
  const stamp={eTag:"v1",lastModifiedDateTime:"2026-03-01T00:00:00Z"};
  const drives=["A","B","C"];
  const parent=(i:number)=>({driveId:drives[i],id:drives[i].toLowerCase()});
  const folder=(i:number)=>({...stamp,id:parent(i).id,name:"Library",folder:{},parentReference:{driveId:drives[i],id:"parent"}});
  const files=targets.map((name,i)=>({...stamp,id:"f"+i,name,file:{},parentReference:parent(i)}));
  const links=[1,2].map(i=>({...stamp,id:scopes[i],name:scopes[i],folder:{},remoteItem:folder(i),parentReference:parent(0)}));
  const rule={...files[0],name:"AGENTS.md",id:"rule",size:20};
  const other = { ...folder(0), id: "other", name: "Other", parentReference: parent(0) };
  const nestedRule = { ...rule, id: "nested-rule", parentReference: { driveId: "A", id: other.id } };
  vi.stubGlobal("fetch",async(input:string)=>{
    const url=new URL(input);
    const path=decodeURIComponent(url.pathname.slice(5));
    calls.push(path);
    if(outcome==="guarded" && path==="/drives/A/items/a:/Other/AGENTS.md:/content"){
      if(nested==="live-rule")return new Response("Unacknowledged rule");
      if(nested==="restart"){await service.stop();service.start();}
      if(nested==="generation")generation.revision++;
      if(nested==="session")instructions.clear();
      if(nested==="failure")return new Response(null,{status:403});
      if(nested==="malformed")return new Response(new Uint8Array([255]));
      if(nested==="revoked")delete root.agents["fixture-reader"];
      if(nested==="expired")vi.setSystemTime(Date.now()+310000);
      return Response.json({error:{code:"itemNotFound"}},{status:404});
    }
    if(path==="/drives/A/items/a:/AGENTS.md:/content"||path==="/drives/A/items/rule/content")return new Response("Fixture instructions");
    if(nested && path==="/drives/A/items/other/children")return Response.json({value:nested==="empty"?[]:[nestedRule]});
    if(nested===true && path==="/drives/A/items/other:/AGENTS.md:")return Response.json(nestedRule);
    if(nested && path==="/drives/A/items/nested-rule/content")return new Response("Fixture instructions");
    for(const i of [0,1,2]){
      const base="/drives/"+drives[i]+"/items/"+parent(i).id;
      const value=i?[files[i]]:[rule,files[0],...links,...(typeof nested==="string"?[other]:nested?[other,nestedRule]:[])];
      if(path===base)return Response.json(folder(i));
      if(path===base+"/delta")return Response.json({value,"@odata.deltaLink":url.origin+url.pathname+"?token=done"});
      if(path===base+"/children")return Response.json({value:value.filter(row=>row.parentReference.id===parent(i).id)});
      for(const row of value)if((row.parentReference.id===parent(i).id && path===base+":/"+row.name+":")||path==="/drives/"+drives[i]+"/items/"+row.id)return Response.json(row);
    }
    if(!path.includes("AGENTS.md") && !path.includes(":/Missing:"))unknown.push(path);
    return Response.json({error:{code:"itemNotFound"}},{status:404});
  });
  let service:any,search:any,ack:any;
  entry.register({
    registerService(s:any){service=s},registerGatewayMethod:vi.fn(),
    runtime:{state:{resolveStateDir:()=>stateDir}},
    pluginConfig:{enabled:true,accounts:{work:policy}},
    registerTool(factory:any){
      const t=(typeof factory==="function"?factory:factory.create)({agentId:"fixture-reader",sessionId:"test-session",sessionKey:"fixture-key"});
      if(t.name==="onedrive_search")search=t;
      if(t.name==="onedrive_agents_instructions")ack=t;
    },
    on:vi.fn(),logger:{info:vi.fn(),warn:vi.fn(),error:vi.fn()}
  } as any);
  const scope={accountId:"work",rootLabel:root.label};
  try{
    service.start();
    await vi.advanceTimersByTimeAsync(15000);
    expect(calls.some(p=>p.endsWith("/content"))).toBe(false);
    const feeds=calls.filter(p=>p.endsWith("/delta"));
    expect(new Set(feeds)).toEqual(new Set(drives.map(d=>"/drives/"+d+"/items/"+d.toLowerCase()+"/delta")));
    expect(publishedFeed.mock.calls.length).toBeGreaterThanOrEqual(3);
    calls.length = 0;
    const params = { ...scope, mode: "filename_exact", query, findAll: false,
      search_strategy: "fast", directOnly, ...(relativePath ? {relativePath} : {}) };
    const before = (await search.execute("before", params)).details;
    expect(before.items ?? []).toEqual([]);
    expect(before.coverage?.catalog_no_match).not.toBe(true);
    expect(calls.filter(p=>/\/(children|delta)$/.test(p))).toEqual([]);
    for(const relativeDirectory of scopes){
      const params={...scope,relativeDirectory};
      const first=(await ack.execute("instructions",params)).details;
      if(!relativeDirectory)expect(first.acknowledgementRequired).toBe(true);
      const done=first.acknowledgementRequired?(await ack.execute("instructions",{...params,acknowledgement:first.acknowledgement})).details:first;
      expect(done).toMatchObject({ok:true,acknowledgementRequired:false});
    }
    expect(calls.filter(p=>p.endsWith("/children"))).toEqual([]);
    calls.length = 0;
    const result = (await search.execute("search",params)).details;
    expect(unknown).toEqual([]);
    expect(calls.filter(p=>/\/(children|delta)$/.test(p))).toEqual([]);
    if(outcome==="guarded"){
      if(nested==="generation"){
        expect(generation.observed).toHaveBeenCalledWith(generation.revision-1);
        expect(generation.observed).toHaveBeenCalledWith(generation.revision);
      }
      expect(calls).toContain("/drives/A/items/a:/Other/AGENTS.md:/content");
      if(nested==="live-rule"){
        const challenge=(await ack.execute("instructions",{...scope,relativeDirectory:"Other"})).details;
        expect(challenge.acknowledgementRequired).toBe(true);
      }
    }
    if(outcome !== "miss"){
      expect(result.coverage?.catalog_no_match).not.toBe(true);
      expect(result.items?.map((row:any)=>row.relative_path) ?? []).toEqual(
        outcome === "hit" ? ["Shared/First.pdf"] : []);
      return;
    }
    expect(result.items).toEqual([]);
    expect(result.coverage).toMatchObject({
      catalog_status: "synced", catalog_no_match: true, catalog_as_of: expect.any(String),
    });
    const age = Date.now() - Date.parse(result.coverage.catalog_as_of);
    expect(age).toBeGreaterThanOrEqual(0);
    expect(age).toBeLessThan(300000);
  } finally {await service.stop();db.close();vi.useRealTimers();}
});
