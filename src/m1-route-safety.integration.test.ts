import * as credentialProof from "./credential.js";
import {randomBytes} from "node:crypto";
import {mkdirSync,realpathSync, mkdtempSync, rmSync} from "node:fs";
import entry from "./index.js";
import {oneDriveAgentsSessionCache as instructions} from "./onedrive-agents-instructions.js";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, expect, it, vi } from "vitest";
import { graphPolicyFixture } from "./fixtures/graph-access-policy.js";
import { DatabaseSync } from "node:sqlite";
const isolated = vi.hoisted(()=>vi.fn<typeof import("./connection-host.js").isolatedGeneration>());
const fixtureCredential=vi.hoisted(()=>"test-only");
function deltaLink(input:URL){
  const url=new URL(input.pathname,input.origin);
  url.searchParams.set("token","synthetic");
  return url.href;
}
function syntheticLease(account:string){
  vi.spyOn(credentialProof,"catalogPrincipal").mockImplementation((_signal,credential)=>credential===fixtureCredential ? "fixture" : undefined);
  const db=new DatabaseSync(":memory:");
  isolated.mockReturnValue(Object.freeze({account,tenant:"demo",principal:"fixture",epoch:"one",db,key:randomBytes(32)}));
  return db;
}
vi.mock("./connection-host.js",()=>({isolatedGeneration:isolated}));
const tpm = vi.hoisted(() => vi.fn<(action: string, id: string, input: Buffer) => Buffer | undefined>());
vi.mock("./onedrive-search-tpm.js", () => ({ tpmCredential: tpm }));
vi.mock("./credential.js", async actual => ({
  ...await actual<typeof import("./credential.js")>(),
  tokenForAuthorizedOperation: vi.fn(async () => fixtureCredential),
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


// Separate #446 review probes. Only the provider and host boundaries are synthetic.
type Fault="none"|"drive"|"parent"|"id"|"version"|"name"|"folder"|"revoke"|"403";
async function fixture(kind:"fallback"|"resume"|"hidden"|"paging"|"complete"){
  vi.useFakeTimers();
  const policy=graphPolicyFixture(),root=policy.services.onedrive.allowed_roots[0];
  for(const name of ["calendar","mail","todo"] as const) policy.services[name].agents={};
  delete root.agents.main;
  root.permissions.write=false;
  Object.assign(root,{drive_id:"A",item_id:"a",path:"/",agents_instructions:"trusted"});
  delete root.shortcut_bindings;
  const outer=realpathSync(mkdtempSync(join(process.platform==="linux"?"/tmp":tmpdir(),"route-safety-")));
  dirs.push(outer);
  const stateDir=join(outer,"private");mkdirSync(stateDir,{mode:0o700});
  const legacy=kind==="hidden"||kind==="paging";
  const db=syntheticLease(legacy?"@legacy":"work");
  const calls:string[]=[],unexpected:string[]=[];
  const stamp={eTag:"v1",lastModifiedDateTime:"2026-03-01T00:00:00Z"};
  const a={driveId:"A",id:"a"},b={driveId:"B",id:"b"};
  const team={...stamp,id:"sub",name:"Team",folder:{},parentReference:a};
  const library={...stamp,id:"b",name:"Library",folder:{},parentReference:{driveId:"B",id:"parent"}};
  const shared={...stamp,id:"shared",name:"Shared",folder:{},parentReference:a,remoteItem:library};
  const hidden=kind==="hidden"||kind==="paging";
  const nested={...shared,id:"nested",name:"Nested",parentReference:b,remoteItem:team};
  const files=["Atlas.txt","Atlas Report.txt"].slice(0,kind==="resume"?2:1).map((name,i)=>({
    ...stamp,id:"f"+i,name,file:{},parentReference:hidden?{driveId:"A",id:"sub"}:b}));
  const rule={...stamp,id:"rule",name:"AGENTS.md",file:{},size:20,parentReference:a};
  const rows=hidden?[team,...files,shared,rule]:[shared];
  const state={fault:"none" as Fault,revoked:false,pages:0};
  const revoke=()=>{state.revoked=true;root.agents["fixture-reader"].permissions.read=false;};
  const gone=()=>Response.json({error:{code:"itemNotFound"}},{status:404});
  vi.stubGlobal("fetch",async(input:string)=>{
    const u=new URL(input),path=decodeURIComponent(u.pathname).replace("/v1.0/drives/","");
    calls.push(path);
    if(hidden && path==="A/items/a:/AGENTS.md:")return Response.json(rule);
    if(hidden && ["A/items/rule/content","A/items/a:/AGENTS.md:/content"].includes(path))return new Response("Fixture instructions");
    if(hidden && path==="A/items/a:/Shared/AGENTS.md:/content")return new Response("Private branch rule");
    if(path.includes("AGENTS.md"))return gone();
    if(hidden && path==="A/items/sub/delta")return Response.json({value:files,"@odata.deltaLink":deltaLink(u)});
    if(hidden && path==="A/items/sub/children")return Response.json({value:files});
    if(path==="A/items/a/children")return Response.json({value:hidden?[team,shared,rule]:rows});
    if(path==="A/items/a/delta"||path==="B/items/b/delta"){
      const linked=path.startsWith("B");
      const value=linked?(hidden?[nested]:files):rows;
      if(linked && kind==="paging"){
        state.pages++;
        return Response.json({value:state.pages===1?value:[],"@odata.nextLink":u.origin+u.pathname+"?page="+(state.pages+1)});
      }
      return Response.json({value,"@odata.deltaLink":deltaLink(u)});
    }
    if(path==="A/items/a")return Response.json({...library,id:"a",parentReference:{driveId:"A",id:"parent"}});
    if(path==="A/items/a:/Shared:")return Response.json(shared);
    if(path==="B/items/b")return Response.json(library);
    if(path==="A/items/a:/Team:"||path==="A/items/sub")return Response.json(team);
    if(path==="B/items/b:/Nested:")return Response.json(nested);
    if(hidden && path==="A/items/sub:/Atlas.txt:")return Response.json(files[0]);
    for(const file of files)if(path==="B/items/b:/"+file.name+":"){
      if(kind==="fallback")return state.fault==="403"?Response.json({error:{code:"accessDenied"}},{status:403}):gone();
      if(kind==="resume"&&state.fault==="revoke"&&file.id==="f1")revoke();
      return Response.json(file);
    }
    if(kind==="fallback" && path==="B/items/f0"){
      if(state.fault==="revoke")revoke();
      const change:Record<string,object>={drive:{parentReference:{driveId:"C",id:"b"}},
        parent:{parentReference:{driveId:"B",id:"outside"}},id:{id:"other"},
        version:{eTag:"v2"},name:{name:"Other.txt"},folder:{folder:{}}};
      return Response.json({...files[0],...change[state.fault]});
    }
    unexpected.push(path);throw Error("unexpected synthetic request");
  });
  let service:any,search:any,ack:any;
  entry.register({
    registerService(s:any){if(s.id==="microsoft-graph-onedrive-catalog")service=s},registerGatewayMethod:vi.fn(),
    runtime:{state:{resolveStateDir:()=>stateDir}},pluginConfig:{enabled:true,...(legacy?{policy}:{accounts:{work:policy}})},
    registerTool(factory:any){
      const t=(typeof factory==="function"?factory:factory.create)({agentId:"fixture-reader",sessionId:"test-session",sessionKey:"fixture-key"});
      if(t.name==="onedrive_search")search=t;
      if(t.name==="onedrive_agents_instructions")ack=t;
    },on:vi.fn(),logger:{info:vi.fn(),warn:vi.fn(),error:vi.fn()}
  } as any);
  const scope={...(legacy?{}:{accountId:"work"}),rootLabel:root.label};
  const run=async(extra:object={})=>(await search.execute("read",{...scope,mode:"filename_exact",
    query:"Atlas.txt",findAll:false,search_strategy:"fast",...extra})).details;
  const rules=async(relativeDirectory:string,acknowledgement?:string)=>
    (await ack.execute("rules",{...scope,relativeDirectory,acknowledgement})).details;
  service.start();
  await vi.advanceTimersByTimeAsync(10000);
  expect(calls,JSON.stringify(calls)).toContain("B/items/b/delta");
  calls.length=0;
  return {state,calls,run,rules,close:async()=>{
    await service.stop();db.close();vi.useRealTimers();
    expect(unexpected).toEqual([]);
  }};
}

it.each(["none","drive","parent","id","version","name","folder","revoke","403"] as const)(
  "M1 safety: ID fallback %s",async fault=>{
    const f=await fixture("fallback");
    try{
      f.state.fault=fault;
      const result=await f.run({relativePath:"Shared"});
      expect(f.calls).toContain("B/items/b:/Atlas.txt:");
      expect(f.calls.filter(p=>p==="B/items/f0")).toHaveLength(fault==="403"?0:1);
      expect(f.state.revoked).toBe(fault==="revoke");
      if(fault==="none")expect(result.items).toMatchObject([{id:"f0",relative_path:"Shared/Atlas.txt",verification:"live_metadata"}]);
      else {
        expect(result.items??[]).toEqual([]);
        expect(result.continuation).toBeUndefined();
      }
      expect(result.coverage?.catalog_no_match).not.toBe(true);
      expect(f.calls.filter(p=>/\/(children|delta)$/.test(p))).toEqual([]);
    }finally{await f.close();}
  });

it.each([false,true])("M1 safety: revoke on actual second leaf during resume=%s",async revoke=>{
  const f=await fixture("resume");
  try{
    const params={mode:"filename_ranked",query:"Atlas",limit:1};
    const first=await f.run(params);
    expect(first).toMatchObject({items:[{id:"f0"}],continuation:expect.any(String),truncated:true});
    f.calls.length=0;
    if(revoke)f.state.fault="revoke";
    const second=await f.run({...params,continuation:first.continuation});
    expect(f.calls).toContain("B/items/b:/Atlas Report.txt:");
    expect(f.state.revoked).toBe(revoke);
    if(revoke){
      expect(second.error).toBeTruthy();
      expect(second.items).toBeUndefined();
      expect(JSON.stringify(second)).not.toContain("Atlas Report");
    }else expect(second.items).toMatchObject([{id:"f1",relative_path:"Shared/Atlas Report.txt"}]);
    expect(second.continuation).toBeUndefined();
    expect(second.coverage?.catalog_no_match).not.toBe(true);
  }finally{await f.close();}
});

it.each([["hidden","filename_exact"],["hidden","filename_ranked"],
  ["paging","filename_exact"],["paging","filename_ranked"]] as const)(
  "M1 safety: local parent and isolated instructions %s %s",async (kind,mode)=>{
  const f=await fixture(kind);
  try{
    const challenge=await f.rules("");
    expect(challenge.acknowledgementRequired).toBe(true);
    expect(await f.rules("",challenge.acknowledgement)).toMatchObject({acknowledgementRequired:false});
    if(kind==="paging")expect(f.state.pages).toBeGreaterThan(1);
    f.calls.length=0;
    const hit=await f.run({mode,query:mode==="filename_ranked"?"Atlas":"Atlas.txt"});
    expect(f.calls).toContain("A/items/sub:/Atlas.txt:");
    expect(hit.items).toMatchObject([{id:"f0",relative_path:"Team/Atlas.txt",alias_paths:["Team/Atlas.txt"]}]);
    expect(JSON.stringify(hit)).not.toMatch(/Shared|Nested|Private branch rule/);
    expect(hit.coverage?.catalog_no_match).not.toBe(true);
    if(kind==="hidden"){
      expect(f.calls).toContain("A/items/a:/Shared/AGENTS.md:/content");
      expect(f.calls).not.toContain("B/items/b:/Nested:");
      f.calls.length=0;
      const blocked=await f.run({mode,relativePath:"Shared"});
      expect(blocked.items??[]).toEqual([]);
      expect(blocked.coverage?.catalog_no_match).not.toBe(true);
      expect(f.calls).not.toContain("A/items/sub:/Atlas.txt:");
      expect((await f.rules("Shared")).acknowledgementRequired).toBe(true);
    }else{
      const miss=await f.run({query:"Absent.txt"});
      expect(miss.items).toEqual([]);
      expect(miss.scan_complete).toBe(false);
      expect(miss.coverage?.catalog_no_match).not.toBe(true);
      expect(miss.coverage?.catalog_as_of).toBeUndefined();
    }
  }finally{await f.close();}
});

it("M1 safety: complete evidence supports a dated miss, never live absence",async()=>{
  const f=await fixture("complete");
  try{
    const result=await f.run({query:"Absent.txt"});
    expect(result.items).toEqual([]);
    expect(result.coverage).toMatchObject({catalog_no_match:true,catalog_as_of:expect.any(String)});
    expect(result.scan_complete).toBe(false);
    expect(f.calls.filter(p=>/\/(children|delta)$/.test(p))).toEqual([]);
  }finally{await f.close();}
});
