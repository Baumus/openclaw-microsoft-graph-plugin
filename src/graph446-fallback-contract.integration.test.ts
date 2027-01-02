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


const targets = ["Control.pdf","One.xlsx","Second.pdf"];
const aliases = ["","Shared","Mirror"];
const scopes = ["","Shared","Shared/parent"];
const cases = [false,true].flatMap(partial=>scopes.flatMap(relativePath=>
  ["filename_ranked","filename_exact"].map(mode=>({partial,relativePath,mode,nested:false}))));
cases.push({partial:true,relativePath:"Shared",mode:"filename_ranked",nested:true});
// An independent denied feed is not a fallback trigger. A file first
// visible in children (not yet in Delta) still exercises the live budgets.
it.each(cases.flatMap(c=>(c.partial?[false,true]:[false]).map(late=>({...c,late}))))(
  "446 partial=$partial $mode /$relativePath nested=$nested late=$late",async ({partial,relativePath,mode,nested,late})=>{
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
  const links=[1,2].map(i=>({...stamp,id:aliases[i],name:aliases[i],folder:{},remoteItem:folder(i),parentReference:parent(0)}));
  const rule={...files[0],name:"AGENTS.md",id:"rule",size:20};
  const sub = {...folder(1),id:"p",name:"parent",parentReference:parent(1)};
  files[1].parentReference.id="p";
  vi.stubGlobal("fetch",async(input:string)=>{
    const url=new URL(input);
    const path=decodeURIComponent(url.pathname.slice(5));
    calls.push(path);
    if(nested && path==="/drives/A/items/a:/Shared/parent/AGENTS.md:/content")return new Response("Nested rule");

    if(path==="/drives/A/items/a:/AGENTS.md:/content"||path==="/drives/A/items/rule/content")return new Response("Fixture instructions");
    if(path==="/drives/B/items/p/children")return Response.json({value:[files[1]]});
    if(path==="/drives/B/items/p:/One.xlsx:" || path==="/drives/B/items/b:/parent/One.xlsx:")return Response.json(files[1]);
    if(partial && ["/drives/C/items/c/delta","/drives/C/items/c/children"].includes(path))return Response.json({error:{code:"accessDenied"}},{status:403});
    if(late && path==="/drives/B/items/b/delta"){
      const cursor=new URL(url.pathname,url.origin);
      cursor.searchParams.set("token","synthetic");
      return Response.json({value:[sub],"@odata.deltaLink":cursor.href});
    }
    for(const i of [0,1,2]){
      const base="/drives/"+drives[i]+"/items/"+parent(i).id;
      const value=i===1?[sub,files[1]]:i?[files[i]]:[rule,files[0],...links];
      if(path===base)return Response.json(folder(i));
      if(path===base+"/delta")return Response.json({value,"@odata.deltaLink":url.origin+url.pathname+"?token=done"});
      if(path===base+"/children")return Response.json({value:value.filter(row=>row.parentReference.id===parent(i).id)});
      for(const row of value)if((row.parentReference.id===parent(i).id && path===base+":/"+row.name+":")||path==="/drives/"+drives[i]+"/items/"+row.id)return Response.json(row);
    }
    if(!path.includes("AGENTS.md"))unknown.push(path);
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
    expect(publishedFeed.mock.calls.length).toBeGreaterThanOrEqual(partial?2:3);
    // Service-only feed discovery can list folders independently of user searches.
    expect(calls.includes("/drives/C/items/c/children")).toBe(partial);
    calls.length = 0;
    const params = { ...scope, mode, query:"One.xlsx", findAll:false,
      ...(mode==="filename_exact"?{search_strategy:"fast"}:{}), ...(relativePath ? {relativePath} : {}) };
    const before = (await search.execute("before", params)).details;
    expect(before.items ?? []).toEqual([]);
    expect(before.coverage?.catalog_no_match).not.toBe(true);
    expect(calls.filter(p=>/\/(children|delta)$/.test(p))).toEqual([]);
    calls.length=0;
    for(const relativeDirectory of [...scopes,"Mirror"]){
      if(nested && relativeDirectory==="Shared/parent")continue;
      const params={...scope,relativeDirectory};
      const first=(await ack.execute("instructions",params)).details;
      if(!relativeDirectory)expect(first.acknowledgementRequired).toBe(true);
      const done=first.acknowledgementRequired?(await ack.execute("instructions",{...params,acknowledgement:first.acknowledgement})).details:first;
      expect(done).toMatchObject({ok:true,acknowledgementRequired:false});
    }
    expect(calls.filter(p=>p.endsWith("/children"))).toEqual([]);
    calls.length = 0;

    if(nested){
      const blocked=(await search.execute("blocked",params)).details;
      expect(blocked.items??[]).toEqual([]);
      expect(blocked.coverage?.catalog_no_match).not.toBe(true);
      expect(calls).toContain("/drives/A/items/a:/Shared/parent/AGENTS.md:/content");
      expect(calls.filter(p=>p.endsWith("/children"))).toEqual([
        "/drives/A/items/a/children","/drives/A/items/a/children","/drives/B/items/b/children"]);
      expect(calls).not.toContain("/drives/B/items/p/children");
      expect(calls).not.toContain("/drives/B/items/p:/One.xlsx:");
      const scopeArgs={...scope,relativeDirectory:"Shared/parent"};
      const challenge=(await ack.execute("challenge",scopeArgs)).details;
      expect(challenge.acknowledgementRequired).toBe(true);
      expect((await ack.execute("accept",{...scopeArgs,acknowledgement:challenge.acknowledgement})).details.acknowledgementRequired).toBe(false);
      calls.length=0;
    }
    const result = (await search.execute("search",params)).details;
    if(late && relativePath && mode==="filename_ranked"){
      const a="/drives/A/items/a", b="/drives/B/items/b", p="/drives/B/items/p";
      const link=[a+":/Shared:",b], parent=[...link,b+":/parent:"];
      expect(calls).toEqual([a,a+"/children",...link,a,...link,
        ...(relativePath==="Shared/parent"?parent:[]),
        // An explicitly acknowledged continuation resumes at the nested folder.
        ...(nested?[]:[a,a+"/children",a,...link,b+"/children",...link]),
        ...parent,p+"/children",...parent,...parent,p+":/One.xlsx:"]);
    }

    const listings=calls.filter(path=>path.endsWith("/children"));
    expect(unknown).toEqual([]);
    expect(calls.filter(p=>p.endsWith("/delta"))).toEqual([]);
    expect(result.coverage.status).toBe("partial");
    expect(result.scan_complete).not.toBe(true);
    const liveFallback=late && mode==="filename_ranked";
    if(liveFallback) expect(listings.length).toBeGreaterThan(0);
    else expect(listings).toEqual([]);
    if(partial && !late){
      expect(calls).toEqual([...(mode==="filename_exact" && !relativePath?["/drives/A/items/a","/drives/A/items/a"]:[]),
        "/drives/A/items/a:/Shared:","/drives/B/items/b",
        "/drives/B/items/b:/parent:","/drives/B/items/p:/One.xlsx:"]);
      expect(JSON.stringify(result)).not.toMatch(/Mirror|Second.pdf/);
    }
    if(!late || (liveFallback && relativePath)){
      expect(result.items).toMatchObject([{id:"f1",name:"One.xlsx",relative_path:"Shared/parent/One.xlsx",verification:"live_metadata"}]);
      expect(calls).toContain("/drives/B/items/p:/One.xlsx:");
    } else {
      expect(result.items).toEqual([]);
    }
    // Only the acknowledged B subtree has a terminal snapshot without the late file.
    if(late && relativePath && mode==="filename_exact")
      expect(result.coverage).toMatchObject({catalog_no_match:true,catalog_as_of:expect.any(String)});
    else expect(result.coverage?.catalog_no_match).not.toBe(true);
  } finally {await service.stop();db.close();vi.useRealTimers();}
});
