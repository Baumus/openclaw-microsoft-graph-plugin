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


const targets = ["Control.pdf","First.pdf","Second.pdf"];
const scopes = ["","Shared","Mirror"];
const cases = scopes.flatMap((relativePath,i)=>[true,false].flatMap(directOnly=>
  (i ? [i] : [0,1,2]).map(j=>({relativePath,directOnly,j,mode:"filename_exact"}))));
cases.push({relativePath:"",directOnly:false,j:3,mode:"filename_exact"});
cases.push(...[0,1,2].map(j=>({relativePath:"",directOnly:false,j,mode:"filename_ranked"})));

cases.push({relativePath:"",directOnly:false,j:4,mode:"filename_ranked"});
cases.push({relativePath:"",directOnly:false,j:5,mode:"filename_ranked"});
const suite=[...cases.map(c=>({...c,equivalent:false})), ...[true,false].map(directOnly=>({
  relativePath:"Shared",directOnly,j:1,mode:"filename_exact",equivalent:true
}))];
it.each(suite)("446: $mode $relativePath direct=$directOnly file=$j equivalent=$equivalent",async ({relativePath,directOnly,j,mode,equivalent})=>{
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
  if(j===4 || j===5) files[2].name=files[1].name;
  const links=[1,2].map(i=>({...stamp,id:scopes[i],name:scopes[i],folder:{},remoteItem:folder(equivalent?1:i),parentReference:parent(0)}));
  const rule={...files[0],name:"AGENTS.md",id:"rule",size:20};
  vi.stubGlobal("fetch",async(input:string)=>{
    const url=new URL(input);
    const path=decodeURIComponent(url.pathname.slice(5));
    calls.push(path);
    if(path==="/drives/A/items/a:/AGENTS.md:/content"||path==="/drives/A/items/rule/content")return new Response("Fixture instructions");
    for(const i of [0,1,2]){
      const base="/drives/"+drives[i]+"/items/"+parent(i).id;
      const value=i?[files[i]]:[rule,files[0],...links];
      if(path===base)return Response.json(folder(i));
      if(path===base+"/delta")return Response.json({value,"@odata.deltaLink":url.origin+url.pathname+"?token=done"});
      if(path===base+"/children")return Response.json({value});
      for(const row of value)if(path===base+":/"+row.name+":"||path==="/drives/"+drives[i]+"/items/"+row.id)return Response.json(row);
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
    expect(new Set(feeds)).toEqual(new Set(drives.slice(0,equivalent?2:3).map(d=>"/drives/"+d+"/items/"+d.toLowerCase()+"/delta")));
    expect(publishedFeed.mock.calls.length).toBeGreaterThanOrEqual(equivalent?2:3);
    const bg=calls.splice(0).length;
    for(const relativeDirectory of scopes){
      if(equivalent && relativeDirectory==="Mirror"){
        const cached=instructions.cachedAcknowledgement.bind(instructions);
        const guard=vi.spyOn(instructions,"cachedAcknowledgement").mockImplementation(args=>
          args.relativeDirectories.includes("Mirror") ? "missing" as ReturnType<typeof cached> : cached(args));
        const request={...scope,mode,query:targets[j],findAll:false,search_strategy:"fast",directOnly,relativePath};
        const allowed=(await search.execute("allowed",request)).details;
        expect(allowed.items).toMatchObject([{id:"f1",relative_path:"Shared/First.pdf"}]);
        expect(JSON.stringify(allowed)).not.toContain("Mirror");
        expect(allowed.coverage?.catalog_no_match).not.toBe(true);
        const blocked=(await search.execute("blocked",{...request,relativePath:"Mirror"})).details;
        guard.mockRestore();
        expect(blocked.items??[]).toEqual([]);
        expect(blocked.coverage?.catalog_no_match).not.toBe(true);
        expect(calls.filter(p=>/\/(children|delta)$/.test(p))).toEqual([]);
      }
      const params={...scope,relativeDirectory};
      const first=(await ack.execute("instructions",params)).details;
      if(!relativeDirectory)expect(first.acknowledgementRequired).toBe(true);
      const done=first.acknowledgementRequired?(await ack.execute("instructions",{...params,acknowledgement:first.acknowledgement})).details:first;
      expect(done).toMatchObject({ok:true,acknowledgementRequired:false});
    }
    expect(calls.filter(p=>p.endsWith("/children"))).toEqual([]);
    const pre=calls.splice(0).length;
    if(j===4 || j===5){
      const params={...scope,mode,query:"First.pdf",findAll:false,...(j===4?{search_strategy:"fast"}:{}),directOnly,limit:1};
      const first=(await search.execute("first",params)).details;
      expect(first.continuation).toEqual(expect.any(String));
      expect(first.items).toHaveLength(1);
      const second=(await search.execute("next",{...params,continuation:first.continuation})).details;
      expect(second).toMatchObject({ok:true,truncated:false});
      expect(second.continuation).toBeUndefined();
      expect(second.items).toHaveLength(1);
      expect([first.items[0].relative_path,second.items[0].relative_path].sort()).toEqual(["Mirror/First.pdf","Shared/First.pdf"]);
      expect(calls.filter(p=>/\/(children|delta)$/.test(p))).toEqual([]);
      return;
    }
    const result=(await search.execute("search",{...scope,mode,query:targets[j]??"Absent.pdf",findAll:false,search_strategy:"fast",directOnly,...(relativePath?{relativePath}:{})})).details;
    if(equivalent) expect(result.items?.[0]?.alias_paths).toEqual(["Shared/First.pdf"]);
    const hits=result.items?.map((row:any)=>row.relative_path);
    console.log(JSON.stringify({mode,relativePath,directOnly,j,bg,feeds:feeds.length,pre,n:calls.length,lists:calls.filter(p=>p.endsWith("/children")).length,unknown,hits,status:result.coverage?.catalog_status,miss:result.coverage?.catalog_no_match,complete:result.scan_complete,error:result.error?.code,fresh:result.freshness}));
    expect(unknown).toEqual([]);
    expect(calls.filter(p=>/\/(children|delta)$/.test(p))).toEqual([]);
    if(j===3){expect(hits).toEqual([]);expect(result.coverage).toMatchObject({catalog_status:"synced",catalog_no_match:true,catalog_as_of:expect.any(String)});return;}
    expect(hits).toEqual(directOnly&&!relativePath&&j?[]:[[scopes[j],targets[j]].filter(Boolean).join("/")]);
  } finally {await service.stop();db.close();vi.useRealTimers();}
});
