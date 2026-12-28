import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { expect, vi } from "vitest";
import entry from "../index.js";
import { oneDriveAgentsSessionCache as instructions } from "../onedrive-agents-instructions.js";
import { graphPolicyFixture } from "./graph-access-policy.js";

// The provider and independent oracle share only the synthetic Graph boundary.
export async function linkedRecall({ count = 2, reverse = false, account = "work", query = "Review-47",
  fault = "", prime = true } = {}) {
  const policy = graphPolicyFixture();
  const root = policy.services.onedrive.allowed_roots[0];
  for (const service of ["calendar", "mail", "todo"] as const) policy.services[service].agents = {};
  delete root.agents.main;
  root.permissions.write = false;
  Object.assign(root, { drive_id:"h39", item_id:"r27", path:"/", agents_instructions:"trusted" });
  delete root.shortcut_bindings;
  const state = mkdtempSync(join(process.platform === "linux" ? "/tmp" : tmpdir(), "recall-"));
  const context = {agentId:"fixture-reader",sessionKey:"recall-key",sessionId:"recall-session"};
  const contexts = new Map([[account,context]]);
  if (fault==="accounts") contexts.set("other",{...context,sessionId:"second",sessionKey:"second-key"});
  const searches = new Map<string,any>();
  let service:any;
  entry.register({
    pluginConfig:{enabled:true,sessionAccounts:Array.from(contexts,([accountId,{sessionKey,agentId}])=>({accountId,sessionKey,agentId})),accounts:{[account]:policy,...(fault==="accounts" && {other:structuredClone(policy)})}},
    runtime:{state:{resolveStateDir:()=>state}}, registerService(s:any){service=s;},
    registerTool(factory:any){
      for (const [owner,ctx] of contexts) {
        const t = (typeof factory==="function" ? factory : factory.create)(ctx);
        if (t.name==="onedrive_search") searches.set(owner,t);
      }
    },
    registerGatewayMethod:vi.fn(), on:vi.fn(), logger:{info:vi.fn(),warn:vi.fn(),error:vi.fn()},
  } as any);
  const target = count === 2 ? "B" : "Nord 9";
  const parent = target + "/Parent";
  const stamp = {eTag:"v1",lastModifiedDateTime:"2026-03-01T00:00:00Z"};
  const folder = (driveId:string,id:string,name:string,owner="outside") =>
    ({...stamp,id,name,folder:{},parentReference:{driveId,id:owner}});
  const file = (driveId:string,owner:string,id:string,name=query+".pdf") =>
    ({...stamp,id,name,file:{},parentReference:{driveId,id:owner}});
  const base = (drive:string,id:string) => "/drives/"+drive+"/items/"+id;
  const metadata = new Map<string,object>();
  const pages = new Map<string,object[][]>();
  const home = folder("h39","r27","Home");
  const branches = [target,...["A","Zebra"].slice(0,count-1)];
  if (reverse) branches.reverse();
  const mounts = branches.map((name,i)=> {
    const remoteItem = name===target ? folder("u8","s7","Remote") : folder("d"+i,"s7","Remote");
    return {...folder("h39","x"+i,name,"r27"),remoteItem};
  });
  const register = (dir:ReturnType<typeof folder>, sequence:{name:string}[][]) => {
    const path = base(dir.parentReference.driveId,dir.id);
    metadata.set(path,dir);
    pages.set(path+"/children",sequence);
    for (const row of sequence.flat()) metadata.set(path+":/"+row.name+":",row);
  };
  register(home,[[...mounts,file("h39","r27","local")]]);
  const child = folder("u8","p4","Parent","s7");
  const nested = folder("u8","n3","Nested","p4");
  for (const {name,remoteItem} of mounts) {
    const drive = remoteItem.parentReference.driveId;
    // Six source pages plus the home page leave one page in the linked slice.
    register(remoteItem,name===target ? [[child,...(fault==="empty" ? [] : [file(drive,"s7","noise","Other.txt")])],[],[],[],[],[]]
      : [[file(drive,"s7","decoy-"+drive)]]);
  }
  register(child,[[nested],[file("u8","p4","hit-"+account)]]);
  register(nested,[[file("u8","n3","inner",query+" notes.pdf")]]);
  const trace:string[]=[];
  let revoked=false;
  let active=account;
  const fetcher:typeof fetch = async(input,init)=>{
    const url=new URL(String(input));
    if (url.origin!=="https://graph.microsoft.com" || (init?.method ?? "GET")!=="GET") throw Error("unexpected transport");
    const path=decodeURIComponent(url.pathname.slice(5));
    const page=Number(url.searchParams.get("$skiptoken") ?? 0);
    trace.push(path+"#"+page);
    if (revoked && path.startsWith("/drives/u8/")) return new Response(null,{status:403});
    if (fault==="throttle" && path.endsWith("/p4/children") && page)
      return new Response(null,{status:429,headers:{"retry-after":"60"}});
    if (fault==="sibling" && path.includes("/drives/d") && path.endsWith("/children"))
      return new Response(null,{status:429,headers:{"retry-after":"60"}});
    const response=(body:unknown)=>new Response(JSON.stringify(body).replaceAll("hit-"+account,"hit-"+active),
      {headers:{"content-type":"application/json"}});
    if (metadata.has(path)) return response(metadata.get(path));
    const sequence=pages.get(path);
    if (!sequence?.[page]) return new Response(null,{status:404});
    const next=url.origin+url.pathname+"?$skiptoken="+(page+1);
    return response({value:sequence[page],...(sequence[page+1] && {"@odata.nextLink":next})});
  };
  vi.stubGlobal("fetch",fetcher);
  // Only test setup supplies explicit receipts, never the search under test.
  for (const [owner,ctx] of contexts) for (const relativeDirectory of ["",...branches,parent,parent+"/Nested"]) {
    const blocked=fault==="blocked" && relativeDirectory.endsWith("/Nested");
    const params={...ctx,rootLabel:root.label,relativeDirectory,
      rootPin:JSON.stringify(["h39","r27",owner]),load:async()=>Buffer.from("synthetic")};
    const result=await instructions.discover(params);
    if(!blocked && result.acknowledgement) await instructions.discover({...params,acknowledgement:result.acknowledgement});
  }
  vi.useFakeTimers();
  service.start();
  if (prime) await vi.advanceTimersByTimeAsync(3000);
  else expect(trace).toEqual([]);
  trace.length=0;
  const run=async(extra:object)=>{
    active=(extra as {accountId?:string}).accountId ?? account;
    return (await searches.get(active).execute("recall",{
    accountId:account,rootLabel:root.label,mode:"filename_ranked",query,limit:1,...extra,
  })).details;
  };
  async function search(params:object) {
    const start=trace.length;
    const rows=[];
    let page=await run(params);
    for(let i=0;i<16;i++){
      expect(page,trace.slice(start).join(",")).toMatchObject({ok:true,scan_complete:false,
        coverage:{status:"partial",inventory_complete:false}});
      for(const row of page.items) {
        expect(row).toMatchObject({verification:"live_metadata",source:"catalog"});
        rows.push([row.id,row.relative_path]);
      }
      if(!page.continuation) break;
      page=await run({...params,continuation:page.continuation});
    }
    expect(page.continuation).toBeUndefined();
    const calls=trace.length-start;
    expect(calls).toBeLessThanOrEqual(256);
    return {rows,calls,page};
  }
  return {run,search,trace,parent,target,query,fetcher,revoke:()=>{revoked=true;},
    change:()=>{for(const row of metadata.values()) Object.assign(row,{eTag:"v2"});},
    async close(){await service.stop();vi.useRealTimers();instructions.clear();rmSync(state,{recursive:true});}};
}
