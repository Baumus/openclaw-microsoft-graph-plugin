import {expect,it,vi} from "vitest";
import {scopedCandidates} from "./connection-view.js";
const root={drive:"a",item:"root"};
function fixture(){
  return {
    current:()=>true, preflight:async()=>true,
    source:vi.fn(()=>[
      {id:"hidden",name:"hidden",parent:"root",folder:true,target:{drive:"b",item:"remote"}},
      ...["one","two"].map(name=>({id:name,name,parent:"root",folder:false}))
    ]),
    allowed:(path:string)=>path!=="hidden",
    revalidate:vi.fn(async()=>true)
  };
}
it("preflights before lookup and skips excluded subtrees before matching",async()=>{
  const v=fixture();
  const match=vi.fn(()=>true);
  expect(await scopedCandidates(root,{...v,preflight:async()=>false},match,2)).toEqual({status:"unavailable",files:[]});
  expect(v.source).not.toHaveBeenCalled();
  const answer=await scopedCandidates(root,v,match,2);
  expect(v.source).toHaveBeenCalledTimes(1);
  expect(match.mock.calls).toEqual([["one"],["two"]]);
  expect(answer.files).toHaveLength(2);
});
it.each(["revoked","moved","error"])("discards earlier hits on %s",async cause=>{
  const v=fixture();
  let valid=true;
  v.current=()=>valid;
  v.revalidate.mockResolvedValueOnce(true).mockImplementationOnce(async()=>{
    if(cause==="error") throw Error("private provider details");
    if(cause==="revoked") valid=false;
    return cause!=="moved";
  });
  expect(await scopedCandidates(root,v,()=>true,2)).toEqual({status:"unavailable",files:[]});
  expect(v.revalidate).toHaveBeenCalledTimes(2);
});
it.each(["same-drive","transient","nested-denied-route"] as const)(
  "withholds unverified positives: %s",async cause=>{
    const v=fixture();
    const missing={drive:cause==="same-drive"?"a":"b",item:"missing"};
    const nested={drive:"c",item:"nested"};
    const link={id:"link",name:"link",folder:true,parent:"root",target:missing};
    const file={id:"one",name:"one",folder:false,parent:"root"};
    const result=await scopedCandidates(root,{
      ...v,requireComplete:true,uniquePhysical:true,allowed:()=>true,
      source:t=>t.item==="root"?[file,link,...(cause==="nested-denied-route"?
        [{...link,id:"alias",name:"alias",target:nested}]:[])]:
        t.item==="nested"?[{...link,parent:"nested",target:{drive:"a",item:"missing"}}]:undefined,
      // Unknown linked subtrees cannot prove that all aliases were checked.
    },()=>true,2);
    expect(result.files).toEqual([]);
    expect(v.revalidate).not.toHaveBeenCalled();
  });
it.each(["One.xlsx","Missing.xlsx"])("does not treat a denied C → B shortcut as an empty subtree: %s",async query=>{
  const v=fixture();
  const B={drive:"b",item:"b"}, C={drive:"c",item:"c"};
  const mirror={id:"mirror",name:"Mirror",parent:"root",folder:true,target:C};
  const hidden={...mirror,id:"nested",name:"Nested",parent:"c",target:B};
  const feeds=new Map([
    ["a",[mirror,{...mirror,id:"shared",name:"Shared",target:B}]],
    ["c",[hidden]]
  ]);
  const view={...v,uniquePhysical:true,requireComplete:true,allowed:()=>true,
    source:(t:typeof root)=>t.drive==="c"?undefined:t.drive==="b"?
      [{id:"f1",name:"One.xlsx",parent:"b",folder:false}]:feeds.get(t.drive),
    deniedLink:(t:typeof root)=>t.drive==="c",
    prepareRoutes:vi.fn(async(paths:string[])=>!paths.some(p=>p.startsWith("Mirror/Nested/")))
  };
  expect(await scopedCandidates(root,view,p=>p.endsWith(query),2)).toEqual({status:"unavailable",files:[]});
  expect(v.revalidate).not.toHaveBeenCalled();
});
it("never upgrades a local miss to synchronized evidence",async()=>{
  expect(await scopedCandidates(root,fixture(),()=>false,2)).toEqual({status:"partial",files:[]});
});

import {connectionQueue} from "./connection-queue.js";
it("holds back a linked result when its source is deleted during live validation",async()=>{
  vi.useFakeTimers();
  try {
    const remote={drive:"b",item:"other"};
    const run=connectionQueue([root],()=>true,async(t,c)=>{
      if(c) return {changes:[{id:"edge",deleted:true as const}],checkpoint:"removed"};
      return {changes:t.drive==="a"?[{id:"edge",name:"link",parent:"root",folder:true,target:remote}]:
        [{id:"doc",name:"report",parent:"other",folder:false}],checkpoint:"initial"};
    });
    const pass=()=>run(new AbortController().signal);
    await pass(); await pass();
    const gate={current:()=>true,preflight:async()=>true,allowed:()=>true,revalidate:async()=>true};
    expect((await run.candidates(remote,gate,()=>true,1)).status).toBe("unavailable");
    expect((await run.candidates(root,gate,()=>true,1)).files).toEqual([{driveId:"b",itemId:"doc",path:"link/report"}]);
    vi.advanceTimersByTime(120000);
    const result=await run.candidates(root,{...gate,revalidate:async()=>{await pass();return true;}},()=>true,1);
    expect(result).toEqual({status:"unavailable",files:[]});
    expect((await run.candidates(root,gate,()=>true,1)).files).toEqual([]);
  } finally {vi.useRealTimers();}
});

it.each(["direct","caller","host"])("sanitizes an initial throwing %s fence before preflight",async source=>{
  const fail=()=>{throw Error("synthetic-private-diagnostic");};
  const v=fixture();
  const gate={...v,preflight:vi.fn(v.preflight),current:source==="host"?()=>true:fail};
  const run=connectionQueue([root],source==="host"?fail:()=>true,async()=>({changes:[],checkpoint:"unused"}));
  const result=source==="direct"?scopedCandidates(root,gate,()=>true,1):run.candidates(root,gate,()=>true,1);
  await expect(result).resolves.toEqual({status:"unavailable",files:[]});
  expect(gate.preflight).not.toHaveBeenCalled();
  expect(v.source).not.toHaveBeenCalled();
});

it("451: refuses disclosure before validation if an equivalent source is missing",async()=>{
  const v=fixture();
  const result=await scopedCandidates(root,{...v,requireComplete:true,allowed:()=>true,
    source:t=>t.drive==="a"?v.source():undefined},()=>true,2);
  expect(result).toEqual({status:"unavailable",files:[]});
  expect(v.revalidate).not.toHaveBeenCalled();
});

it("validates 100 equivalent routes but counts one physical result",async()=>{
  const v=fixture();
  const view={...v,uniquePhysical:true,allowed:()=>true,source:(t:typeof root)=>t.drive==="a"
    ?Array.from({length:100},(_,i)=>({id:String(i),name:String(i),parent:"root",folder:true,target:{drive:"b",item:"remote"}}))
    :[{id:"one",name:"one",parent:"remote",folder:false}]};
  expect((await scopedCandidates(root,view,()=>true,1)).files).toHaveLength(1);
  expect(v.revalidate).toHaveBeenCalledTimes(100);
  v.revalidate.mockResolvedValueOnce(true).mockResolvedValueOnce(false);
  expect((await scopedCandidates(root,view,()=>true,1)).files).toEqual([]);
});

it.each([100,101])("fails closed only above the physical result bound (%i)",async count=>{
  const view={...fixture(),uniquePhysical:true,source:()=>Array.from({length:count},(_,i)=>({
    id:String(i),parent:"root",name:String(i),folder:false
  }))};
  const result=await scopedCandidates(root,view,()=>true,100);
  expect(result.status).toBe(count===100?"partial":"unavailable");
  expect(result.files).toHaveLength(count===100?100:0);
});

it.each([true,false])("isolates rejected identities but not their aliases, reverse=%s",async reverse=>{
  const folders=["first","second","other"].map(id=>({
    id,name:id,parent:"root",folder:true,target:{drive:id==="other"?"c":"b",item:"remote"}
  }));
  const view={...fixture(),uniquePhysical:true,requireComplete:true,
    source:({drive}:{drive:string})=>drive==="a"?(reverse?folders.reverse():folders):
      [{id:"same",name:"hit",parent:"remote",folder:false}],
    revalidate:async({path}:{path:string})=>path!=="second/hit"};
  expect(await scopedCandidates(root,view,p=>p.endsWith("/hit"),2)).toEqual({
    status:"partial",files:[{driveId:"c",itemId:"same",path:"other/hit"}]
  });
});

it.each(["limit","unknown"] as const)("projection refuses %s without provider detail",async cause=>{
  const v=fixture(), onFailure=vi.fn();
  const result=await scopedCandidates(root,{...v,uniquePhysical:true,onFailure},()=>{
    if(cause==="unknown") throw Error("route_limit");
    return true;
  },1);
  expect(result).toEqual({status:"unavailable",files:[]});
  expect(onFailure.mock.calls).toEqual([[cause==="limit"?"budget_exhausted":"unknown"]]);
  expect(v.revalidate).not.toHaveBeenCalled();
});
it("projection distinguishes exhausted traversal from missing coverage",async()=>{
  const {projectionFailure}=await import("./connection-view.js");
  const walk={complete:false,exhausted:true};
  expect(projectionFailure(walk,true)).toBe("budget_exhausted");
  expect(projectionFailure(walk,false)).toBeUndefined();
  expect(projectionFailure(walk,false,true)).toBe("budget_exhausted");
});

it.each(["revoked","route cap","none ready"] as const)("451: overflow preflight fails closed on %s",async cause=>{
  const v=fixture();
  let active=true;
  const preflightRoute=vi.fn(async()=>{
    if(cause==="revoked") active=false;
    return cause!=="none ready";
  });
  const result=await scopedCandidates(root,{
    ...v,current:()=>active,uniquePhysical:true,independentRoutes:true,preflightRoute,
    source:()=>Array.from({length:cause==="route cap"?201:2},(_,i)=>({
      id:String(i),parent:"root",name:String(i),folder:false
    }))
  },()=>true,1);
  expect(result).toEqual({status:"unavailable",files:[]});
  expect(preflightRoute).toHaveBeenCalledTimes(cause==="route cap"?0:cause==="revoked"?1:2);
  expect(v.revalidate).not.toHaveBeenCalled();
});

it.each(["route cap","directory cap","revoked","none ready"] as const)(
  "451: directory preflight rejects overflow on %s before live verification",async cause=>{
    const v=fixture(),onFailure=vi.fn();
    let active=true;
    const preflightRoute=vi.fn(async()=>{
      if(cause==="revoked") active=false;
      return cause!=="none ready";
    });
    // 201 aliases, only 67 physical files: the route cap must stand independently.
    const result=await scopedCandidates(root,{
      ...v,onFailure,current:()=>active,uniquePhysical:true,independentRoutes:true,
      preflightRoute,directoryScopedPreflight:true,allowed:()=>true,
      source:t=>t.drive==="a"?Array.from({length:cause==="directory cap"?102:3},(_,i)=>({
        id:String(i),name:String(i),parent:"root",folder:true,target:{drive:"b",item:"remote"}
      })):Array.from({length:67},(_,i)=>({id:String(i),name:String(i),parent:"remote",folder:false}))
    },()=>true,100);
    expect(result).toEqual({status:"unavailable",files:[]});
    expect(onFailure).toHaveBeenCalledWith(cause.endsWith("cap")?"budget_exhausted":"unknown");
    expect(preflightRoute).toHaveBeenCalledTimes(cause==="directory cap"?0:cause==="revoked"?1:3);
    expect(v.revalidate).not.toHaveBeenCalled();
  });
