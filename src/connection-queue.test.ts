import {expect,it} from "vitest";
import {connectionQueue} from "./connection-queue.js";
const a={drive:"A",item:"p"}, b={drive:"B",item:"p"};
const edge=(id:string,target:typeof a)=>({id,target,parent:"p",folder:true,name:id});
it("449: deduplicates aliases and cycles, waiting for final page",async()=>{
  const seen:string[]=[];
  const pass=connectionQueue([a],()=>true,async(t,c)=>{
    seen.push(t.drive);
    if(t===a && !c) return {changes:[edge("1",b)],next:"next"};
    return {changes:[edge("2",t===a?b:a)],checkpoint:"end"};
  });
  for(let i=0;i<5;i++) await pass(new AbortController().signal);
  expect(seen).toEqual(["A","A","B"]);
});
it("449: fences revoked connection before scheduling a discovered target",async()=>{
  let valid=true;
  const pass=connectionQueue([a],()=>valid,async()=>{
    valid=false;
    return {changes:[edge("1",b)],checkpoint:"end"};
  });
  await expect(pass(new AbortController().signal)).rejects.toThrow("obsolete_feed");
  await expect(pass(new AbortController().signal)).rejects.toThrow("obsolete_partition");
});
it("rejects excess target fanout before publication",async()=>{
  const pass=connectionQueue([a],()=>true,async()=>({
    changes:Array.from({length:1024},(_,i)=>edge(String(i),{drive:"B",item:String(i)})),checkpoint:"end"}));
  await expect(pass(new AbortController().signal)).rejects.toThrow("target_limit");
});
import {vi} from "vitest";
import {FeedFailure} from "./connection-queue.js";
it.each([410,429])("449: handles HTTP %i without stale discovery or early retry",async status=>{
  vi.useFakeTimers();
  try {
    const seen:string[]=[];
    const run=connectionQueue([a],()=>true,async(t,c)=>{
      seen.push(t.drive+":"+(c??"new"));
      if(seen.length===2) throw new FeedFailure(status,"600");
      return {changes:seen.length===1?[edge("1",b)]:[],checkpoint:"done"};
    });
    const pass=()=>run(new AbortController().signal);
    await pass();
    vi.advanceTimersByTime(120000);
    await expect(pass()).rejects.toThrow("feed_unavailable");
    vi.advanceTimersByTime(599999);
    await pass();
    expect(seen).toEqual(["A:new","A:done"]);
    vi.advanceTimersByTime(1);
    await pass(); await pass();
    expect(seen.slice(2)).toEqual(status===410?["A:new"]:["B:new","A:done"]);
  } finally { vi.useRealTimers(); }
});

it.each([401,403,404,"parent","anchor","orphan"] as const)("quarantines dependent targets on %s",async cause=>{
  vi.useFakeTimers();
  try {
    const seen:string[]=[];
    const run=connectionQueue([a],()=>true,async t=>{
      seen.push(t.drive);
      if(t!==a) return {changes:[],checkpoint:"remote"};
      if(seen.length===1) return {changes:[
        {id:"folder",parent:cause==="orphan"?"missing":a.item,folder:true,name:"folder"},
        {...edge("shortcut",b),parent:"folder"}
      ],checkpoint:"initial"};
      if(typeof cause==="number") throw new FeedFailure(cause,null);
      return {changes:[{id:cause==="anchor"?a.item:"folder",deleted:true as const}],checkpoint:"delta"};
    });
    const pass=()=>run(new AbortController().signal);
    await pass();
    if(cause!=="orphan"){
      vi.advanceTimersByTime(120000);
      if(typeof cause==="number" || cause==="anchor") await expect(pass()).rejects.toThrow("feed_unavailable");
      else await pass();
    }
    await pass();
    expect(seen).toEqual(cause==="orphan"?["A"]:["A","A"]);
  } finally {vi.useRealTimers();}
});

it("451: proves only fresh exhaustive misses across confirmed targets",async()=>{
  let live=true;
  const pass=connectionQueue([a],()=>live,async t=>t.drive==="A"
    ? {changes:[edge("Shared",b)],checkpoint:"a"}
    : {changes:[{id:"file",parent:"p",name:"found",folder:false}],checkpoint:"b"});
  const signal=new AbortController().signal;
  const miss=()=>pass.proveMiss(a,()=>true,()=>false);
  await pass(signal);
  expect(miss()).toBeUndefined();
  const first=Date.now();
  await pass(signal);
  expect(miss()).toBeLessThanOrEqual(first);
  expect(pass.proveMiss(b,()=>true,()=>false)).toBeUndefined();
  expect(pass.proveMiss(a,()=>false,()=>false)).toBeUndefined();
  expect(pass.proveMiss(a,()=>true,path=>path==="Shared/found")).toBeUndefined();
  live=false;
  expect(miss()).toBeUndefined();
});

it.each(["expiry","pending","error"] as const)("451: suppresses a prior miss on %s",async fault=>{
  const {vi}=await import("vitest");
  vi.useFakeTimers();
  try {
    const start=Date.UTC(2026,0,1);
    vi.setSystemTime(start);
    const signal=new AbortController().signal;
    const pass=connectionQueue([a],()=>true,async(_,cursor)=>{
      if(!cursor) return {changes:[],checkpoint:"initial"};
      if(fault==="error") throw Error("offline");
      return {changes:[],next:"second"};
    });
    const miss=()=>pass.proveMiss(a,()=>true,()=>false);
    await pass(signal);
    expect(miss()).toBe(start);
    if(fault==="expiry"){
      vi.setSystemTime(start+299999);
      expect(miss()).toBe(start);
      vi.setSystemTime(start+300000);
    } else {
      vi.setSystemTime(start+120000);
      if(fault==="error") await expect(pass(signal)).rejects.toThrow("offline");
      else await pass(signal);
    }
    expect(miss()).toBeUndefined();
  } finally {vi.useRealTimers();}
});
