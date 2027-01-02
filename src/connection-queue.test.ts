import {getEventListeners} from "node:events";
import {DatabaseSync} from "node:sqlite";
import {randomBytes} from "node:crypto";
import {generationStore} from "./connection-store.js";
import {expect,it,vi} from "vitest";
import {connectionQueue} from "./connection-queue.js";
const a={drive:"A",item:"p"}, b={drive:"B",item:"p"};
it.each(["published","timeout","abort","revoked"] as const)("446: bounded miss recheck on %s",async mode=>{
  vi.useFakeTimers();
  try {
    let release!:()=>void;
    let valid=true;
    const hold=new Promise<void>(resolve=>{release=resolve;});
    const reader=new AbortController(), worker=new AbortController();
    const queue=connectionQueue([a,b],()=>valid,async target=>{
      if(target.drive===b.drive) await hold;
      return {changes:[],checkpoint:"end"};
    });
    const proof=()=>queue.proveMiss(a,()=>valid && !reader.signal.aborted,()=>true,()=>false);
    await queue(worker.signal);
    const original=proof();
    expect(original).toBeDefined();
    const active=queue(worker.signal);
    expect(proof()).toBeUndefined();
    const waiting=queue.waitForIdle(reader.signal);
    expect(waiting).toBeDefined();
    expect(getEventListeners(reader.signal,"abort")).toHaveLength(1);
    if(mode==="timeout") await vi.advanceTimersByTimeAsync(250);
    if(mode==="abort") reader.abort();
    if(mode==="revoked") valid=false;
    const settled=Promise.allSettled([active]);
    if(mode==="published" || mode==="revoked") release();
    await waiting;
    expect(getEventListeners(reader.signal,"abort")).toHaveLength(0);
    expect(proof()).toBe(mode==="published"?original:undefined);
    expect(vi.getTimerCount()).toBe(0);
    release();
    await settled;
  } finally { vi.useRealTimers(); }
});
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
    : {changes:[{id:"file",parent:"p",name:"found",folder:false,version:"v1"}],checkpoint:"b"});
  const signal=new AbortController().signal;
  const miss=()=>pass.proveMiss(a,()=>true,()=>true,()=>false);
  await pass(signal);
  expect(miss()).toBeUndefined();
  const first=Date.now();
  await pass(signal);
  expect(miss()).toBeLessThanOrEqual(first);
  expect(pass.proveMiss(b,()=>true,()=>true,()=>false)).toBeUndefined();
  expect(pass.proveMiss(a,()=>false,()=>true,()=>false)).toBeUndefined();
  expect(pass.proveMiss(a,()=>true,()=>true,path=>path==="Shared/found")).toBeUndefined();
  const observed=vi.fn(()=>false);
  expect(pass.proveMiss(a,()=>true,()=>true,observed)).toBeTruthy();
  expect(observed).toHaveBeenCalledWith("Shared/found",b.drive,
    expect.objectContaining({id:"file",parent:"p",version:"v1"}));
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
    const miss=()=>pass.proveMiss(a,()=>true,()=>true,()=>false);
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
    const limited=vi.fn();
    expect(pass.proveMiss(a,()=>true,()=>true,()=>false,limited)).toBeUndefined();
    if(fault==="expiry") expect(limited.mock.calls).toEqual([[{status:"stale",reason:"overdue",oldest:start}]]);
    else expect(limited).not.toHaveBeenCalled();
  } finally {vi.useRealTimers();}
});

it("excludes hidden matches before computing coverage",async()=>{
  const pass=connectionQueue([a],()=>true,async t=>t.drive==="A"
    ? {changes:[edge("Shared",b)],checkpoint:"a"}
    : {changes:[{id:"file",parent:"p",name:"found",folder:false}],checkpoint:"b"});
  const signal=new AbortController().signal;
  await pass(signal); await pass(signal);
  const match=vi.fn(()=>true);
  const visible=(path:string)=>path!=="Shared";
  expect(pass.proveMiss(a,()=>true,visible,match)).toBeTruthy();
  expect(match).not.toHaveBeenCalled();
});
it("450: unsupported delta schedules children but never proves a negative",async()=>{
  const read=vi.fn(async()=>({value:[{id:"l",name:"Link",folder:{},parentReference:{driveId:"A",id:"p"},
    remoteItem:{id:"p",folder:{},parentReference:{driveId:"B"}}}]}));
  const feeds:string[]=[];
  const pass=connectionQueue([a],()=>true,async t=>{
    feeds.push(t.drive);
    if(t.drive==="A") throw new FeedFailure(501,null);
    return {changes:[],checkpoint:"done"};
  },undefined,read);
  for(let i=0;i<3;i++) await pass(new AbortController().signal);
  expect(read).toHaveBeenCalledTimes(1);
  expect(feeds).toEqual(["A","B"]);
  expect(pass.proveMiss(a,()=>true,()=>true,()=>false)).toBeUndefined();
});
it("450: denied delta never probes children",async()=>{
  const read=vi.fn();
  const pass=connectionQueue([a],()=>true,async()=>{throw new FeedFailure(403,null);},undefined,read);
  await expect(pass(new AbortController().signal)).rejects.toMatchObject({status:403});
  await pass(new AbortController().signal);
  expect(read).not.toHaveBeenCalled();
});
it("450: fresh delta replaces snapshot files and detached shortcuts",async()=>{
  vi.useFakeTimers();
  try {
    let unsupported=true;
    const calls:string[]=[];
    const parentReference={driveId:"A",id:"p"};
    const pass=connectionQueue([a],()=>true,async(t,cursor)=>{
      calls.push(t.drive);
      if(t.drive==="A") {
        expect(cursor).toBeUndefined();
        if(unsupported) throw new FeedFailure(501,null);
      }
      return {changes:[],checkpoint:"done"};
    },undefined,async()=>({value:[
      {id:"old",name:"gone.txt",file:{},parentReference},
      {id:"edge",name:"Removed",folder:{},parentReference,
        remoteItem:{id:"p",folder:{},parentReference:{driveId:"B"}}}
    ]}));
    const signal=new AbortController().signal;
    await pass(signal); await pass(signal); await pass(signal);
    expect(calls).toEqual(["A","B"]);
    unsupported=false;
    await vi.advanceTimersByTimeAsync(120001);
    await pass(signal); await pass(signal);
    expect.soft(calls).toEqual(["A","B","A"]);
    expect(pass.proveMiss(a,()=>true,()=>true,path=>path==="gone.txt")).toBe(Date.now());
  } finally {vi.useRealTimers();}
});
it.each([true,false])("450: linked folder requires independent access after denied Delta: %s",async allowed=>{
  const urls:string[]=[];
  const pass=connectionQueue([a],()=>true,async t=>{
    if(t.drive==="B") throw new FeedFailure(403,null);
    return {changes:[edge("shared",b)],checkpoint:"root"};
  },undefined,async url=>{
    urls.push(url);
    if(url.includes("/children?")) return {value:[]};
    return {id:"p",folder:{},parentReference:{driveId:allowed?"B":"wrong"}};
  });
  const signal=new AbortController().signal;
  for(let i=0;i<4;i++) await pass(signal);
  expect(urls[0]).toContain("/drives/B/items/p?");
  expect(urls.filter(url=>url.includes("/children?"))).toHaveLength(allowed?1:0);
  expect(pass.proveMiss(a,()=>true,()=>true,()=>false)).toBeUndefined();
});

it.each(["empty","replay","version","delete","revoke"] as const)("446: in-flight candidate during %s delta",async kind=>{
  vi.useFakeTimers();
  try {
    const signal=new AbortController().signal;
    const pass=connectionQueue([a],()=>true,async(_,cursor)=>{
      if(!cursor) return {changes:[{id:"f",parent:"p",name:"hit",folder:false}],checkpoint:"first"};
      if(kind==="revoke") throw new FeedFailure(403,null);
      return {changes:kind==="delete"?[{id:"f",deleted:true}]:
        kind==="replay" || kind==="version" ? [{id:"f",parent:"p",name:"hit",folder:false,
          ...(kind==="version"?{version:"changed"}:{})}]:[],checkpoint:"second"};
    });
    await pass(signal);
    const before=pass.pageGeneration();
    const result=await pass.candidates(a,{current:()=>true,preflight:async()=>true,
      allowed:()=>true,uniquePhysical:true,requireComplete:true,revalidate:async()=>{
        vi.advanceTimersByTime(121000);
        if(kind==="revoke") await expect(pass(signal)).rejects.toThrow("feed_unavailable");
        else await pass(signal);
        return true;
      }},()=>true,100);
    expect(pass.pageGeneration()).not.toBe(before);
    expect(result).toEqual(kind==="empty" || kind==="replay"
      ? {status:"partial",files:[{driveId:"A",itemId:"f",path:"hit"}]}
      : {status:"unavailable",files:[]});
  } finally {vi.useRealTimers();}
});

it("446: projects two linked identities and dates misses behind 50000 local files",async()=>{
  const file=(id:string,name:string)=>({id,name,parent:"p",folder:false,version:"v1"});
  const queue=connectionQueue([a],()=>true,async t=>({
    changes:t.drive==="A" ? [
      ...Array.from({length:50000},(_,i)=>file(String(i),"local"+i)),
      edge("Left",b),edge("Right",{drive:"C",item:"p"})
    ] : [file("needle","Needle.pdf")],checkpoint:"end"
  }));
  for(let i=0;i<3;i++) await queue(new AbortController().signal);
  const hits=await queue.candidates(a,{current:()=>true,preflight:async()=>true,
    allowed:()=>true,requireComplete:true,uniquePhysical:true,revalidate:async()=>true},
    path=>path.endsWith("/Needle.pdf"),10);
  expect.soft(hits.files.map(row=>row.driveId).sort()).toEqual(["B","C"]);
  expect(queue.proveMiss(a,()=>true,()=>true,()=>false)).toEqual(expect.any(Number));
  expect(queue.proveMiss(a,()=>true,()=>true,path=>path==="Right/Needle.pdf")).toBeUndefined();
});

it("446: completes 1250 pages before exposing late files and linked sources",async()=>{
  let count=0;
  const file=(id:string,name:string)=>({id,name,parent:"p",folder:false,version:"v1"});
  const queue=connectionQueue([a],()=>true,async t=>{
    if(t.drive!=="A") return {changes:[file("needle","Needle.pdf")],checkpoint:"remote"};
    const changes=Array.from({length:200},()=>file(String(++count),"Document-"+count+".pdf"));
    return count<250000 ? {changes,next:String(count)} :
      {changes:[...changes,edge("Left",b),edge("Right",{drive:"C",item:"p"})],checkpoint:"end"};
  });
  const signal=new AbortController().signal;
  const miss=()=>queue.proveMiss(a,()=>true,()=>true,()=>false);
  for(let i=0;i<1249;i++) await queue(signal);
  expect(miss()).toBeUndefined();
  for(let i=0;i<3;i++) await queue(signal);
  const hits=await queue.candidates(a,{current:()=>true,preflight:async()=>true,
    allowed:()=>true,requireComplete:true,uniquePhysical:true,revalidate:async()=>true},
    path=>path.endsWith("/Needle.pdf") || path==="Document-250000.pdf",10);
  expect(hits.files.map(row=>row.driveId).sort()).toEqual(["A","B","C"]);
  expect(miss()).toEqual(expect.any(Number));
},30000);

it.each(["match","different-id","different-parent","different-name","excluded","duplicate","missing-version","version-change","pagination","403"])(
  "446: recover a missing root shortcut facet only on an unambiguous listing: %s",async kind=>{
    const alias={id:"alias",name:"Shared",parent:"p",folder:true,version:kind==="missing-version"?undefined:"v1"};
    const listed={eTag:kind==="version-change"?"v2":"v1",id:kind==="different-id"?"other":"alias",name:kind==="different-name"?"Other":"Shared",
      parentReference:{driveId:"A",id:kind==="different-parent"?"other":"p"},
      remoteItem:{id:"p",parentReference:{driveId:"B"},folder:{}}};
    const seen:string[]=[];
    const request=vi.fn(async()=>{
      if(kind==="403") throw new FeedFailure(403,null);
      return {value:kind==="duplicate"?[listed,listed]:[listed],...(kind==="pagination"?{"@odata.nextLink":"next"}:{})};
    });
    const roots=[{...a,reconcileLinks:kind!=="excluded"}];
    const pass=connectionQueue(roots,()=>true,async t=>{
      seen.push(t.drive);
      return {changes:t.drive==="A"?[alias]:[],checkpoint:"done"};
    },undefined,request);
    const signal=new AbortController().signal;
    await pass(signal);
    if(kind==="match" || kind==="excluded"){
      for(let i=0;i<3;i++) await pass(signal);
    }else{
      await expect(pass(signal)).rejects.toThrow("unresolved_root_links");
      expect(pass.proveMiss(a,()=>true,()=>true,()=>false)).toBeUndefined();
    }
    expect(seen).toEqual(kind==="match"?["A","B"]:["A"]);
    expect(request).toHaveBeenCalledTimes(kind==="excluded"?0:1);
  });

it.each(["drive","item","version","name","local","missing","match"])(
  "446: known root alias consistency before absence proof: %s",async kind=>{
    const alias={id:"alias",name:"Shared",parent:"p",folder:true,version:"v1",target:{drive:"B",item:"p"}};
    const listed={id:"alias",name:kind==="name"?"Other":"Shared",eTag:kind==="version"?"v2":"v1",
      parentReference:{driveId:"A",id:"p"},folder:{},...(kind==="local"?{}:{
        remoteItem:{id:kind==="item"?"q":"p",parentReference:{driveId:kind==="drive"?"C":"B"},folder:{}}})};
    const pass=connectionQueue([{...a,reconcileLinks:true,discoverLinks:true}],()=>true,async t=>({
      changes:t.drive==="A"?[alias]:[],checkpoint:"done"
    }),undefined,async()=>({value:kind==="missing"?[]:[listed]}));
    const signal=new AbortController().signal;
    await pass(signal);
    if(kind==="match"){
      await pass(signal);
      await pass(signal);
    }else await expect(pass(signal)).rejects.toThrow("unresolved_root_links");
    const proof=pass.proveMiss(a,()=>true,()=>true,path=>path.endsWith("/Needle.pdf"));
    if(kind==="match") expect(proof).toBeTruthy();
    else expect(proof).toBeUndefined();
  });

it("446: file-only bootstrap delays absence until the first reader batch and root check finish",async()=>{
  vi.useFakeTimers();
  try{
    const list=vi.fn(async()=>({value:[]}));
    const started=Date.now();
    const delta=vi.fn();
    const pass=connectionQueue([{...a,reconcileLinks:true,discoverLinks:true}],()=>true,async(_,cursor)=>{
      delta();
      return {
        changes:cursor?[]:[{id:"file",parent:"p",folder:false,name:"local",version:"v"}],checkpoint:"one"
      };
    },undefined,list);
    const signal=new AbortController().signal;
    const miss=()=>pass.proveMiss(a,()=>true,()=>true,()=>false);
    await pass(signal);
    expect(miss()).toBeUndefined();
    vi.advanceTimersByTime(5999);
    await pass(signal);
    expect(list).not.toHaveBeenCalled();
    vi.advanceTimersByTime(1);
    await pass(signal);
    expect(miss()).toBeUndefined();
    await pass(signal);
    expect(list).toHaveBeenCalledTimes(1);
    expect(delta).toHaveBeenCalledTimes(1);
    expect(miss()).toBe(started);
  }finally{vi.useRealTimers();}
});

it("446: listing-only links expire on empty Delta and cannot override tombstones",async()=>{
  vi.useFakeTimers();
  try {
    const link={id:"alias",name:"Shared",eTag:"v1",parentReference:{driveId:"A",id:"p"},
      remoteItem:{id:"p",parentReference:{driveId:"B"},folder:{}}};
    let phase=0;
    const pass=connectionQueue([{...a,reconcileLinks:true,discoverLinks:true}],()=>true,async t=>({
      changes:t.drive==="B"?[{id:"x",name:"file",parent:"p",folder:false,version:"v"}]:
        phase===2?[{id:"alias",deleted:true as const}]:[],checkpoint:"done"
    }),undefined,async()=>({value:phase===1?[]:[link]}));
    const signal=new AbortController().signal;
    const hits=async()=> (await pass.candidates(a,{current:()=>true,allowed:()=>true,requireComplete:true,
      preflight:async()=>true,revalidate:async()=>true},()=>true,10)).files;
    for(let i=0;i<4;i++) await pass(signal);
    expect(await hits()).toHaveLength(1);
    phase=1;
    vi.advanceTimersByTime(120001);
    for(let i=0;i<4;i++) await pass(signal);
    expect(await hits()).toHaveLength(0);
    phase=2;
    vi.advanceTimersByTime(120001);
    await pass(signal);
    await expect(pass(signal)).rejects.toThrow("unresolved_root_links");
    expect(pass.proveMiss(a,()=>true,()=>true,()=>false)).toBeUndefined();
  }finally{vi.useRealTimers();}
});

it("446: supplemental 403 preserves verified local candidates, blocks misses and retries",async()=>{
  vi.useFakeTimers();
  try{
    let denied=true;
    const pass=connectionQueue([{...a,reconcileLinks:true}],()=>true,async(_,cursor)=>({
      changes:cursor?[{id:"dir",parent:"p",folder:true,name:"Shared",version:"v"}]:
        [{id:"file",parent:"p",folder:false,name:"local",version:"v"}],checkpoint:"one"
    }),undefined,async()=>{
      if(denied) throw new FeedFailure(403,null);
      return {value:[{id:"dir",name:"Shared",parentReference:{driveId:"A",id:"p"},folder:{},eTag:"v"}]};
    });
    const signal=new AbortController().signal;
    const miss=()=>pass.proveMiss(a,()=>true,()=>true,()=>false);
    await pass(signal);
    expect(miss()).toBeTruthy();
    vi.advanceTimersByTime(120001);
    await pass(signal);
    await expect(pass(signal)).rejects.toThrow("unresolved_root_links");
    expect(miss()).toBeUndefined();
    const hits=await pass.candidates(a,{current:()=>true,allowed:()=>true,requireComplete:true,
      preflight:async()=>true,revalidate:async()=>true},path=>path==="local",1);
    expect(hits.files.map(x=>x.itemId)).toEqual(["file"]);
    denied=false;
    vi.advanceTimersByTime(30001);
    await pass(signal);
    await pass(signal);
    expect(miss()).toBeTruthy();
  }finally{vi.useRealTimers();}
});

it.each(["ok","duplicate","loop","wrong-root","version"])("446: paged root links %s",async kind=>{
  const next="https://graph.microsoft.com/v1.0/drives/A/items/p/children?$skiptoken=two";
  const alias={...edge("alias",b),version:"v1"};
  const listed={id:"alias",name:"alias",eTag:"v1",parentReference:{driveId:"A",id:"p"},folder:{},
    remoteItem:{id:"p",parentReference:{driveId:"B"},folder:{}}};
  const drives:string[]=[],urls:string[]=[];
  const pass=connectionQueue([{...a,reconcileLinks:true,discoverLinks:true}],()=>true,async t=>{
    drives.push(t.drive);
    return {changes:t.drive==="A"?[alias]:[],checkpoint:"done"};
  },undefined,async url=>{
    urls.push(url);
    if(urls.length===1) return {value:kind==="duplicate"?[listed]:[],
      "@odata.nextLink":kind==="wrong-root"?next.replace("/A/","/B/"):next};
    return {value:[{...listed,eTag:kind==="version"?"v2":"v1"}],...(kind==="loop"?{"@odata.nextLink":next}:{})};
  });
  const s=new AbortController().signal;
  const proof=()=>pass.proveMiss(a,()=>true,()=>true,path=>path.endsWith("/Needle.pdf"));
  await pass(s);
  expect(urls).toHaveLength(0);
  if(kind!=="wrong-root") await pass(s);
  expect(proof()).toBeUndefined();
  expect(drives).toEqual(["A"]);
  if(kind==="ok"){
    await pass(s);
    expect(urls[1]).toBe(next);
    await pass(s);
    expect(drives).toEqual(["A","B"]);
    expect(proof()).toBeTruthy();
  }else{
    await expect(pass(s)).rejects.toThrow("unresolved_root_links");
    expect(urls).toHaveLength(kind==="wrong-root"?1:2);
    expect(proof()).toBeUndefined();
  }
});

it.each(["resume","abort","revoke","retry"])("446: file-only bootstrap page two %s",async kind=>{
  vi.useFakeTimers();
  try{
    const controller=new AbortController(), signal=controller.signal;
    let valid=true;
    const next="https://graph.microsoft.com/v1.0/drives/A/items/p/children?$skiptoken=two";
    const urls:string[]=[];
    const delta=vi.fn(async()=>({changes:[{id:"file",parent:"p",folder:false,name:"local",version:"v"}],checkpoint:"one"}));
    const pass=connectionQueue([{...a,reconcileLinks:true,discoverLinks:true}],()=>valid,delta,undefined,async url=>{
      urls.push(url);
      if(url!==next) return {value:[],"@odata.nextLink":next};
      if(kind==="abort") controller.abort();
      if(kind==="revoke") valid=false;
      if(kind==="retry" && urls.length===2) throw Error("offline");
      return {value:[]};
    });
    const proof=()=>pass.proveMiss(a,()=>true,()=>true,()=>false);
    const started=Date.now();
    await pass(signal);
    vi.advanceTimersByTime(6000);
    await pass(signal);
    await pass(signal);
    expect(urls).toHaveLength(1);
    expect(proof()).toBeUndefined();
    if(kind==="resume") await pass(signal);
    else {
      await expect(pass(signal)).rejects.toThrow();
      expect(proof()).toBeUndefined();
      if(kind!=="retry") return;
      vi.advanceTimersByTime(30001);
      for(let i=0;i<3;i++) await pass(signal);
      expect(urls).toEqual([urls[0],next,urls[0],next]);
      expect(delta).toHaveBeenCalledTimes(2);
      expect(delta).toHaveBeenLastCalledWith(expect.objectContaining(a),"one",signal);
      expect(proof()).toBe(started+36001);
      return;
    }
    expect(urls[1]).toBe(next);
    expect(delta).toHaveBeenCalledTimes(1);
    expect(proof()).toBe(started);
  }finally{vi.useRealTimers();}
});

it("446: terminal listing CAS refusal fences the generation",async()=>{
  const next="https://graph.microsoft.com/v1.0/drives/A/items/p/children?$skiptoken=two";
  const publish=vi.fn(()=>false);
  const store={read:()=>undefined,retryAt:()=>0,publish} as unknown as Parameters<typeof connectionQueue>[3];
  const pass=connectionQueue([{...a,reconcileLinks:true,discoverLinks:true}],()=>true,
    async()=>({changes:[],checkpoint:"done"}),store,async url=>url===next?{value:[]}:{value:[],"@odata.nextLink":next});
  const signal=new AbortController().signal;
  await pass(signal);
  await pass(signal);
  expect(publish).not.toHaveBeenCalled();
  await expect(pass(signal)).rejects.toThrow("stale_generation");
  expect(publish).toHaveBeenCalledTimes(1);
  expect(pass.needsReload()).toBe(true);
  expect(pass.proveMiss(a,()=>true,()=>true,()=>false)).toBeUndefined();
});

it("446: combined delta and two listing pages exceed partition budget; retry starts clean",async()=>{
  vi.useFakeTimers();
  const next="https://graph.microsoft.com/v1.0/drives/A/items/p/children?$skiptoken=two";
  const delta={changes:[],checkpoint:"budget"};
  const first={value:[],"@odata.nextLink":next}, last={value:[]};
  const sizes=new Map([delta,first,last].map(page=>[JSON.stringify(page),32*1024*1024]));
  const original=Buffer.byteLength;
  const spy=vi.spyOn(Buffer,"byteLength").mockImplementation((value,encoding)=>
    (typeof value==="string"?sizes.get(value):undefined)??original(value,encoding));
  try{
    const urls:string[]=[];
    const pass=connectionQueue([{...a,reconcileLinks:true,discoverLinks:true}],()=>true,async()=>delta,
      undefined,async url=>{urls.push(url);return url===next?last:first;});
    const s=new AbortController().signal;
    const miss=()=>pass.proveMiss(a,()=>true,()=>true,()=>false);
    sizes.set(JSON.stringify(last),32*1024*1024+1);
    await pass(s);
    await pass(s);
    await expect(pass(s)).rejects.toThrow("partition_limit");
    expect(miss()).toBeUndefined();
    vi.advanceTimersByTime(30001);
    sizes.set(JSON.stringify(last),32*1024*1024);
    for(let i=0;i<3;i++) await pass(s);
    expect(urls).toEqual([urls[0],next,urls[0],next]);
    expect(miss()).toBeTruthy();
  }finally{spy.mockRestore();vi.useRealTimers();}
});

it("446: abort during regular supplemental page two prevents publication",async()=>{
  const controller=new AbortController();
  const next="https://graph.microsoft.com/v1.0/drives/A/items/p/children?$skiptoken=two";
  const publish=vi.fn(()=>true);
  const store={read:()=>undefined,retryAt:()=>0,publish} as unknown as Parameters<typeof connectionQueue>[3];
  const pass=connectionQueue([{...a,reconcileLinks:true,discoverLinks:true}],()=>true,
    async()=>({changes:[],checkpoint:"done"}),store,async url=>{
      if(url!==next) return {value:[],"@odata.nextLink":next};
      controller.abort();
      return {value:[]};
    });
  await pass(controller.signal);
  await pass(controller.signal);
  await expect(pass(controller.signal)).rejects.toThrow();
  expect(publish).not.toHaveBeenCalled();
  expect(pass.proveMiss(a,()=>true,()=>true,()=>false)).toBeUndefined();
});

it("446: failed supplement releases staging before a different root reserves",async()=>{
  vi.useFakeTimers();
  const next="https://graph.microsoft.com/v1.0/drives/A/items/p/children?$skiptoken=two";
  const original=Buffer.byteLength;
  const spy=vi.spyOn(Buffer,"byteLength").mockImplementation((value,encoding)=>
    typeof value==="string" && value.includes('"checkpoint":"large-')?60*1024*1024:original(value,encoding));
  try{
    let bCalls=0;
    const pass=connectionQueue([{...a,reconcileLinks:true,discoverLinks:true},b],()=>true,
      async t=>({changes:[],checkpoint:t.drive==="B" && ++bCalls===1?"small":"large-"+t.drive}),
      undefined,async url=>{
        if(url===next) throw Error("offline");
        return {value:[],"@odata.nextLink":next};
      });
    const signal=new AbortController().signal;
    for(let i=0;i<3;i++) await pass(signal);
    await expect(pass(signal)).rejects.toThrow("unresolved_root_links");
    vi.advanceTimersByTime(120001);
    await pass(signal);
    expect(bCalls).toBe(2);
  }finally{spy.mockRestore();vi.useRealTimers();}
});

it.each(["local","seconds","date"])("446: missing linked folder respects %s retry boundary",async kind=>{
  vi.useFakeTimers();
  try{
    vi.setSystemTime(new Date("2026-01-01T00:00:00Z"));
    const delay=kind==="local"?60000:90000;
    const header=kind==="local"?null:kind==="seconds"?"90":new Date(Date.now()+delay).toUTCString();
    let attempts=0;
    const probe=vi.fn(async()=>{throw new FeedFailure(404,header);});
    const pass=connectionQueue([a],()=>true,async t=>{
      if(t.drive==="A") return {changes:[edge("link",b)],checkpoint:"root"};
      attempts++;
      throw new FeedFailure(404,null);
    },undefined,probe);
    const signal=new AbortController().signal;
    await pass(signal);
    await pass(signal);
    if(kind==="local") await pass(signal);
    else await expect(pass(signal)).rejects.toMatchObject({status:404,retryAt:Date.now()+delay});
    expect(probe).toHaveBeenCalledTimes(1);
    vi.advanceTimersByTime(delay-1);
    await pass(signal);
    expect(attempts).toBe(1);
    expect(pass.proveMiss(a,()=>true,()=>true,()=>false)).toBeUndefined();
    vi.advanceTimersByTime(1);
    await pass(signal);
    expect(attempts).toBe(2);
  }finally{vi.useRealTimers();}
});

it.each(["pending","shared","cold","linked","denied"] as const)("450: root checkpoint removal: %s",async mode=>{
  vi.useFakeTimers();
  try {
    const reset=vi.fn(()=>{throw Error("broken observer");});
    const roots=mode==="shared"?[a,{...a,drive:"C"}]:[a];
    const failure=new FeedFailure(mode==="denied"?403:410,null);
    const pass=connectionQueue(roots,()=>true,async(t,cursor)=>{
      if(mode==="cold" || (cursor && t.drive===(mode==="linked"?"B":"A"))) throw failure;
      if(t.drive==="B") return mode==="linked" || cursor
        ?{changes:[],checkpoint:"child"}:{changes:[],next:"continuation"};
      return {changes:[edge("alias",b)],checkpoint:"root"};
    },undefined,undefined,undefined,undefined,undefined,reset);
    const signal=new AbortController().signal;
    if(mode!=="cold"){
      for(let i=0;i<=roots.length;i++) await pass(signal);
      expect(reset).not.toHaveBeenCalled();
      vi.advanceTimersByTime(120001);
      if(mode==="linked") await pass(signal);
    }
    await expect(pass(signal)).rejects.toBe(failure);
    expect(reset.mock.calls).toEqual(mode==="pending" || mode==="shared"
      ?[["root_checkpoint_reset",mode==="pending"]]:[]);
  } finally {vi.useRealTimers();}
});

it("446: invalidates stale root aliases on version conflict and rebuilds without the cursor",async()=>{
  vi.useFakeTimers();
  try{
    const reset=vi.fn();
    let phase=0;
    const cursors:unknown[]=[];
    const link=(id:string)=>({id,name:id,parent:"p",folder:true,version:phase && id==="second"?"v2":"v1"});
    const pass=connectionQueue([{...a,reconcileLinks:true,discoverLinks:true}],()=>true,async(t,cursor)=>{
      if(t.drive==="B") return {changes:[{id:"x",name:"file",parent:"p",folder:false,version:"v"}],checkpoint:"child"};
      cursors.push(cursor);
      return {changes:cursor?[]:[link("first"),link("second")],checkpoint:"root"};
    },undefined,async()=>({value:(["first","second"]).map(id=>({
      id,name:id,eTag:link(id).version,parentReference:{driveId:"A",id:"p"},
      remoteItem:{id:"p",parentReference:{driveId:"B"},folder:{}}
    }))}),undefined,undefined,undefined,reset);
    const signal=new AbortController().signal;
    const hits=async()=> (await pass.candidates(a,{current:()=>true,allowed:()=>true,requireComplete:true,
      preflight:async()=>true,revalidate:async()=>true},()=>true,10)).files;
    for(let i=0;i<5;i++) await pass(signal);
    expect(await hits()).toHaveLength(2);
    phase=1;
    vi.advanceTimersByTime(120001);
    // Trigger reconciliation while a live verification is outstanding.
    // Assert outside the gate: scopedCandidates catches verifier exceptions.
    let conflict:unknown;
    const verify=vi.fn(async()=>{
      try { for(let i=0;i<5;i++) await pass(signal); }
      catch(error) { conflict=error; }
      return true;
    });
    const pending=await pass.candidates(a,{current:()=>true,allowed:()=>true,requireComplete:true,
      preflight:async()=>true,revalidate:verify},()=>true,10);
    expect(verify).toHaveBeenCalledTimes(1);
    expect(reset.mock.calls).toEqual([["root_version_reset",false]]);
    expect(conflict).toBeInstanceOf(Error);
    expect((conflict as Error).message).toContain("unresolved_root_links");
    expect(pending).toEqual({status:"unavailable",files:[]});
    expect(pass.proveMiss(a,()=>true,()=>true,()=>false)).toBeUndefined();
    expect(await hits()).toHaveLength(0);
    vi.advanceTimersByTime(30001);
    for(let i=0;i<6;i++) await pass(signal);
    expect(cursors).toEqual([undefined,"root",undefined]);
    expect(await hits()).toHaveLength(2);
  }finally{vi.useRealTimers();}
});

it("446: reopens without stale root aliases on version conflict and rebuilds without the cursor",async()=>{
  vi.useFakeTimers();
  const db=new DatabaseSync(":memory:");
  const key=randomBytes(32);
  try{
    let phase=0;
    const cursors:unknown[]=[];
    const link=(id:string)=>({id,name:id,parent:"p",folder:true,version:phase && id==="second"?"v2":"v1"});
    const open=()=>connectionQueue([{...a,reconcileLinks:true,discoverLinks:true}],()=>true,async(t,cursor)=>{
      if(t.drive==="B") return {changes:[{id:"x",name:"file",parent:"p",folder:false,version:"v"}],checkpoint:"child"};
      cursors.push(cursor);
      return {changes:cursor?[]:[link("first"),link("second")],checkpoint:"root"};
    },generationStore(db,key,{account:"a",tenant:"t",principal:"p",epoch:"e"},()=>true),async()=>({value:(["first","second"]).map(id=>({
      id,name:id,eTag:link(id).version,parentReference:{driveId:"A",id:"p"},
      remoteItem:{id:"p",parentReference:{driveId:"B"},folder:{}}
    }))}));
    let pass=open();
    const signal=new AbortController().signal;
    const hits=async()=> (await pass.candidates(a,{current:()=>true,allowed:()=>true,requireComplete:true,
      preflight:async()=>true,revalidate:async()=>true},()=>true,10)).files;
    for(let i=0;i<5;i++) await pass(signal);
    expect(await hits()).toHaveLength(2);
    phase=1;
    vi.advanceTimersByTime(120001);
    // Trigger reconciliation while a live verification is outstanding.
    // Assert outside the gate: scopedCandidates catches verifier exceptions.
    let conflict:unknown;
    const verify=vi.fn(async()=>{
      try { for(let i=0;i<5;i++) await pass(signal); }
      catch(error) { conflict=error; }
      return true;
    });
    const pending=await pass.candidates(a,{current:()=>true,allowed:()=>true,requireComplete:true,
      preflight:async()=>true,revalidate:verify},()=>true,10);
    expect(verify).toHaveBeenCalledTimes(1);
    expect(conflict).toBeInstanceOf(Error);
    expect((conflict as Error).message).toContain("unresolved_root_links");
    expect(pending).toEqual({status:"unavailable",files:[]});
    expect(pass.proveMiss(a,()=>true,()=>true,()=>false)).toBeUndefined();
    expect(await hits()).toHaveLength(0);
    pass=open();
    expect(await hits()).toHaveLength(0);
    expect(pass.proveMiss(a,()=>true,()=>true,()=>false)).toBeUndefined();
    vi.advanceTimersByTime(30001);
    for(let i=0;i<6;i++) await pass(signal);
    expect(cursors).toEqual([undefined,"root",undefined]);
    expect(await hits()).toHaveLength(2);
  }finally{db.close();vi.useRealTimers();}
});

it("446: caps idle waiters and recycles an aborted slot",async()=>{
  vi.useFakeTimers();
  try {
    let release!:()=>void;
    const hold=new Promise<void>(resolve=>{release=resolve;});
    const queue=connectionQueue([a],()=>true,async()=>{
      await hold;
      return {changes:[],checkpoint:"end"};
    });
    const active=queue(new AbortController().signal);
    expect(queue.waitForIdle(AbortSignal.abort())).toBeUndefined();
    const readers=Array.from({length:17},()=>new AbortController());
    const waits=readers.slice(0,16).map(r=>queue.waitForIdle(r.signal));
    expect(waits.every(Boolean)).toBe(true);
    expect(queue.waitForIdle(readers[16]!.signal)).toBeUndefined();
    readers[0]!.abort();
    const replacement=queue.waitForIdle(readers[16]!.signal);
    expect(replacement).toBeDefined();
    release();
    await Promise.all([active,...waits,replacement]);
    expect(vi.getTimerCount()).toBe(0);
  } finally { vi.useRealTimers(); }
});

it("projection reports a stale revision during preflight",async()=>{
  const signal=new AbortController().signal;
  const pass=connectionQueue([a,b],()=>true,async()=>({changes:[],checkpoint:"end"}));
  await pass(signal);
  const onFailure=vi.fn(),revalidate=vi.fn(async()=>true);
  const result=await pass.candidates(a,{current:()=>true,allowed:()=>true,onFailure,revalidate,
    preflight:async()=>{await pass(signal);return true;}},()=>true,1);
  expect(result).toEqual({status:"unavailable",files:[]});
  expect(onFailure.mock.calls).toEqual([["stale_revision"]]);
  expect(revalidate).not.toHaveBeenCalled();
});

it.each(["mixed","revoked","revision","over budget","second edge restored","no proof"] as const)(
  "529: pending direct edge proof: %s", async scenario=>{
    const missing={drive:"C",item:"p"};
    const links=Array.from({length:scenario==="over budget"?9:8},(_,i)=>edge("gone"+i,missing));
    const file={id:"f",parent:"p",name:"hit",folder:false,version:"v"};
    const pass=connectionQueue([a],()=>true,async t=>{
      if(t.drive==="A") return {changes:[file,edge("one",b),edge("two",b),...links],checkpoint:"a"};
      if(t.drive==="B") return {changes:[file],checkpoint:"b"};
      throw new FeedFailure(404,null);
    },undefined,async()=>{throw new FeedFailure(404,null);});
    const signal=new AbortController().signal;
    for(let i=0;i<3;i++) await pass(signal);
    let valid=true;
    const verified:string[]=[];
    const proof:string[]=[];
    const currentAfterReplay:boolean[]=[];
    const onFailure=vi.fn();
    const prepareRoutes=vi.fn(async()=>true);
    const result=await pass.candidates(a,{
      current:()=>valid,allowed:()=>true,requireComplete:true,uniquePhysical:true,onFailure,
      preflight:async()=>true,prepareRoutes,
      revalidate:async file=>{verified.push(file.path);return true;}
    },()=>true,2,scenario==="no proof"?undefined:async(target,path,active)=>{
      proof.push(target.drive+"/"+path);
      if(scenario==="revoked") valid=false;
      if(scenario==="revision") await pass(signal);
      currentAfterReplay.push(active());
      return !(scenario==="second edge restored" && path==="gone1");
    });
    if(scenario==="revoked" || scenario==="revision") expect(currentAfterReplay).toEqual([false]);
    const blocked=scenario==="over budget" || scenario==="no proof";
    expect(prepareRoutes).toHaveBeenCalledTimes(blocked?0:1);
    expect(proof).toEqual(links.slice(0,blocked?0:scenario==="mixed"?8:scenario==="second edge restored"?2:1)
      .map(row=>"C/"+row.name));
    if(scenario==="over budget" || scenario==="second edge restored")
      expect(onFailure.mock.calls).toEqual([["unknown","link_probe"]]);
    if(scenario==="mixed"){
      expect(onFailure).not.toHaveBeenCalled();
      expect(result.status).toBe("partial");
      expect(result.files.map(file=>file.driveId).sort()).toEqual(["A","B"]);
      expect(verified.sort()).toEqual(["hit","one/hit","two/hit"]);
    } else {
      expect(result).toEqual({status:"unavailable",files:[]});
      expect(verified).toEqual([]);
    }
    expect(pass.proveMiss(a,()=>true,()=>true,()=>false)).toBeUndefined();
  });

it.each([0,101])("529: %i hidden rows cannot consume the visible match budget",async count=>{
  const file={id:"visible",name:"Atlas report",folder:false,parent:"p",version:"v"};
  const hidden=Array.from({length:count},(_,i)=>({...file,id:"private"+i,name:"Atlas"+i}));
  const pass=connectionQueue([a],()=>true,async t=>{
    if(t.drive==="B") throw new FeedFailure(404,null);
    return {changes:[...hidden,file,edge("gone",b)],checkpoint:"root"};
  },undefined,async()=>{throw new FeedFailure(404,null);});
  const signal=new AbortController().signal;
  await pass(signal);
  await pass(signal);
  const match=vi.fn(()=>true),onFailure=vi.fn();
  const result=await pass.candidates(a,{
    current:()=>true,allowed:(_,row)=>!row.id.startsWith("private"),requireComplete:true,uniquePhysical:true,
    preflight:async()=>true,revalidate:async()=>true,onFailure,
  },match,1,async()=>true);
  expect(match.mock.calls).toEqual([["Atlas report"]]);
  expect(result).toEqual({status:"partial",files:[{driveId:"A",itemId:"visible",path:"Atlas report"}]});
  expect(onFailure).not.toHaveBeenCalled();
});

it("530: projection gap follows a successful probe until delayed scan publication",async()=>{
  const signal=new AbortController().signal;
  let release!:()=>void;
  const hold=new Promise<void>(resolve=>{release=resolve;});
  const children=vi.fn(async(url:string)=>{
    if(!url.includes("/children")) return {id:b.item,parentReference:{driveId:b.drive},folder:{}};
    await hold;
    return {value:[]};
  });
  const pass=connectionQueue([a],()=>true,async t=>{
    if(t.drive===b.drive) throw new FeedFailure(403,null);
    return {changes:[edge("private-link",b),{id:"f",parent:"p",name:"private-hit",folder:false,version:"v"}],checkpoint:"a"};
  },undefined,children);
  const onFailure=vi.fn(),revalidate=vi.fn(async()=>true);
  const search=()=>pass.candidates(a,{current:()=>true,allowed:()=>true,requireComplete:true,
    uniquePhysical:true,onFailure,preflight:async()=>true,revalidate},()=>true,1);
  const blocked=async(reason:string,gap:string,...progress:string[])=>{
    onFailure.mockClear();
    expect(await search()).toEqual({status:"unavailable",files:[]});
    expect(onFailure.mock.calls).toEqual([[reason,gap,...progress]]);
    expect(revalidate).not.toHaveBeenCalled();
  };
  await blocked("unknown","root_unconfirmed");
  await pass(signal);
  await blocked("incomplete_projection","link_unconfirmed","queued");
  await pass(signal);
  await blocked("incomplete_projection","link_probe");
  expect(children).not.toHaveBeenCalled();
  await pass(signal);
  const scanning=pass(signal);
  try {
    expect(children).toHaveBeenCalledTimes(2);
    await blocked("incomplete_projection","link_scan");
  } finally { release(); await scanning; }
  onFailure.mockClear();
  expect((await search()).files.map(file=>file.path)).toEqual(["private-hit"]);
  expect(onFailure).not.toHaveBeenCalled();
  expect(revalidate).toHaveBeenCalledTimes(1);
  expect(pass.proveMiss(a,()=>true,()=>true,()=>false)).toBeUndefined();
});

it("530: denied probe quarantines the link until its own retry succeeds",async()=>{
  vi.useFakeTimers();
  try {
    const signal=new AbortController().signal;
    const sibling={drive:"C",item:"p"};
    let attempts=0;
    const pass=connectionQueue([a],()=>true,async(t,cursor)=>{
      if(t===a)return {changes:[edge("denied",b),edge("healthy",sibling)],checkpoint:"root"};
      if(t===b){
        if(++attempts===1)throw new FeedFailure(403,null);
        return {changes:[],checkpoint:"recovered"};
      }
      if(!cursor)return {changes:[],next:"second"};
      return {changes:[{id:"f",parent:"p",name:"hit",folder:false,version:"v"}],checkpoint:"done"};
    },undefined,async()=>{throw new FeedFailure(403,null);});
    const onFailure=vi.fn(),revalidate=vi.fn(async()=>true);
    const search=()=>pass.candidates(a,{current:()=>true,allowed:()=>true,requireComplete:true,
      uniquePhysical:true,onFailure,preflight:async()=>true,revalidate},()=>true,1);
    for(let i=0;i<5;i++)await pass(signal); // root, denial, first page, probe, second page
    vi.advanceTimersByTime(59999);
    await pass(signal);
    expect(attempts).toBe(1);
    expect(await search()).toEqual({status:"unavailable",files:[]});
    expect(onFailure.mock.calls).toEqual([["incomplete_projection","link_failed"]]);
    expect(revalidate).not.toHaveBeenCalled();
    expect(pass.proveMiss(a,()=>true,()=>true,()=>false)).toBeUndefined();
    vi.advanceTimersByTime(1);
    await pass(signal);
    expect(attempts).toBe(2);
    expect((await search()).files.map(file=>file.path)).toEqual(["healthy/hit"]);
    expect(revalidate).toHaveBeenCalledTimes(1);
  } finally {vi.useRealTimers();}
});

it.each(["delay","throttle","auth","abort","revoked"])("530: linked probe propagates %s",async kind=>{
  const controller=new AbortController();
  let current=true;
  const status=kind==="throttle"?429:kind==="auth"?401:403;
  const pass=connectionQueue([a],()=>current,async t=>{
    if(t===a)return {changes:[edge("link",b)],checkpoint:"root"};
    throw new FeedFailure(403,null);
  },undefined,async()=>{
    if(kind==="abort")controller.abort();
    if(kind==="revoked")current=false;
    throw new FeedFailure(status,kind==="delay"?"90":null);
  });
  await pass(controller.signal);
  await pass(controller.signal);
  await expect(pass(controller.signal)).rejects.toMatchObject({status,providerDelay:kind==="delay"});
});

it("530: distinguishes queued and paging without releasing a partial projection",async()=>{
  const signal=new AbortController().signal;
  const load=vi.fn(async(t:typeof a,cursor?:string)=>{
    if(t.drive===a.drive)return {changes:[edge("private-link",b)],checkpoint:"root"};
    return cursor ? {changes:[],checkpoint:"done"} : {changes:[],next:"private-cursor"};
  });
  const pass=connectionQueue([a],()=>true,load);
  const onFailure=vi.fn(),revalidate=vi.fn(async()=>true);
  const search=()=>pass.candidates(a,{current:()=>true,allowed:()=>true,requireComplete:true,
    uniquePhysical:true,onFailure,preflight:async()=>true,revalidate},()=>true,1);
  for(let turn=0;turn<2;turn++){
    await pass(signal);
    expect(await search()).toEqual({status:"unavailable",files:[]});
    expect(pass.proveMiss(a,()=>true,()=>true,()=>false)).toBeUndefined();
    expect(load).toHaveBeenCalledTimes(turn+1);
    expect(revalidate).not.toHaveBeenCalled();
  }
  expect(onFailure.mock.calls).toEqual([
    ["incomplete_projection","link_unconfirmed","queued"],
    ["incomplete_projection","link_unconfirmed","paging"],
  ]);
  await pass(signal);
  expect(pass.proveMiss(a,()=>true,()=>true,()=>false)).toEqual(expect.any(Number));
});

it("530: distinguishes restored checkpoints from confirmed sources",async()=>{
  const db=new DatabaseSync(":memory:"),key=randomBytes(32);
  try {
    const signal=new AbortController().signal;
    const open=()=>connectionQueue([a],()=>true,async(t,cursor)=>({
      changes:!cursor && t.drive===a.drive?[edge("private-link",b)]:[],checkpoint:"done",
    }),generationStore(db,key,{account:"a",tenant:"t",principal:"p",epoch:"e"},()=>true));
    const first=open();
    await first(signal);
    await first(signal);
    const reopened=open();
    await reopened(signal);
    const onFailure=vi.fn();
    expect(await reopened.candidates(a,{current:()=>true,allowed:()=>true,requireComplete:true,
      onFailure,preflight:async()=>true,revalidate:async()=>true},()=>true,1)).toEqual({status:"unavailable",files:[]});
    expect(onFailure.mock.calls).toEqual([["incomplete_projection","link_unconfirmed","restored"]]);
    expect(reopened.proveMiss(a,()=>true,()=>true,()=>false)).toBeUndefined();
    await reopened(signal);
    expect(reopened.proveMiss(a,()=>true,()=>true,()=>false)).toEqual(expect.any(Number));
  } finally { db.close(); }
});

it("530: reports partition backoff for the first unresolved sibling, not the failed feed",async()=>{
  const signal=new AbortController().signal;
  const pass=connectionQueue([a],()=>true,async t=>{
    if(t.drive===a.drive)return {changes:[edge("failed",b),edge("waiting",{drive:"C",item:"p"})],checkpoint:"a"};
    throw new FeedFailure(429,"90");
  });
  await pass(signal);
  await expect(pass(signal)).rejects.toBeInstanceOf(FeedFailure);
  const onFailure=vi.fn();
  await pass.candidates(a,{current:()=>true,allowed:()=>true,requireComplete:true,
    onFailure,preflight:async()=>true,revalidate:async()=>true},()=>true,1);
  expect(onFailure.mock.calls).toEqual([["incomplete_projection","link_unconfirmed","backoff"]]);
});

it("449: scoped evidence survives an unrelated drive refresh but not loss of authority", async()=>{
  let release!:()=>void;
  const hold=new Promise<void>(resolve=>{release=resolve;});
  let allowed=true;
  const queue=connectionQueue([a,b],()=>true,async target=>{
    if(target.drive===b.drive) await hold;
    return {changes:[],checkpoint:"end"};
  });
  const signal=new AbortController().signal;
  const proof=()=>queue.proveMiss(a,()=>allowed,()=>true,()=>false,()=>{}, {directory:"",directOnly:false});
  await queue(signal);
  const original=proof();
  expect(original).toBeDefined();
  const active=queue(signal);
  try {
    expect(proof()).toEqual(original);
    allowed=false;
    expect(proof()).toBeUndefined();
  } finally { release(); await active; }
});

it("449: another root on the same drive still fences scoped evidence",async()=>{
  let release!:()=>void;
  const hold=new Promise<void>(resolve=>{release=resolve;});
  const queue=connectionQueue([a,{drive:a.drive,item:"other"}],()=>true,async target=>{
    if(target.item==="other") await hold;
    return {changes:[],checkpoint:"end"};
  });
  const signal=new AbortController().signal;
  const proof=()=>queue.proveMiss(a,()=>true,()=>true,()=>false,()=>{}, {directory:"",directOnly:false});
  await queue(signal);
  const original=proof();
  expect(original).toBeDefined();
  const active=queue(signal);
  try { expect(proof()).toBeUndefined(); }
  finally { release(); await active; }
  expect(proof()).toEqual(original);
});

it("449: refreshing a linked drive fences the parent scope until publication",async()=>{
  vi.useFakeTimers();
  let release!:()=>void;
  const hold=new Promise<void>(resolve=>{release=resolve;});
  let linkedReads=0;
  try {
    const queue=connectionQueue([a],()=>true,async target=>{
      if(target.drive===a.drive) return {changes:[edge("Shared",b)],checkpoint:"a"};
      if(++linkedReads===2) await hold;
      return {changes:[],checkpoint:"b"};
    });
    const signal=new AbortController().signal;
    const proof=()=>queue.proveMiss(a,()=>true,()=>true,()=>false,()=>{}, {directory:"",directOnly:false});
    await queue(signal);
    await queue(signal);
    expect(proof()).toBeDefined();
    await vi.advanceTimersByTimeAsync(120001);
    await queue(signal);
    const active=queue(signal);
    try {
      expect(linkedReads).toBe(2);
      expect(proof()).toBeUndefined();
    } finally { release(); await active; }
    expect(proof()).toBeDefined();
  } finally { vi.useRealTimers(); }
});

it.each(["complete","mixed","orphan"])("450: narrowing restores only complete authorized Delta bases (%s)",async mode=>{
  const db=new DatabaseSync(":memory:");
  try {
    const store=generationStore(db,randomBytes(32),{account:"a",tenant:"t",principal:"p",epoch:"e"},()=>true);
    const signal=new AbortController().signal;
    const linked={drive:"C",item:"p"};
    const old=connectionQueue([a,b],()=>true,async t=>({
      changes:[{id:"one",parent:"p",name:t.drive+"-marker",folder:false},
        ...(t===b ? [{id:"two",parent:"p",name:"alias",folder:true,target:linked}] : [])],
      checkpoint:t.drive+"-cursor"
    }),store,undefined,[a,b].map(root=>({root,allowed:()=>true})),"old");
    for(let i=0;i<3;i++) await old(signal);
    expect(store.read().data!.toString()).toContain("C-marker");
    const load=vi.fn(async()=>({changes:[],checkpoint:"fresh"}));
    const base=old.narrowingBase();
    const next=connectionQueue([b],()=>true,load,store,undefined,
      [{root:b,allowed:path=>mode==="complete" || (mode==="mixed" ? path!=="B-marker" : path!=="alias/C-marker")}],
      "new",base);
    const saved=store.read().data!.toString();
    expect(saved).not.toContain("A-marker");
    expect(saved.includes("B-cursor")).toBe(mode!=="mixed");
    expect(saved.includes("C-cursor")).toBe(mode==="complete");
    expect(next.proveMiss(b,()=>true,()=>true,()=>false)).toBeUndefined();
    expect(load).not.toHaveBeenCalled();
    expect(store.publish(base.version,Buffer.from("late"))).toBe(false);
    expect(()=>connectionQueue([b],()=>true,load,store,undefined,[],"other",base)).toThrow("stale_generation");
    expect(store.read().data!.toString()).toBe(saved);
    await next(signal);
    expect(load).toHaveBeenCalledWith(b,mode==="mixed"?undefined:"B-cursor",signal);
  } finally {db.close();}
});
