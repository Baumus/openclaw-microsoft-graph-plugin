import {expect,it,vi} from "vitest";
import {retainedRows, type RetentionView} from "./connection-retention.js";
function retainableFeeds(views:RetentionView[],source:(target:typeof a)=>import("./connection-feed.js").FeedItem[]) {
  const feeds=new Map<string,import("./connection-feed.js").FeedItem[]>();
  const accepted=retainedRows(views,t=>{
    const rows=source(t);
    feeds.set(JSON.stringify([t.drive,t.item]),rows);
    return rows;
  });
  return new Set([...feeds].filter(([,rows])=>rows.every(row=>accepted.has(row))).map(([id])=>id));
}
const a={drive:"a",item:"root"}, b={drive:"b",item:"linked"};
const file=(id:string,parent="root")=>({id,name:id,parent,folder:false});
const link={...file("alias"),folder:true,target:b};
const source=(t:typeof a)=>t.drive==="a"?[file("one"),file("two"),link]:[file("three","linked")];
it("unions complete routes, not grants on individual path segments",()=>{
  const first={root:a,allowed:(p:string)=>p==="one"||p==="alias"};
  const second={root:a,allowed:(p:string)=>p==="two"||p==="alias/three"};
  expect([...retainableFeeds([first,second],source)]).toEqual([JSON.stringify(["a","root"])]);
  expect(retainableFeeds([first,second,{root:a,allowed:()=>true}],source).size).toBe(2);
  expect(retainableFeeds([first],source).size).toBe(0);
});
it("never restores a checkpoint over omitted siblings or orphan rows",()=>{
  const view={root:a,allowed:(p:string)=>p!=="private"};
  for(const row of [file("private"),file("orphan","gone")]){
    expect(retainableFeeds([view],()=>[file("one"),row]).size).toBe(0);
  }
  expect(retainableFeeds([],source).size).toBe(0);
});

import {connectionQueue,FeedFailure} from "./connection-queue.js";
import {generationStore} from "./connection-store.js";
import {DatabaseSync} from "node:sqlite";
it("omits a mixed feed and its cursor from actual persisted state",async()=>{
  const db=new DatabaseSync(":memory:");
  try {
    const store=generationStore(db,Buffer.alloc(32,1),{account:"a",tenant:"t",principal:"p",epoch:"e"},()=>true);
    const run=connectionQueue([a],()=>true,async()=>({
      changes:[file("one"),file("private")],checkpoint:"secret-cursor"
    }),store,undefined,[{root:a,allowed:path=>path==="one"}]);
    await run(new AbortController().signal);
    expect(JSON.parse(store.read()!.data!.toString()).feeds).toEqual([]);
    store.close();
  } finally {db.close();}
});

import {retentionViews} from "./connection-retention.js";
it("keeps a root only while at least one configured reader remains",()=>{
  const grant={permissions:{read:true}};
  const root={label:"docs",path:"/",drive_id:"a",item_id:"root",include_descendants:true,
    permissions:{read:true,write:false,delete:false},agents:{one:grant,two:grant}};
  expect(retainableFeeds(retentionViews([root]),source).size).toBe(2);
  expect(retainableFeeds(retentionViews([{...root,agents:{two:grant}}]),source).size).toBe(2);
  expect(retainableFeeds(retentionViews([{...root,agents:{}}]),source).size).toBe(0);
  expect(retainableFeeds(retentionViews([{...root,shortcut_bindings:[]}]),source).size).toBe(0);
});

it("drops excess rows in memory and invalidates incomplete Delta bases",async()=>{
  const run=connectionQueue([a],()=>true,async()=>({
    changes:[file("one"),file("private")],checkpoint:"end"
  }),undefined,undefined,[{root:a,allowed:path=>path==="one"}]);
  await run(new AbortController().signal);
  const result=await run.candidates(a,{current:()=>true,preflight:async()=>true,
    allowed:()=>true,revalidate:async()=>true},()=>true,10);
  expect(result.files.map(f=>f.path)).toEqual(["one"]);
  expect(run.proveMiss(a,()=>true,()=>true,()=>false)).toBeUndefined();
});

it("purges revoked data on restart before a failing provider can refresh",async()=>{
  const db=new DatabaseSync(":memory:");
  try {
    const store=generationStore(db,Buffer.alloc(32,1),{account:"a",tenant:"t",principal:"p",epoch:"e"},()=>true);
    const signal=new AbortController().signal;
    await connectionQueue([a],()=>true,async()=>({changes:[file("private")],checkpoint:"old"}),
      store,undefined,[{root:a,allowed:()=>true}],"before")(signal);
    const feeds=()=>JSON.parse(store.read()!.data!.toString()).feeds;
    expect(feeds()).toHaveLength(1);
    const cursors:unknown[]=[];
    const restarted=connectionQueue([a],()=>true,async(_,cursor)=>{
      cursors.push(cursor);
      throw Error("offline");
    },store,undefined,[],"after");
    expect(feeds()).toEqual([]);
    await expect(restarted(signal)).rejects.toThrow("offline");
    expect(cursors).toEqual([undefined]);
    expect(feeds()).toEqual([]);
    store.close();
  } finally {db.close();}
});

it("retains a large feed across overlapping views",()=>{
  const rows=Array.from({length:60000},(_,i)=>file(String(i)));
  const views=[{root:a,allowed:()=>true},{root:a,allowed:()=>true}];
  expect(retainedRows(views,()=>rows).size).toBe(rows.length);
});

it.each(["move","grant"])("449: rebuilds filtered base after restart and %s",async change=>{
  const db=new DatabaseSync(":memory:");
  try {
    const store=generationStore(db,Buffer.alloc(32,1),{account:"a",tenant:"t",principal:"p",epoch:"e"},()=>true);
    const signal=new AbortController().signal;
    const folder={...file("restricted"),folder:true};
    const child=file("unchanged",folder.id);
    const permitted={...file("left"),folder:true};
    const rows=[permitted,file("right"),file("shared"),folder,child];
    const left={root:a,allowed:(p:string)=>p==="shared"||p==="left"||p.startsWith("left/")};
    const right={root:a,allowed:(p:string)=>p==="shared"||p==="right"};
    const run=connectionQueue([a],()=>true,async()=>({changes:rows,checkpoint:"filtered-token"}),
      store,undefined,[left,right],"original");
    const paths=async(queue:typeof run)=>(await queue.candidates(a,{current:()=>true,preflight:async()=>true,
      allowed:()=>true,revalidate:async()=>true},()=>true,10)).files.map(f=>f.path).sort();
    await run(signal);
    expect(await paths(run)).toEqual(["right","shared"]);
    const stored=()=>store.read()!.data!.toString();
    expect(stored()).not.toMatch(/restricted|unchanged|filtered-token/);
    expect(run.proveMiss(a,()=>true,()=>true,()=>false)).toBeUndefined();

    const moved=change==="move";
    const updated=moved?{...folder,parent:permitted.id}:folder;
    const views=moved?[left,right]:[left,right,{root:a,allowed:(p:string)=>p==="restricted"||p.startsWith("restricted/")}];
    const cursors:unknown[]=[];
    const restarted=connectionQueue([a],()=>true,async(_,cursor)=>{
      cursors.push(cursor);
      return {changes:cursor?[updated]:rows.map(row=>row===folder?updated:row),checkpoint:"complete-token"};
    },store,undefined,views,moved?"original":"expanded");
    await restarted(signal);
    expect(cursors).toEqual([undefined]);
    expect(await paths(restarted)).toEqual([moved?"left/restricted/unchanged":"restricted/unchanged","right","shared"]);
    expect(stored()).toContain("unchanged");
    expect(stored()).toContain("complete-token");
    store.close();
  } finally {db.close();}
});

it("449: retains nested aliases only along a single reader's complete route",async()=>{
  const db=new DatabaseSync(":memory:");
  try {
    const store=generationStore(db,Buffer.alloc(32,1),{account:"a",tenant:"t",principal:"p",epoch:"e"},()=>true);
    const c={drive:"c",item:"nested"};
    const inner={...file("inner",b.item),folder:true,target:c};
    const reader=(leaf:string)=>({root:a,allowed:(p:string)=>["alias","alias/inner",
      "alias/inner/shared","alias/inner/"+leaf].includes(p)});
    const run=connectionQueue([a],()=>true,async target=>({
      changes:target.drive==="a"?[link]:target.drive==="b"?[inner]:
        ["one","two","shared","private"].map(id=>file(id,c.item)),checkpoint:"token-"+target.drive
    }),store,undefined,[reader("one"),reader("two"),{root:a,allowed:p=>p==="alias/inner/private"}]);
    const signal=new AbortController().signal;
    for(let i=0;i<3;i++)await run(signal);
    const result=await run.candidates(a,{current:()=>true,preflight:async()=>true,
      allowed:()=>true,revalidate:async()=>true},()=>true,10);
    expect(result.files.map(f=>f.path).sort()).toEqual(["alias/inner/one","alias/inner/shared","alias/inner/two"]);
    const stored=store.read()!.data!.toString();
    expect(stored).not.toMatch(/private|token-c/);
    expect(stored).toContain("token-b");
    store.close();
  } finally {db.close();}
});

it("449: drops a revoked reader's rows and checkpoint before a denied refresh",async()=>{
  const db=new DatabaseSync(":memory:");
  try {
    const store=generationStore(db,Buffer.alloc(32,1),{account:"a",tenant:"t",principal:"p",epoch:"e"},()=>true);
    const signal=new AbortController().signal;
    const remaining={root:a,allowed:(path:string)=>path==="shared"};
    const revoked={root:a,allowed:(path:string)=>path==="withdrawn"};
    const stored=()=>store.read()!.data!.toString();
    await connectionQueue([a],()=>true,async()=>({
      changes:[file("shared"),file("withdrawn")],checkpoint:"prior-token"
    }),store,undefined,[remaining,revoked],"both")(signal);
    expect(stored()).toContain("withdrawn");
    expect(stored()).toContain("prior-token");
    const denied=new FeedFailure(403,null);
    const cursors:unknown[]=[];
    const restarted=connectionQueue([a],()=>true,async(_,cursor)=>{
      cursors.push(cursor);
      throw denied;
    },store,undefined,[remaining],"narrowed");
    expect(stored()).not.toMatch(/withdrawn|prior-token/);
    await expect(restarted(signal)).rejects.toBe(denied);
    expect(cursors).toEqual([undefined]);
    expect(stored()).not.toMatch(/withdrawn|prior-token|shared/);
    expect(restarted.proveMiss(a,()=>true,()=>true,()=>false)).toBeUndefined();
    const result=await restarted.candidates(a,{current:()=>true,preflight:async()=>true,
      allowed:()=>true,revalidate:async()=>true},()=>true,10);
    expect(result.files).toEqual([]);
    store.close();
  } finally {db.close();}
});

it("450: removes the last reader of a row during Retry-After without restarting Graph early",async()=>{
  const db=new DatabaseSync(":memory:");
  vi.useFakeTimers();
  try {
    const store=generationStore(db,Buffer.alloc(32,1),{account:"a",tenant:"t",principal:"p",epoch:"e"},()=>true);
    const signal=new AbortController().signal;
    const remaining={root:a,allowed:(path:string)=>path==="shared"};
    const revoked={root:a,allowed:(path:string)=>path==="withdrawn"};
    const initial=connectionQueue([a],()=>true,async(_,cursor)=>{
      if(cursor) throw new FeedFailure(429,"600");
      return {changes:[file("shared"),file("withdrawn")],checkpoint:"prior-token"};
    },store,undefined,[remaining,revoked],"both");
    await initial(signal);
    vi.advanceTimersByTime(120000);
    await expect(initial(signal)).rejects.toBeInstanceOf(FeedFailure);
    expect(store.read()!.data!.toString()).toContain("withdrawn");
    const cursors:unknown[]=[];
    const restarted=connectionQueue([a],()=>true,async(_,cursor)=>{
      cursors.push(cursor);
      return {changes:[file("shared")],checkpoint:"fresh"};
    },store,undefined,[remaining],"narrowed");
    expect(store.read()!.data!.toString()).not.toMatch(/withdrawn|prior-token/);
    vi.advanceTimersByTime(599999);
    await restarted(signal);
    expect(cursors).toEqual([]);
    expect(restarted.proveMiss(a,()=>true,()=>true,()=>false)).toBeUndefined();
    vi.advanceTimersByTime(1);
    await restarted(signal);
    expect(cursors).toEqual([undefined]);
    expect(store.read()!.data!.toString()).toContain("shared");
    store.close();
  } finally {vi.useRealTimers();db.close();}
});

it("450: fences an outstanding page after the last reader of a row is removed",async()=>{
  const db=new DatabaseSync(":memory:");
  try {
    const store=generationStore(db,Buffer.alloc(32,1),{account:"a",tenant:"t",principal:"p",epoch:"e"},()=>true);
    const signal=new AbortController().signal;
    const remaining={root:a,allowed:(path:string)=>path==="shared"};
    const revoked={root:a,allowed:(path:string)=>path==="withdrawn"};
    let current=true;
    let release!:()=>void;
    let entered=false;
    const pending=new Promise<void>(resolve=>{release=resolve;});
    const old=connectionQueue([a],()=>current,async()=>{
      entered=true;
      await pending;
      return {changes:[file("withdrawn")],checkpoint:"late-token"};
    },store,undefined,[remaining,revoked],"both");
    const page=old(signal);
    expect(entered).toBe(true);
    current=false;
    const fresh=connectionQueue([a],()=>true,async()=>({
      changes:[file("shared")],checkpoint:"fresh-token"
    }),store,undefined,[remaining],"narrowed");
    await fresh(signal);
    const before=store.read()!.data!.toString();
    expect(before).toContain("fresh-token");
    release();
    await expect(page).rejects.toThrow("obsolete_feed");
    expect(store.read()!.data!.toString()).toEqual(before);
    store.close();
  } finally {db.close();}
});
