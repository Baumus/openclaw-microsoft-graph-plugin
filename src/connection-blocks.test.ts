import {DatabaseSync} from "node:sqlite";
import {randomBytes} from "node:crypto";
import {it,expect} from "vitest";
import {connectionQueue,FeedFailure} from "./connection-queue.js";
import {generationStore} from "./connection-store.js";

it("publishes blocks atomically, fences stale writers and purges retired blocks",()=>{
  const db=new DatabaseSync(":memory:");
  try {
    const key=randomBytes(32);
    const open=()=>generationStore(db,key,{account:"a",tenant:"t",principal:"p",epoch:"e"},()=>true);
    const s=open(), data=Buffer.from("checkpoint");
    const page=Buffer.from("synthetic-entry");
    expect(s.publish(0,data,[page,page])).toBe(true);
    function* broken(){yield Buffer.from("replacement");throw Error("interrupted");}
    expect(()=>s.publish(1,Buffer.from("next"),broken())).toThrow("interrupted");
    const reader=open();
    expect(reader.read().data).toEqual(data);
    expect([...reader.blocks(1,2)]).toEqual([page,page]);
    expect(s.publish(0,data,broken())).toBe(false);
    expect(()=>s.publish(1,data,[Buffer.alloc(524289)])).toThrow("block_limit");
    db.exec("DELETE FROM connection_blocks WHERE slot=1");
    expect(()=>[...reader.blocks(1,2)]).toThrow("missing_block");
    s.retire();
    expect(db.prepare("SELECT count(*) AS n FROM connection_blocks").get()?.n).toBe(0);
    expect(()=>[...reader.blocks(1,2)]).toThrow();
  } finally {db.close();}
});

it("resumes a >32 MiB retained base and rejects aggregate overflow across deltas",async()=>{
  const db=new DatabaseSync(":memory:");
  try {
    const key=randomBytes(32);
    const open=()=>generationStore(db,key,{account:"a",tenant:"t",principal:"p",epoch:"e"},()=>true);
    const root={drive:"d",item:"root"};
    const signal=new AbortController().signal;
    const queue=()=>connectionQueue([root],()=>true,async(_,cursor)=>{
      const n=Number(cursor??0);
      return {changes:Array.from({length:400},(_,i)=>({id:n+"-"+i,parent:"root",folder:false,name:"x".repeat(90000)})),checkpoint:String(n+1)};
    },open(),undefined,[{root,allowed:()=>true}],"auth");
    await queue()(signal);
    const legacy=JSON.parse(open().read().data!.toString());
    expect(legacy).toMatchObject({format:1,authority:"auth",feeds:[]});
    expect(legacy.blocks).toBeGreaterThan(0);
    expect(legacy.blockFeeds[0][1]).toBe("1");
    await queue()(signal);
    await expect(queue()(signal)).rejects.toThrow("partition_limit");
    let resumed:string|undefined;
    await connectionQueue([root],()=>true,async(_,cursor)=>{
      resumed=cursor;
      return {changes:[],checkpoint:"done"};
    },open(),undefined,[{root,allowed:()=>true}],"auth")(signal);
    expect(resumed).toBe("2");
  } finally {db.close();}
},30000);

it("preserves nested dormant cursors across a second restart without scheduling them early",async()=>{
  const db=new DatabaseSync(":memory:");
  try {
    const key=randomBytes(32);
    const calls:string[]=[];
    const root={drive:"A",item:"root"};
    const run=()=>connectionQueue([root],()=>true,async({drive},cursor)=>{
      calls.push(drive+":"+String(cursor));
      const target={drive:drive==="A"?"B":"C",item:"root"};
      return {changes:cursor || drive==="C"?[]:[{id:"edge",name:"link",parent:"root",folder:true,target}],checkpoint:drive};
    },generationStore(db,key,{account:"a",tenant:"t",principal:"p",epoch:"e"},()=>true));
    const signal=new AbortController().signal;
    for(const n of [3,1,3]){
      const pass=run();
      for(let i=0;i<n;i++)await pass(signal);
    }
    expect(calls).toEqual(["A:undefined","B:undefined","C:undefined","A:A","A:A","B:B","C:C"]);
  }finally{db.close();}
});


it("450: HTTP 410 on one root preserves an independent dormant checkpoint after restart",async()=>{
  const db=new DatabaseSync(":memory:");
  try {
    const key=randomBytes(32);
    const roots=["A","B"].map(drive=>({drive,item:"root"}));
    const signal=new AbortController().signal;
    const calls:string[]=[];
    const open=()=>connectionQueue(roots,()=>true,async({drive},cursor)=>{
      calls.push(drive+":"+String(cursor));
      if(drive==="A" && cursor) throw new FeedFailure(410,null);
      const target={drive:"C",item:"root"};
      return {changes:drive==="B"&&!cursor?[{id:"edge",name:"link",parent:"root",folder:true,target}]:[],checkpoint:drive};
    },generationStore(db,key,{account:"a",tenant:"t",principal:"p",epoch:"e"},()=>true));
    const seed=open();
    for(let i=0;i<3;i++) await seed(signal);
    calls.length=0;
    const resumed=open();
    await expect(resumed(signal)).rejects.toMatchObject({status:410});
    expect(calls).toEqual(["A:A"]);
    const restarted=open();
    for(let i=0;i<3;i++) await restarted(signal);
    expect(calls).toEqual(["A:A","A:undefined","B:B","C:C"]);
  } finally {db.close();}
});

it.each([410,403])("450: rebuild through linked hit, dated miss and revocation after %i",async status=>{
  const db=new DatabaseSync(":memory:");
  try {
    const key=randomBytes(32),signal=new AbortController().signal;
    const [a,b]=[{drive:"A",item:"root"},{drive:"B",item:"root"}] as const;
    const calls:string[]=[];
    const open=()=>connectionQueue([a,b],()=>true,async({drive},cursor)=>{
      calls.push(drive+":"+String(cursor));
      if(drive==="A" && cursor) throw new FeedFailure(status,null);
      if(cursor) return {changes:[],checkpoint:drive};
      if(drive==="C" || drive==="D") return {changes:[{id:"f",parent:"root",name:"hit.txt",folder:false}],checkpoint:drive};
      return {changes:[{id:"edge",name:"link",parent:"root",folder:true,
        target:{drive:drive==="B"?"C":"D",item:"root"}}],checkpoint:drive};
    },generationStore(db,key,{account:"a",tenant:"t",principal:"p",epoch:"e"},()=>true));
    const seed=open();
    for(let i=0;i<4;i++) await seed(signal);
    calls.length=0;
    const pass=open();
    await expect(pass(signal)).rejects.toMatchObject({status});
    let valid=true;
    const hits=()=>pass.candidates(b,{current:()=>valid,preflight:async()=>true,
      allowed:()=>true,uniquePhysical:true,requireComplete:true,
      revalidate:async f=>f.driveId==="C" && f.itemId==="f" && f.path==="link/hit.txt"},
      path=>path.endsWith("hit.txt"),10);
    const miss=()=>pass.proveMiss(b,()=>valid,()=>true,p=>p.endsWith("absent.txt"),undefined,{directory:"link",directOnly:false});
    expect((await hits()).files).toEqual([]);
    expect(miss()).toBeUndefined();
    const before=Date.now();
    await pass(signal);
    expect((await hits()).files).toEqual([]);
    expect(miss()).toBeUndefined();
    await pass(signal);
    expect(calls).toEqual(["A:A","B:B",status===410?"C:C":"C:undefined"]);
    expect((await hits()).files).toEqual([{driveId:"C",itemId:"f",path:"link/hit.txt"}]);
    expect(miss()).toBeGreaterThanOrEqual(before);
    expect(pass.proveMiss(b,()=>true,()=>true,p=>p.endsWith("hit.txt"))).toBeUndefined();
    valid=false;
    expect((await hits()).files).toEqual([]);
    expect(miss()).toBeUndefined();
  } finally {db.close();}
});

it("charges concurrent partial children scans alongside the delta base",async()=>{
  const signal=new AbortController().signal;
  const roots=["A","B","C","D"].map(drive=>({drive,item:"root"}));
  const pad="x".repeat(25*1024*1024);
  const pass=connectionQueue(roots,()=>true,async({drive})=>{
    if(drive!=="A")throw new FeedFailure(501,null);
    return {changes:[{id:"base",name:pad,parent:"root",folder:false}],checkpoint:"a"};
  },undefined,async url=>({value:[],padding:pad,"@odata.nextLink":url.split("?")[0]+"?page=2"}));
  for(let i=0;i<6;i++)await pass(signal);
  await expect(pass(signal)).rejects.toThrow("partition_limit");
},30000);
