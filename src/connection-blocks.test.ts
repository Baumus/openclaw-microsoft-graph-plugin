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
