import {afterEach,expect,it,vi} from "vitest";
import {connectionQueue} from "./connection-queue.js";
import {logInconclusive} from "./connection-diagnostic.js";
import {FeedFailure,stageFeed,type FeedPage} from "./connection-feed.js";

afterEach(()=>vi.useRealTimers());

const root={drive:"private-root",item:"p"},link={drive:"private-link",item:"p"};
const phase="projection",reason="incomplete_projection",gap="link_unconfirmed";
const base={event:"microsoft_graph_search_inconclusive",phase,reason,gap,progress:"paging"};

it("450: one advancing linked pass vs repeated fresh starts without throttling",async()=>{
  vi.useFakeTimers();
  const signal=new AbortController().signal;
  const load=vi.fn(async(target:typeof root,cursor?:string):Promise<FeedPage>=>{
    if(target.drive===root.drive && cursor) throw new FeedFailure(410,null);
    if(target.drive===root.drive) return {changes:[{id:"edge",name:"private-name",folder:true,
      parent:"p",target:link}],checkpoint:"private-root-checkpoint"};
    return {changes:[],next:String(Number(cursor??0)+1)};
  });
  async function start(){
    const queue=connectionQueue([root],()=>true,load);
    await queue(signal);
    return queue;
  }
  async function sample(queue:Awaited<ReturnType<typeof start>>,allowed=true){
    const lines:string[]=[];
    const before=load.mock.calls.length;
    const result=await queue.candidates(root,{current:()=>true,allowed:()=>allowed,requireComplete:true,
      preflight:async()=>true,revalidate:async()=>true,
      onFailure:(r,g,p)=>logInconclusive(line=>lines.push(line),phase,r,g,p)},()=>true,1);
    expect(load).toHaveBeenCalledTimes(before);
    expect(JSON.stringify(result)).not.toMatch(/private|paging|pass_/);
    if(!allowed){
      expect(lines.join("")).not.toMatch(/paging|pass_/);
      return;
    }
    expect(result).toEqual({status:"unavailable",files:[]});
    expect(queue.proveMiss(root,()=>true,()=>true,()=>false)).toBeUndefined();
    expect(lines).toHaveLength(1);
    return JSON.parse(lines[0]);
  }
  const queue=await start();
  for(let i=0;i<10;i++) await queue(signal);
  expect(await sample(queue)).toEqual({...base,pass_pages:"several",pass_age:"recent"});
  vi.advanceTimersByTime(60_000);
  for(let i=10;i<100;i++) await queue(signal);
  expect(await sample(queue)).toEqual({...base,pass_pages:"many",pass_age:"extended"});
  vi.advanceTimersByTime(240_000);
  expect(await sample(queue)).toEqual({...base,pass_pages:"many",pass_age:"long"});
  await sample(queue,false);
  for(let restart=0;restart<2;restart++){
    vi.advanceTimersByTime(120_001);
    await expect(queue(signal)).rejects.toMatchObject({status:410});
    vi.advanceTimersByTime(120_001);
    await queue(signal); // re-establish root and rediscover link
    await queue(signal);
    expect(load.mock.calls.at(-1)?.[0]).toEqual(link);
    expect(load.mock.calls.at(-1)?.[1]).toBeUndefined();
    expect(await sample(queue)).toEqual(base);
    vi.advanceTimersByTime(60_000);
    expect(await sample(queue)).toEqual({...base,pass_pages:"few",pass_age:"extended"});
  }
});

it("450: repeated 429s do not cross a page band until the retry is accepted",async()=>{
  vi.useFakeTimers();
  const signal=new AbortController().signal;
  let retries=0;
  const pass=stageFeed({current:()=>true,commit:()=>true,load:async cursor=>{
    if(cursor==="9" && retries++<2) throw new FeedFailure(429,"37");
    return {changes:[],next:String(Number(cursor??0)+1)};
  }},{revision:"0"});
  expect(await pass(signal,9)).toBe("pending");
  vi.advanceTimersByTime(60_000);
  for(let i=0;i<2;i++){
    expect(await pass(signal,1)).toMatchObject({throttled:{status:429}});
    expect(pass.paging?.(Date.now())).toEqual({pages:"few",age:"extended"});
    vi.advanceTimersByTime(37_000);
  }
  expect(await pass(signal,1)).toBe("pending");
  expect(retries).toBe(3);
  expect(pass.paging?.(Date.now())).toEqual({pages:"several",age:"extended"});
});

it("450: only closed bands reach the terminal host log for the eligible gap",()=>{
  const info=vi.fn();
  const sample={pages:"many",age:"long",cursor:"private"} as const;
  logInconclusive(info,phase,reason,gap,sample);
  logInconclusive(info,phase,reason,gap,{pages:"private",age:"long"} as never);
  logInconclusive(info,phase,reason,"link_failed",sample);
  logInconclusive(info,"prepare",reason,gap,sample);
  logInconclusive(info,phase,"stale_revision",gap,sample);
  const {event}=base;
  expect(info.mock.calls.map(([line])=>JSON.parse(line))).toEqual([
    {...base,pass_pages:"many",pass_age:"long"},{event,phase,reason,gap},
    {event,phase,reason,gap:"link_failed"},{event,phase:"prepare",gap},{event,phase,reason:"stale_revision",gap},
  ]);
});
