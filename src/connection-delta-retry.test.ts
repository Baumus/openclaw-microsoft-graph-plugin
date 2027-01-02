import {afterEach, expect, it, vi} from "vitest";
import {connectionQueue, FeedFailure} from "./connection-queue.js";
import {stageFeed, type FeedPage} from "./connection-feed.js";

const root={drive:"A",item:"a"};
const signal=()=>new AbortController().signal;
afterEach(()=>{vi.useRealTimers();});

it.each(["abort","abort-later","revoke","stop","410","403","invalid","503","lookalike"])(
  "450: discard staged cursor on %s", async kind=>{
    vi.useFakeTimers();
    const controller=new AbortController();
    const cursors:(string|undefined)[]=[];
    let current=true;
    const pass=connectionQueue([root],()=>current,async (_,cursor):Promise<FeedPage>=>{
      cursors.push(cursor);
      if(cursors.length===1) return {changes:[],next:"resume"};
      if(cursors.length===2) {
        if(kind==="abort") controller.abort();
        if(kind==="revoke") current=false;
        if(kind==="lookalike") throw Object.assign(Error("fake"),{status:429});
        throw new FeedFailure(429,"37");
      }
      if(cursor) {
        if(kind==="invalid") return {changes:[],next:cursor};
        throw new FeedFailure(Number(kind),null);
      }
      return {changes:[],checkpoint:"fresh"};
    });
    await pass(signal());
    await expect(pass(controller.signal)).rejects.toThrow();
    if(kind==="abort-later") controller.abort();
    if(kind==="stop") {
      current=false;
      await expect(pass(signal())).rejects.toThrow("obsolete_partition");
    }
    current=true;
    vi.advanceTimersByTime(37000);
    if(["410","403","503","invalid"].includes(kind)) {
      await expect(pass(signal())).rejects.toThrow(kind==="invalid"?"invalid_feed_page":"feed_unavailable");
      vi.advanceTimersByTime(30000);
    }
    await pass(signal());
    expect(cursors.at(-1)).toBeUndefined();
    expect(cursors).toHaveLength(["410","403","503","invalid"].includes(kind)?4:3);
  });

it("450: a new binding gets only the backoff, never the paused cursor or rows",async()=>{
  vi.useFakeTimers();
  let deadline=0;
  const publish=vi.fn(()=>true);
  const store={read:()=>undefined,retryAt:()=>deadline,defer:(at:number)=>{deadline=at;},publish} as unknown as Parameters<typeof connectionQueue>[3];
  const old=connectionQueue([root],()=>true,async (_,cursor)=>{
    if(cursor) throw new FeedFailure(429,"45");
    return {changes:[{id:"old",name:"old",folder:false,parent:"a"}],next:"old-link"};
  },store);
  await old(signal());
  await expect(old(signal())).rejects.toThrow("feed_unavailable");
  expect(publish).not.toHaveBeenCalled();
  const load=vi.fn(async ():Promise<FeedPage>=>({changes:[],checkpoint:"fresh"}));
  const rebound=connectionQueue([root],()=>true,load,store);
  vi.advanceTimersByTime(44999);
  await rebound(signal());
  expect(load).not.toHaveBeenCalled();
  vi.advanceTimersByTime(1);
  await rebound(signal());
  expect(load).toHaveBeenCalledWith(root,undefined,expect.any(AbortSignal));
});

it.each(["initial","supplement"])("450: HTTP 429 at %s closes the pass",async phase=>{
  const commit=vi.fn(()=>true);
  const fail=()=>{throw new FeedFailure(429,"60");};
  const advance=stageFeed({current:()=>true,commit,supplement:()=>fail,
    load:async (cursor):Promise<FeedPage>=>{
      if(phase==="initial") return fail();
      return cursor ? {changes:[],checkpoint:"end"} : {changes:[],next:"second"};
    }},{revision:"0"});
  await expect(advance(signal(),3)).rejects.toBeInstanceOf(FeedFailure);
  await expect(advance(signal(),1)).rejects.toThrow("invalid_feed_pass");
  expect(commit).not.toHaveBeenCalled();
});

it("450: paused delta still consumes the shared staging budget",async()=>{
  vi.useFakeTimers();
  const original=Buffer.byteLength;
  const bytes=vi.spyOn(Buffer,"byteLength").mockImplementation((value,encoding)=>
    typeof value==="string" && value.includes("large-page") ? 50*1024*1024 : original(value,encoding));
  try {
    const pass=connectionQueue([root,{drive:"B",item:"b"}],()=>true,async (target,cursor):Promise<FeedPage>=>{
      if(!cursor) return {changes:[],next:target.drive==="A" ? "large-page-A" : "small"};
      if(target.drive==="A") throw new FeedFailure(429,"37");
      return {changes:[],next:"large-page-B"};
    });
    await pass(signal());
    await pass(signal());
    await expect(pass(signal())).rejects.toThrow("feed_unavailable");
    vi.advanceTimersByTime(37000);
    await expect(pass(signal())).rejects.toThrow("partition_limit");
  } finally { bytes.mockRestore(); }
});
