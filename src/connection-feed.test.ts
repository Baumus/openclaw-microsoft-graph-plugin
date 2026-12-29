import { it, expect, vi } from "vitest";
import { stageFeed, type FeedPage } from "./connection-feed.js";

const signal = new AbortController().signal;
const item = { id:"x", parent:"old", name:"x", folder:false };
it("449: resumes across page budgets and publishes only final changes with the checkpoint", async () => {
  const commit = vi.fn(() => true);
  const base = {revision:"1",checkpoint:"start"};
  const advance = stageFeed({current:()=>true, commit, load:async (cursor): Promise<FeedPage> =>
    cursor === "start" ? {changes:[item,{...item,id:"gone"}],next:"more"} :
    {changes:[{...item,parent:"new"},{id:"gone",deleted:true}],checkpoint:"end"}},base);
  expect(await advance(signal,1)).toBe("pending");
  expect(commit).not.toHaveBeenCalled();
  expect(await advance(signal,1)).toBe("published");
  expect(commit).toHaveBeenCalledWith(base,[{...item,parent:"new"},{id:"gone",deleted:true}],"end",expect.any(Number));
  await expect(advance(signal,1)).rejects.toThrow("invalid_feed_pass");
});
it("452: rotation during an asynchronous page fences publication",async()=>{
  let current = true;
  const commit = vi.fn(()=>true);
  const advance = stageFeed({current:()=>current,commit,load:async()=> {
    current=false; return {changes:[item],checkpoint:"end"};
  }},{revision:"1"});
  await expect(advance(signal,1)).rejects.toThrow("obsolete_feed");
  expect(commit).not.toHaveBeenCalled();
});
it("450: repeated continuation fails without committing staged rows",async()=>{
  const commit = vi.fn(()=>true);
  const advance = stageFeed({current:()=>true,commit,load:async()=>({changes:[item],next:"loop"})},{revision:"1"});
  await expect(advance(signal,2)).rejects.toThrow("invalid_feed_page");
  expect(commit).not.toHaveBeenCalled();
});

it("449: terminal publication does not rejuvenate a slow first page", async () => {
  vi.useFakeTimers();
  try {
    const observed = Date.now();
    const commit = vi.fn(() => true);
    const base = {revision:"1"};
    const advance = stageFeed({current:()=>true, commit, load:async (cursor): Promise<FeedPage> =>
      cursor ? {changes:[],checkpoint:"end"} : {changes:[item],next:"more"}},base);
    expect(await advance(signal,1)).toBe("pending");
    expect(commit).not.toHaveBeenCalled();
    vi.advanceTimersByTime(300000);
    expect(await advance(signal,1)).toBe("published");
    expect(commit).toHaveBeenCalledWith(base,[item],"end",observed);
  } finally { vi.useRealTimers(); }
});
