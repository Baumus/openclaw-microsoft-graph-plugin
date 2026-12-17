import { expect, it, vi } from "vitest";
import { dualRank } from "./onedrive-dual-rank.js";
import { filenameIndex } from "./onedrive-filename-index.js";

const signal = new AbortController().signal;
const axis = (n: number) => Array.from({length:768},(_,i)=>Number(i===n));
function setup(count=3, folder="travel") {
  const hits = filenameIndex(Array.from({length:count},(_,i)=>{
    const name = i ? `report-${i}.pdf` : "trip.pdf";
    return {name, identity:{drive:"d",item:String(i)}, parent:{drive:"d",item:"root"},
      version:"v1", modifiedAt:1, kind:"file" as const, aliases:["scope/"+folder+"/"+name]};
  }))("filename_candidates","trip.pdf","scope",{});
  const stored = new Map<number, Int8Array>();
  const cache = {current:vi.fn(()=>true),read:()=>new Map(stored),
    write:vi.fn((batch: Map<number,Int8Array>)=>{
      for(const [i,row] of batch) stored.set(i,row);
      return true;
    })};
  const embed = vi.fn(async (texts:string[])=>texts.map(t=>axis(t.startsWith("query: ") || t.endsWith("report 2") ? 0 : 1)));
  const run = ()=>dualRank("trip.pdf",hits,signal,embed,cache);
  return {run,cache,stored,embed,hits};
}

it("keeps exact first, uses immediate folder and never persists queries",async()=>{
  const {run,stored,embed}=setup();
  const result=await run();
  expect(result.available).toBe(true);
  expect(result.hits.slice(0,2).map(h=>[h.item.name,h.semantic])).toEqual([["trip.pdf",undefined],["report-2.pdf",true]]);
  expect(embed.mock.calls[0][0]).toContain("passage: travel / report 2");
  expect(stored.size).toBe(3);
  embed.mockClear();
  expect(await run()).toEqual(result);
  expect(embed.mock.calls.map(([texts])=>texts)).toEqual([["query: trip.pdf", "query: "]]);
});

it("resumes a bounded build without ranking a partial projection",async()=>{
  const {run,stored,embed}=setup(97);
  const first=await run();
  expect(first.available).toBe(false);
  expect(first.hits).toHaveLength(1);
  expect(stored.size).toBe(96);
  expect(embed.mock.calls.every(([texts])=>texts.length===16)).toBe(true);
  expect((await run()).hits.map(h=>h.item.name)).toEqual(["trip.pdf","report-2.pdf"]);
  expect(stored.size).toBe(97);
});

it.each(["document","query"])("withholds even lexical hits on revocation during %s",async phase=>{
  const {run,cache,embed}=setup();
  if (phase==="query") await run();
  cache.write.mockClear();
  embed.mockImplementationOnce(async texts=>{
    cache.current.mockReturnValue(false);
    return texts.map(()=>axis(0));
  });
  expect(await run()).toEqual({available:false,hits:[]});
  expect(cache.write).not.toHaveBeenCalled();
});

it("never commits a batch with a malformed vector",async()=>{
  const {run,cache,embed}=setup();
  embed.mockImplementationOnce(async texts=>texts.map((_,i)=>axis(i===5?-1:0)));
  expect((await run()).available).toBe(false);
  expect(cache.write).not.toHaveBeenCalled();
});

it("suppresses weak numeric mismatches but retains orthogonal exact hits",async()=>{
  const {run,embed}=setup();
  embed.mockImplementation(async texts=>texts.map(t=>{
    if (t.startsWith("query: ")) return axis(0);
    const x=t.endsWith("report 1") ? .30 : t.endsWith("report 2") ? .40 : 0;
    return [x,Math.sqrt(1-x*x),...axis(0).slice(2)];
  }));
  expect((await run()).hits.map(h=>h.item.name)).toEqual(["trip.pdf","report-2.pdf"]);
});

it("reduces long batches without exceeding twelve dispatches",async()=>{
  const {run,stored,embed}=setup(97,"a b c d ".repeat(24)+"end");
  const result=await run();
  expect(result.available).toBe(false);
  expect(embed).toHaveBeenCalledTimes(12);
  expect(stored.size).toBeLessThan(96);
  expect(stored.size).toBeGreaterThanOrEqual(48);
  for(const [texts] of embed.mock.calls){
    expect(texts.reduce((n,t)=>n+Math.min(96,t.length),0)).toBeLessThanOrEqual(768);
  }
});

it("discounts conflicting digits even when both semantic hits clear admission", async () => {
  const {hits,cache,embed}=setup();
  const candidates=hits.map(h=>({...h,score:Infinity}));
  embed.mockImplementation(async texts=>texts.map(t=>{
    if (t.startsWith("query: ")) return axis(0);
    const x=t.endsWith("report 1") ? .70 : t.endsWith("report 2") ? .80 : 0;
    return [x,Math.sqrt(1-x*x),...axis(0).slice(2)];
  }));
  const result=await dualRank("summary 1",candidates,signal,embed,cache);
  expect(result.hits.map(h=>h.item.name)).toEqual(["report-1.pdf","report-2.pdf"]);
});

it("removes prompt bias from order without admitting a weak mismatch", async () => {
  const {hits,cache,embed}=setup(4);
  embed.mockImplementation(async texts=>texts.map(t=>{
    if (t === "query: ") return axis(1);
    if (t.startsWith("query: ")) return axis(0);
    const [x,y] = t.endsWith("report 1") ? [.7,.6] :
      t.endsWith("report 2") ? [.6,0] : [.3,-.9];
    return [x,y,Math.sqrt(1-x*x-y*y),...axis(0).slice(3)];
  }));
  const result=await dualRank("summary",hits.map(h=>({...h,score:Infinity})),signal,embed,cache);
  expect(result.hits.filter(h=>h.item.name.startsWith("report")).map(h=>h.item.name))
    .toEqual(["report-2.pdf","report-1.pdf"]);
});
