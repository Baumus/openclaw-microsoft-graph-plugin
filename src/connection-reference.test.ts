import assert from "node:assert/strict";
import {connectionCatalogOracle,referenceFiles} from "./fixtures/connection-catalog-oracle.js";
import {connectionQueue} from "./connection-queue.js";
import {decodePage,feedUrl} from "./connection-page.js";

async function compare(count:number) {
  let {root,pages}=connectionCatalogOracle(count,"initial",true);
  let now=1000000; vi.spyOn(Date,"now").mockImplementation(()=>now);
  const anchor={drive:root.driveId,item:root.itemId};
  let requests=0;
  const pagesThisCycle=new Set<string>();
  const started=new Set<string>(),finished=new Set<string>();
  let rootPages=0;
  const queue=connectionQueue([anchor],()=>true,async(t,cursor)=>{
    requests++;
    const feed=JSON.stringify([t.drive,t.item]);
    assert.ok(!finished.has(feed),"second sync after terminal page");
    started.add(feed);
    const key=JSON.stringify([t.drive,t.item,cursor]);
    assert.ok(!pagesThisCycle.has(key),"duplicate physical feed page in one cycle");
    pagesThisCycle.add(key);
    if(t.drive===anchor.drive && t.item===anchor.item) rootPages++;
    const rows:unknown[]=[];
    for(const [url,page] of pages) if(url.includes("/drives/"+t.drive+"/")) rows.push(...page.value);
    const start=cursor?Number(new URL(cursor).searchParams.get("offset")):0;
    if(count>=2 && t.drive===root.driveId && !rows.some((row:any)=>row.id==="link-"+(count-1))) rows.push({id:"link-"+(count-1),deleted:{}});
    const next=start+4;
    if(next>=rows.length) finished.add(feed);
    return decodePage(t,{value:rows.slice(start,next),
      ...(next<rows.length?{"@odata.nextLink":feedUrl(t)+"&offset="+next}:{"@odata.deltaLink":feedUrl(t)+"&done=1"})});
  });
  const signal=new AbortController().signal;
  const missing=()=>queue.proveMiss(anchor,()=>true,()=>true,()=>false);
  for(const phase of ["initial","move","retarget","remove"] as const){
  if(count<2 && phase!=="initial") continue;
  pagesThisCycle.clear();
  started.clear();finished.clear();
  rootPages=0;
  const before=requests;
  if(phase!=="initial"){
    pages=connectionCatalogOracle(count,phase,true).pages;
    now+=120001;

  } else assert.equal(missing(),undefined);
  const expected=referenceFiles(root,pages);
  let due=0; for(let n=0;n<500 && due<=now;n++) due=await queue(signal); assert.ok(due>now);
  assert.deepEqual(finished,started);
  if(count===65 && phase==="initial") assert.ok(rootPages>16);
  assert.ok(missing());
  const cold=requests;
  const got:ReturnType<typeof referenceFiles>=[];
  for(const name of new Set(expected.map(f=>f.path.split("/").at(-1)))){
    const answer=await queue.candidates(anchor,{current:()=>true,requireComplete:true,preflight:async()=>true,
      allowed:()=>true,revalidate:async()=>true},path=>path.split("/").at(-1)===name,100);
    got.push(...answer.files);
  }
  const byPath=(a:{path:string},b:{path:string})=>a.path.localeCompare(b.path);
  assert.deepEqual(got.sort(byPath),expected.sort(byPath));
  assert.equal(requests,cold);
  console.log({count,phase,paths:got.length,maintenance:cold-before,warm:requests-cold});
  }
}
import {it,vi} from "vitest";
it.each([0,1,2,65])("453: reconciles %i shortcuts with exhaustive reference paths",async count=>{
  try {await compare(count);} finally {vi.restoreAllMocks();}
});
