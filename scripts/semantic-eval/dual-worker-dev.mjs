// Fixed synthetic smoke only. No Graph access, no persisted embeddings.
import assert from "node:assert/strict";
import {resolve,join} from "node:path";
import {build} from "esbuild";
import {runtimeDigest} from "../../src/onedrive-semantic-integrity.ts";
const runtime=resolve(process.argv[2]), model=resolve(process.argv[3]);
const stress=process.argv[4]==="stress";
const bulk=stress || process.argv[4]==="bulk";
assert.equal(await runtimeDigest(runtime,AbortSignal.timeout(10000)),
  bulk ? "6b31fbc7c13246e179fd7f5c5467aae828a6bb5576f6c23660fa36424aa602b6" : "ed243b6df45c7a9c9f3f859e723e37c1a1840f228920ec28c85222b3ac35de1e");
const bundle=await build({stdin:{contents:`
  export {dualRank} from "./src/onedrive-dual-rank.ts";
  export {embedLocal} from "./src/onedrive-semantic.ts";
  export {filenameIndex} from "./src/onedrive-filename-index.ts";
`,resolveDir:process.cwd()},bundle:true,write:false,platform:"node",format:"esm",target:"node24"});
const {dualRank,embedLocal,filenameIndex}=await import("data:text/javascript;base64,"+Buffer.from(bundle.outputFiles[0].contents).toString("base64"));
const query="Kosten für die Bahnfahrt";
const hits=filenameIndex(["garden tools","railway ticket expenses","bread recipe",
  ...Array.from({length:bulk?93:0},(_,i)=>"Archive annual garden plans "+i)].map((name,i)=>({
  name:name+".pdf",kind:"file",identity:{drive:"test",item:String(i)},aliases:["Docs/"+name+".pdf"]
})))("filename_candidates",query,"",{});
const stored=new Map();
const cache={current:()=>true,read:()=>new Map(stored),write:rows=>{
  for(const [i,row] of rows)stored.set(i,row);
  return true;
}};
const controller=new AbortController(),scope={lifetime:controller.signal};
let calls=0;
try {
  const embed=(texts,signal)=>{
    calls++;
    return embedLocal(texts,signal,join(runtime,"python/bin/python3.12"),model,join(runtime,"packages"),scope,true);
  };
  if(stress){
    assert.equal(runtime,model);
    for(const count of [8,4,2,1]){
      const texts=Array.from({length:count},(_,i)=>{
        const title="a b c d ".repeat(30)+i;
        return ["passage: "+title,"passage: Documents / "+title];
      }).flat();
      const life=new AbortController();
      const start=performance.now();
      try {
        const rows=await embedLocal(texts,AbortSignal.timeout(12000),join(runtime,"python/bin/python3.12"),
          model,join(runtime,"packages"),{lifetime:life.signal},true);
        assert.equal(rows.length,texts.length);
        console.log({count,ok:true,ms:performance.now()-start});
      } catch(error) {
        if(error.message!=="semantic_unavailable")throw error;
        console.log({count,ok:false,ms:performance.now()-start});
      } finally {life.abort();}
    }
    const longHits=hits.slice(0,8).map((hit,i)=>({...hit,path:"Docs/"+"a b c d ".repeat(30)+i+".pdf"}));
    for(let n=0;n<3;n++) {
      const result=await dualRank(query,longHits,controller.signal,embed,cache);
      console.log({n,calls,stored:stored.size,available:result.available});
      if(result.available)break;
      assert(!result.hits.some(h=>h.semantic));
      assert(n<2);
    }
    assert.equal(stored.size,8);
  } else for(let n=0;n<(bulk?6:3);n++){
    const start=performance.now();
    const result=await dualRank(query,hits,controller.signal,embed,cache);
    console.log({n,calls,rows:stored.size,available:result.available,ms:performance.now()-start});
    if (bulk && !result.available) {
      assert(!result.hits.some(h=>h.semantic));
      assert(n<5,"index preparation incomplete");
      continue;
    }
    assert.equal(result.available,true);
    assert.equal(result.hits[0].item.identity.item,"1");
    if (bulk) { assert.equal(stored.size,96); break; }
    assert.equal(calls,n+2);
  }
  if (process.argv[4] === "recycle") {
    const times=[];
    for (let i=0;i<80;i++) {
      const start=performance.now();
      const result=await dualRank(query,hits,controller.signal,embed,cache);
      times.push(performance.now()-start);
      assert.equal(result.available,true);
      assert.equal(result.hits[0].item.identity.item,"1");
    }
    times.sort((a,b)=>a-b);
    console.log({n:times.length,p95:times[75],max:times[79],late:times.filter(t=>t>=1000).length});
  }
} finally {controller.abort();}
