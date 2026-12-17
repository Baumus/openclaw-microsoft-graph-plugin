// Fixed synthetic inputs only. Compare startup options without changing the shipped worker.
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { resolve,join } from "node:path";
import { build } from "esbuild";
import { runtimeDigest } from "../../src/onedrive-semantic-integrity.ts";
const runtime=resolve(process.argv[2]),model=resolve(process.argv[3]);
assert.equal(await runtimeDigest(runtime,AbortSignal.timeout(10000)),
  "ed243b6df45c7a9c9f3f859e723e37c1a1840f228920ec28c85222b3ac35de1e");
const source=readFileSync("src/onedrive-semantic.ts","utf8");
const anchor="opts.inter_op_num_threads=1";
assert.equal(source.split(anchor).length,2);
const variants=["ORT_ENABLE_ALL","ORT_ENABLE_BASIC","ORT_DISABLE_ALL","ORT_ENABLE_EXTENDED"];
let ref;
for(let trial=0;trial<3;trial++)for(const mode of trial===1?[...variants].reverse():variants){
  const contents=source.replace(anchor,anchor+"\nopts.graph_optimization_level=rt.GraphOptimizationLevel."+mode);
  const bundle=await build({stdin:{contents,loader:"ts",resolveDir:resolve("src")},bundle:true,write:false,platform:"node",format:"esm",target:"node24"});
  const {embedLocal}=await import("data:text/javascript;base64,"+Buffer.from(bundle.outputFiles[0].contents).toString("base64"));
  const life=new AbortController(),scope={lifetime:life.signal};
  try{
    const encode=texts=>embedLocal(texts,AbortSignal.timeout(5000),join(runtime,"python/bin/python3.12"),model,join(runtime,"packages"),scope,true);
    const start=performance.now();
    const rows=await encode(["query: Bahnreise","passage: travel / train tickets"]);
    const cold=performance.now()-start;
    const warm=performance.now();
    const result=await encode(["query: ticket"]);
    const elapsed=performance.now()-warm;
    const all=[...rows,...result].flat();
    ref??=all;
    console.log(JSON.stringify({trial,mode,cold,warm:elapsed,maxDelta:Math.max(...all.map((x,i)=>Math.abs(x-ref[i])))}));
  }catch{console.log(JSON.stringify({trial,mode,failed:true}));}
  finally{life.abort();}
}
