// Synthetic only. Compare worker retirement under spaced requests.
import assert from "node:assert/strict";
import {readFileSync} from "node:fs";
import {resolve,join} from "node:path";
import {setTimeout as delay} from "node:timers/promises";
import {build} from "esbuild";
import {runtimeDigest} from "../../src/onedrive-semantic-integrity.ts";
const runtime=resolve(process.argv[2]);
assert.equal(await runtimeDigest(runtime,AbortSignal.timeout(10000)),
  "6b31fbc7c13246e179fd7f5c5467aae828a6bb5576f6c23660fa36424aa602b6");
const source=readFileSync("src/onedrive-semantic.ts","utf8");
const anchor='opts.add_session_config_entry("session.intra_op.allow_spinning","0")';
assert.equal(source.split(anchor).length,2);
let ref;
for(const spin of [true,false,false,true]){
  const contents=spin?source.replace(anchor,""):source;
  const bundle=await build({stdin:{contents,loader:"ts",resolveDir:resolve("src")},bundle:true,write:false,platform:"node",format:"esm",target:"node24"});
  const {embedLocal}=await import("data:text/javascript;base64,"+Buffer.from(bundle.outputFiles[0].contents).toString("base64"));
  const life=new AbortController(),scope={lifetime:life.signal},times=[];
  try{
    for(let i=0;i<32;i++){
      const start=performance.now();
      const rows=await embedLocal(["query: train tickets"],AbortSignal.timeout(5000),join(runtime,"python/bin/python3.12"),runtime,join(runtime,"packages"),scope,true);
      times.push(Math.round(performance.now()-start));
      ref??=rows;
      assert(JSON.stringify(ref)===JSON.stringify(rows),"vector mismatch");
      await delay(350);
    }
    console.log(JSON.stringify({spin,times}));
  }finally{life.abort();}
}
