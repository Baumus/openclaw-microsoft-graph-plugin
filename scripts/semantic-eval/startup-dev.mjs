import assert from "node:assert/strict";
import { mkdtempSync, openAsBlob, readFileSync, rmSync } from "node:fs";
import { join } from "node:path";
import { build } from "esbuild";
import { artifacts } from "../../src/onedrive-semantic-release.ts";
const root = mkdtempSync("/tmp/startup-dev-");
const samples = ["Sample invoice", "Jahresübersicht 2024", "A short synthetic note", "Δοκιμή"];
const modes = ["DEFAULT","ORT_ENABLE_BASIC","ORT_DISABLE_ALL"];
async function setup(mode) {
  const bundle = await build({entryPoints:["src/onedrive-semantic-setup.ts"],bundle:true,write:false,
    platform:"node",format:"esm",target:"node24",plugins:[{name:"session-options",setup(b){
      b.onLoad({filter:/\/onedrive-semantic\.ts$/},({path})=>{
        const src=readFileSync(path,"utf8");
        const marker="opts = rt.SessionOptions()";
        assert.equal(src.split(marker).length,2);
        return {loader:"ts",contents:mode==="DEFAULT"?src:src.replace(marker,marker+"\nopts.graph_optimization_level = rt.GraphOptimizationLevel."+mode)};
      });
    }}]});
  return import("data:text/javascript;base64,"+Buffer.from(bundle.outputFiles[0].contents).toString("base64"));
}
try {
  globalThis.fetch=async url=>{
    const [name]=artifacts.find(([,source])=>source===String(url));
    return new Response(await openAsBlob(join(process.argv[2],name)));
  };
  const runtimes=await Promise.all(modes.map(setup));
  assert((await runtimes[0].provisionSemanticRuntime(root,true)).ready);
  let reference;
  for (let i=0;i<3;i++) for(let j=0;j<3;j++){
    const k=(i+j)%3;
    const infer=runtimes[k].managedSemanticEmbed(root);
    const start=performance.now();
    const rows=await infer(samples,AbortSignal.timeout(12000));
    const ms=Math.round(performance.now()-start);
    reference??=rows;
    assert.equal(rows.length,samples.length);
    const maxDelta=Math.max(...rows.flatMap((r,n)=>r.map((v,m)=>Math.abs(v-reference[n][m]))));
    console.log(JSON.stringify({mode:modes[k],ms,maxDelta}));
  }
} finally {rmSync(root,{recursive:true,force:true});}
