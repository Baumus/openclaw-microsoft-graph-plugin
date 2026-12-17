// Offline development screen only. No installed state or held-out input.
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { join, resolve } from "node:path";
import { spawnSync } from "node:child_process";
import { runtimeDigest } from "../../src/onedrive-semantic-integrity.ts";
import { fixture } from "./phase5-installed.mjs";

const runtime = resolve(process.argv[2]);
const artifacts = runtime;
const data = fixture("dev");
const ids = [...data.files.keys()];
const names = ids.map(id => data.files.get(id).item.name.replace(/\.[^.]+$/, "")
  .replace(/[_.-]+/g, " ").trim().slice(0, 512));
const cases = data.cases.filter(c => c.kind === "semantic")
  .map(c => [c.query, c.targets.map(id => ids.indexOf(id))]);
assert.equal(names.length, 10000);
assert.equal(cases.length, 40);
assert(cases.every(([, targets]) => targets.length && targets.every(i => i >= 0)));
const source = readFileSync(new URL("../../src/onedrive-semantic.ts", import.meta.url), "utf8");
const worker=source.split("const worker = String.raw`")[1].split("def compact")[0] + String.raw`
for x in json.load(sys.stdin):
    sys.stdout.buffer.write(encode(x).astype("<f4").tobytes())
`;
assert.equal(await runtimeDigest(runtime, AbortSignal.timeout(10000)),
  "aae8e21d3037b17c7d8ac143a2ff4108e0b10d6bbc97f9ae0a7fd1966816a2af");
const inputs = [...cases.map(([q])=>q), ...names];
const chunks=[];
for(let i=0;i<inputs.length;i+=2000){
  const batch=inputs.slice(i,i+2000);
  const result=spawnSync(join(runtime,"python/bin/python3.12"),
    ["-IBS","-c",worker,artifacts,join(runtime,"packages")],{
      input:JSON.stringify(batch),timeout:12000,cwd:"/",maxBuffer:9<<20,
      env:{OPENBLAS_NUM_THREADS:"1",OMP_NUM_THREADS:"1",TOKENIZERS_PARALLELISM:"false"}});
  assert.equal(result.status,0,result.signal??result.stderr.toString());
  assert.equal(result.stdout.length,batch.length*4096);
  chunks.push(result.stdout);
}
function scores(buf,d){
  const raw=new Float32Array(buf.buffer,buf.byteOffset,buf.length/4);
  const rows=inputs.map((_,i)=>{
    const x=Float64Array.from(raw.subarray(i*d,i*d+d));
    if(i>=40){
      const scale=127/Math.max(...x.map(Math.abs));
      for(let j=0;j<d;j++)x[j]=Math.round(scale*x[j]);
    }
    const norm=Math.sqrt(dot(x,x));
    assert(norm>0&&Number.isFinite(norm));
    for(let j=0;j<d;j++){
      x[j]/=norm;

    }
    return x;
  });
  function dot(x,y){let s=0;for(let j=0;j<d;j++)s+=x[j]*y[j];return s}
  return cases.map((_,q)=>names.map((_,i)=>dot(rows[q],rows[i+40])));
}
const s=scores(Buffer.concat(chunks),1024);
const digits = s => (s.match(/\p{Nd}+/gu) ?? []).join(":");
const nums = names.map(digits);
import {loadDictionary,dictionaryBonus} from "../../src/onedrive-dictionary.ts";
await loadDictionary(runtime,AbortSignal.timeout(3000));
const similarities = s;
const sorted = cases.map(([query, targets], j) => {
  const bonus = dictionaryBonus(query);
  const number = digits(query);
  return names.map((_, i) => {
    const mismatch = nums[i] !== number;
    const value = similarities[j][i] + bonus(data.files.get(ids[i]).item.name) - (mismatch ? .15 : 0);
    return { value, mismatch, relevant: targets.includes(i) };
  }).sort((a,b) => b.value - a.value);
});
for (const floor of [.20, .15, .10]) {
  const kept = sorted.map(row => row.filter(hit => hit.value >= (hit.mismatch ? .20 : floor)));
  const ranks = kept.map(row => row.slice(0,5).findIndex(hit => hit.relevant));
  console.log({ floor, hit1: ranks.filter(r => r === 0).length,
    hit5: ranks.filter(r => r >= 0).length, candidates: kept.reduce((n,row) => n + row.length,0) });
}
