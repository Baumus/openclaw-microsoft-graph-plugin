// Offline development screen only. No installed state or held-out input.
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { join, resolve } from "node:path";
import { spawnSync } from "node:child_process";
import { runtimeDigest } from "../../src/onedrive-semantic-integrity.ts";
import { fixture } from "./phase5-installed.mjs";

const runtime = resolve(process.argv[2]);
const artifacts = resolve(process.argv[3]);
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
const prefix = source.split("const worker = String.raw`")[1].split("import numpy as np")[0] + String.raw`
import numpy as np, onnxruntime as rt, tokenizers
if (np.__version__,rt.__version__,tokenizers.__version__) != ("2.5.5","1.32.0","0.23.3"): raise ValueError()
rt.disable_telemetry_events()
`;
assert(prefix.includes("sc.seccomp_load(ctx)") && prefix.endsWith("rt.disable_telemetry_events()\n"));
const dir=process.argv[4];
import { createHash } from "node:crypto";
const sha = data => createHash("sha256").update(data).digest("hex");
const rawTexts = readFileSync(join(dir,"texts"));
assert.equal(sha(rawTexts),"ea1e745b161d47471b75e5b1a63241580526fd1ef0be1f2507bd315441a6d6a4");
const texts=JSON.parse(rawTexts);
const v=readFileSync(join(dir,'vectors'));
assert.equal(sha(v),"f864cb34d538399b5ff80f8e3669445ac4b2aa4507189108df8497759a05dbb1");
assert.equal(v.length,texts.length*6144);
const map=new Map(texts.map((t,i)=>[t,v.subarray(i*6144,i*6144+1536)]));
const mini=Buffer.concat([...cases.map(([q])=>q),...ids.map(id=>{const p=data.files.get(id).path.split("/");return [p.pop().replace(/\.[^.]+$/,""),...p.reverse()].join(" ").replace(/[_.-]+/g," ").trim().slice(0,512)})].map(x=>map.get(x)));
const worker = prefix + String.raw`
second = tokenizers.Tokenizer.from_buffer(load("static.json",10<<20,"11aaf894a4ccf3d95e8830e27c0f8152791fbbff2b988e29a265580b86edd216"))
second.enable_truncation(max_length=64)
blob=load("model_int8.onnx",120<<20,"9eaf678438a0c2669e7388e90fd8ef25c3138dd3155cb0d62fd8114760405a3a")
table=np.frombuffer(blob,dtype=np.uint8,count=105879*1024,offset=3826).reshape(105879,1024)
scale=np.frombuffer(blob,dtype='<f4',count=1,offset=3714)[0]

def encode(x):
    ids=second.encode(x,add_special_tokens=False).ids
    if not 1 <= len(ids) <= 64 or min(ids)<0 or max(ids)>=len(table): raise ValueError()
    return ((table[ids].astype(np.float32)-131)*scale).mean(axis=0)
for x in json.load(sys.stdin):
    sys.stdout.buffer.write(encode(x).astype("<f4").tobytes())
`;
assert.equal(await runtimeDigest(runtime, AbortSignal.timeout(10000)),
  "ed243b6df45c7a9c9f3f859e723e37c1a1840f228920ec28c85222b3ac35de1e");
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
  const center=new Float64Array(d);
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
      if(i>=40)center[j]+=x[j]/names.length;
    }
    return x;
  });
  function dot(x,y){let s=0;for(let j=0;j<d;j++)s+=x[j]*y[j];return s}
  const c=rows.map(x=>dot(x,center)),cc=dot(center,center);
  const base=cases.map((_,q)=>names.map((_,i)=>dot(rows[q],rows[i+40])));
  return a=>base.map((row,q)=>row.map((v,i)=>
    (v-a*(c[q]+c[i+40])+a*a*cc)/Math.sqrt((1-2*a*c[q]+a*a*cc)*(1-2*a*c[i+40]+a*a*cc))));
}
const m=scores(mini,384),s=scores(Buffer.concat(chunks),1024);
const digits=x=>JSON.stringify(x.match(/\d+/g));
const nums=names.map(digits);
import {loadDictionary,dictionaryBonus} from "../../src/onedrive-dictionary.ts";
await loadDictionary(resolve(process.argv[5]),AbortSignal.timeout(3000));
const M=m(0),S=s(0);
const bonuses=cases.map(([q])=>{
  const bonus=dictionaryBonus(q);
  return ids.map(id=>bonus(data.files.get(id).item.name));
});
for(const k of [0,.5,1]) for(const weight of [0,1,1.5,2,3,4]){
  const ranks=cases.map(([q,t],j)=>{
    const n=digits(q);
    const values=names.map((_,i)=>k*M[j][i]+(1-k)*S[j][i]-(nums[i]===n?0:.15)+weight*bonuses[j][i]);
    return Array.from(values.keys()).sort((x,y)=>values[y]-values[x]).slice(0,5).findIndex(i=>t.includes(i));
  });
  console.log(k,weight,ranks.filter(r=>r===0).length,ranks.filter(r=>r>=0).length);
}
