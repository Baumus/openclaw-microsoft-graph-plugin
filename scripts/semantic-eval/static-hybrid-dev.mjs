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
const cases = data.cases.filter(c => ["semantic","stress","no-answer"].includes(c.kind))
  .map(c => [c.query, c.targets.map(id => ids.indexOf(id)),c.kind]);
assert.equal(names.length, 10000);
assert.equal(cases.filter(c=>c[2]==="semantic").length,40);
assert(cases.every(([, targets]) => targets.every(i => i >= 0)));
const source = readFileSync(new URL("../../src/onedrive-semantic.ts", import.meta.url), "utf8");
const prefix = source.split("const worker = String.raw`")[1].split("tok = tokenizers.")[0];
assert(prefix.includes("sc.seccomp_load(ctx)") && prefix.endsWith("rt.disable_telemetry_events()\n"));
import { createHash } from "node:crypto";
const dictionary=readFileSync(process.argv[4]);
assert.equal(createHash("sha256").update(dictionary).digest("hex"),"3d35eb52adc0d98a4a299f5e0bb602bc552d727e7ddfb95396ad857dda99d451");
const terms=s=>s.toLowerCase().match(/\p{L}{3,}/gu)??[];
const keys=new Map();
for(const line of dictionary.toString("utf8").split("\n")){
 if(line.startsWith("#"))continue;
 const sides=line.split(" :: ").map(s=>s.split(" | "));
 if(sides.length!==2)continue;
 for(let i=0;i<Math.min(...sides.map(a=>a.length));i++){
   const forms=sides.flatMap(a=>a[i].replace(/\{[^}]*\}|\[[^\]]*\]|\([^)]*\)/g," ").split(/[;/]/).map(terms));
   const words=forms.flat().filter(x=>x.length>=4);
   for(const f of forms)if(f.length===1&&words.length){
     if(!keys.has(f[0]))keys.set(f[0],new Set());
     for(const v of words)keys.get(f[0]).add(v);
   }
 }
}
function bonusFor(query) {

  const lookups = terms(query).map(w=>{
    const values = new Set(keys.get(w));
    if (!values.size && w.length>=6) for(let i=0;i<w.length-1;i++){
      const k=w.slice(0,i)+w[i+1]+w[i]+w.slice(i+2);
      for(const x of keys.get(k)??[])values.add(x);
    }
    return values;
  }).filter(a=>a.size && a.size<=80).map(a=>({a,long:[...a].filter(w=>w.length>=6)}));
  return (path) => {
    const tokens = terms(path);
    return Math.min(2,lookups.filter(({a,long})=>tokens.some(t=>a.has(t)||long.some(w=>t.includes(w)))).length);
  };
}
const bonus = cases.map(([q])=>names.map(bonusFor(q)));
assert.equal(cases.filter(c=>c[2]==="stress").length,1);
assert.equal(cases.filter(c=>c[2]==="no-answer").length,1);
import {filenameIndex} from "../../src/onedrive-filename-index.ts";
const find=filenameIndex([...data.files].map(([id,{item,path}])=>({identity:{drive:item.parentReference.driveId,item:id},kind:"file",name:item.name,aliases:[path]})));
const indices=new Map(ids.map((id,i)=>[id,i]));
const order=cases.map(([q])=>find("filename_candidates",q,"",{}).map(h=>[indices.get(h.item.identity.item),Number.isFinite(h.score)?h.score:-1]));
assert(order.every(rows=>rows.length===10000));
const worker = prefix + String.raw`
tok = tokenizers.Tokenizer.from_buffer(load("tokenizer.json",10<<20,"11aaf894a4ccf3d95e8830e27c0f8152791fbbff2b988e29a265580b86edd216"))
tok.enable_truncation(max_length=64)
opts = rt.SessionOptions()
opts.intra_op_num_threads = opts.inter_op_num_threads = 1
session = rt.InferenceSession(load("model_int8.onnx",120<<20,"9eaf678438a0c2669e7388e90fd8ef25c3138dd3155cb0d62fd8114760405a3a"),opts,providers=["CPUExecutionProvider"])
def encode(x):
    ids = np.array([tok.encode(x,add_special_tokens=False).ids],dtype=np.int64)
    return session.run(None,dict(input_ids=ids,attention_mask=np.ones_like(ids)))[0][0]
def unit(x):
    norm = np.linalg.norm(x,axis=1,keepdims=True)
    if not np.all(np.isfinite(norm) & (norm > 0)): raise ValueError()
    return x/norm
names, qs, order, bonus = json.load(sys.stdin)
queries = np.stack([encode(q) for q,t,k in qs])
docs = np.empty((len(names),1024),dtype=np.float32)
for i,n in enumerate(names): docs[i] = encode(n)
import re
def digits(x): return re.findall(r"\d+",x)
nums = [digits(n) for n in names]
diff = np.array([[x != y for x in nums] for y in map(digits,[q for q,t,k in qs])])
idx,lex = np.array(order).transpose(2,0,1)
literal = lex>=0
tier = np.where(literal,np.minimum(lex,2),2)
def align(x): return np.take_along_axis(x,idx,axis=1)
bonus = align(np.asarray(bonus))
for start in range(0,len(docs),128):
    block=docs[start:start+128]
    block[:]=np.rint(127*block/np.abs(block).max(axis=1,keepdims=True)).astype(np.int8)
    block/=np.linalg.norm(block,axis=1,keepdims=True)
base = align(unit(queries) @ docs.T)
mismatch=align(diff)
for penalty in (.15,.35):
    offset = np.where(literal,2/(2+lex),-penalty*mismatch)
    for weight in (.1,):
        for cutoff in (0,.1):
            sim = base+weight*bonus
            good = (base>=0)&(sim>=cutoff)
            value = np.where(good|literal,offset+np.where(good,sim,0),-np.inf)
            perm = np.lexsort((-value,tier),axis=1)
            first=top=absent=stress=0
            for i,(_,targets,kind) in enumerate(qs):
                ranked = [idx[i,j] for j in perm[i,:5] if np.isfinite(value[i,j])]
                r = next((j+1 for j,k in enumerate(ranked) if k in targets),0)
                if kind=="semantic":
                    first+=int(r==1)
                    top+=int(r>0)
                elif kind=="stress": stress=r
                else: absent+=len(ranked)
            print(penalty,weight,cutoff,first,top,stress,absent,flush=True)
`;
assert.equal(await runtimeDigest(runtime, AbortSignal.timeout(10000)),
  "4d4828125b580644755dc7ec4cc59ef2fe8522d349eb461e843bfce256bd72b2");
const result = spawnSync(join(runtime, "python/bin/python3.12"),
  ["-IBS", "-c", worker, artifacts, join(runtime, "packages")], {
    input: JSON.stringify([names,cases,order,bonus]), timeout: 5000, cwd: "/", encoding: "utf8",
    env: { OPENBLAS_NUM_THREADS: "1", OMP_NUM_THREADS: "1", TOKENIZERS_PARALLELISM: "false" },
  });
assert.equal(result.status, 0, result.signal ?? "static screen failed");
const lines = result.stdout.trim().split("\n");
assert.equal(lines.length,4);
assert(lines.every(line => /^(0\.15|0\.35) 0\.1 (0|0\.1) \d{1,2} \d{1,2} [0-5] [0-5]$/.test(line)));
console.log(result.stdout.trim());
