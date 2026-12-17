import { guardedShortlist, compareGuarded } from "./guarded-dev.mjs";
import { filenameIndex } from "../../src/onedrive-filename-index.ts";
import { packDual, scoreDual } from "../../src/onedrive-dual-vector.ts";
// Offline development screen only. No installed state or held-out input.
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { join, resolve } from "node:path";
import { spawnSync } from "node:child_process";
import { runtimeDigest } from "../../src/onedrive-semantic-integrity.ts";
import { corpus } from "./phase5-corpus.mjs";

const runtime = resolve(process.argv[2]);
const artifacts = runtime;
const dev = JSON.parse(readFileSync(new URL("./phase5-dev.json",import.meta.url)));
const extra = readFileSync(new URL("./density-dev.txt",import.meta.url),"utf8").trim().split("\n").map((line,i)=>{
  const [query,folder,title]=line.split("|");
  return {query,folder,name:title+".pdf",id:"extra-"+i,slice:"extra"};
});
const noise = ["Budget","Repair","Meeting","Reise","Projekt","Vertrag","Planung","Rental","Team","Lager","Office","Audit"].flatMap(folder=>
  ["Kosten","Forecast","Antrag","Training","Policy","Log","Bestellung","Review","Liste","Entwurf"].map(title=>
    ({folder,name:folder+" "+title+".pdf",query:"unused",slice:"noise",id:folder+title})));
if (process.argv[3] === "depth" && ["rotate", "siblings"].includes(process.argv[4])) {
  const sources = [...dev, ...extra];
  const stems = sources.map(x => x.name.replace(/\.[^.]+$/, "").split(/[_.\s-]+/));
  for (const shift of [1, 17]) {
    stems.forEach((parts, i) => {
      const next = stems[(i + shift) % stems.length];
      const name = [...parts.slice(0, Math.ceil(parts.length / 2)), ...next.slice(Math.ceil(next.length / 2))].join(" ");
      const folder = process.argv[4] === "siblings"
        ? sources[shift === 1 ? i : (i + shift) % sources.length].folder
        : "Rotation " + shift + "-" + i;
      noise.push({folder, name: name + ".pdf",
        query: "unused", slice: "noise", id: "rotation-" + shift + "-" + i});
    });
  }
}
const data = corpus([...dev,...extra,...noise]);
const folders=[...data.files.values()].map(f=>f.path.split("/").at(-2));
const ids = [...data.files.keys()];
const names = ids.map(id => data.files.get(id).item.name.replace(/\.[^.]+$/, "")
  .replace(/[_.-]+/g, " ").trim().slice(0, 512));
const cases = data.cases.slice(0,dev.length+extra.length)
  .map(c => [c.query, c.targets.map(id => ids.indexOf(id))]);
assert.equal(names.length, 10000);
assert.equal(cases.length, 80);
assert(cases.every(([, targets]) => targets.length && targets.every(i => i >= 0)));
const source = readFileSync(new URL("../../src/onedrive-semantic.ts", import.meta.url), "utf8");
const worker=source.split("const worker = String.raw`")[1].split("def compact")[0] + String.raw`
for x in json.load(sys.stdin):
    sys.stdout.buffer.write(encode(x).astype("<f4").tobytes())
`;
assert.equal(await runtimeDigest(runtime, AbortSignal.timeout(10000)),
  "aae8e21d3037b17c7d8ac143a2ff4108e0b10d6bbc97f9ae0a7fd1966816a2af");
const words = x=>[...new Set(x.toLowerCase().match(/\p{L}{3,}/gu)??[])].slice(0,12);
const tokenMode=["words","coverage"].includes(process.argv[3]);
const tokens=tokenMode?[...new Set([...cases.map(([q])=>q),...names].flatMap(words))]:[];
const cleanMode=process.argv[3]==="clean";
const stop=new Set("a an and are at can do does for from how i in is it my of on the to we when where which who with den dem der des die das ein eine einen einer für im in am an auf bei von zu zum zur mit und als wie wo was wann wer ist sind werden wird ich mein meine".split(" "));
function clean(q) {
  const reduced=q.split(/\s+/).filter(w=>!stop.has(w.toLowerCase())).join(" ");
  return reduced || q;
}
const inputs = [...cases.map(([q])=>cleanMode?clean(q):q), ...names,...new Set(folders),...tokens];
let matches;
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
    if(i>=cases.length){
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
  if(tokenMode){
    const vectors=new Map(tokens.map((t,i)=>[t,rows[rows.length-tokens.length+i]]));
    const titles=names.map(words);
    matches=cases.map(([q])=>{
      const terms=words(q);
      const table=terms.map(t=>new Map(tokens.map(u=>[u,dot(vectors.get(t),vectors.get(u))])));
      if(process.argv[3]==="coverage")return titles.map(title=>{
        const precision=title.reduce((a,t)=>a+Math.max(0,...table.map(m=>m.get(t))),0)/Math.max(1,title.length);
        const recall=table.reduce((a,m)=>a+Math.max(0,...title.map(t=>m.get(t))),0)/Math.max(1,terms.length);
        return 2*precision*recall/Math.max(1e-8,precision+recall);
      });
      return titles.map(title=>table.reduce((a,m)=>a+Math.max(0,...title.map(t=>m.get(t))),0)/Math.max(1,terms.length));
    });
  }
  const unique=[...new Set(folders)];
  return cases.map((_,q)=>names.map((_,i)=>[dot(rows[q],rows[i+cases.length]),dot(rows[q],rows[cases.length+names.length+unique.indexOf(folders[i])])]));
}
const s=scores(Buffer.concat(chunks),1024);
const digits = s => (s.match(/\p{Nd}+/gu) ?? []).join(":");
const nums = names.map(digits);
import {loadDictionary,dictionaryBonus} from "../../src/onedrive-dictionary.ts";
await loadDictionary(runtime,AbortSignal.timeout(3000));
const base=cases.map(([query,targets],j)=>{
  const bonus=dictionaryBonus(query);
  return names.map((name,i)=>({name,i,title:s[j][i][0],folder:s[j][i][1],bonus:bonus(data.files.get(ids[i]).item.name),
    mismatch:nums[i]!==digits(query), numeric:!!digits(query), relevant:targets.includes(i)}));
});
if (process.argv[3] === "depth") {
  const df = new Map();
  const terms = names.map(words);
  for (const title of terms) for (const word of title) df.set(word, (df.get(word) ?? 0) + 1);
  const penalty = terms.map(title => title.reduce((sum, word) =>
    sum + Math.log(df.get(word)), 0) / Math.max(1, title.length));
  const depths = [1, 5, 10, 20, 32, 50, 100];
  for (const weight of [0, .01, .025, .05]) {
    const ranks = base.map(row => {
      const sorted = row.map(h => ({ h, value: h.title + h.bonus -
        (h.mismatch ? .15 : 0) - weight * penalty[h.i] }))
        .sort((a,b) => b.value - a.value || a.h.name.localeCompare(b.h.name) || a.h.i - b.h.i);
      const rank = sorted.findIndex(x => x.h.relevant) + 1;
      assert(rank > 0);
      return rank;
    });
    const counts = group => depths.map(k => group.filter(rank => rank <= k).length);
    console.log(JSON.stringify({weight, depths, original: counts(ranks.slice(0, dev.length)),
      extra: counts(ranks.slice(dev.length)), total: counts(ranks)}));
  }
  if (process.argv[5]) {
    const full = resolve(process.argv[5]);
    assert.equal(await runtimeDigest(full, AbortSignal.timeout(10000)),
      "ed243b6df45c7a9c9f3f859e723e37c1a1840f228920ec28c85222b3ac35de1e");
    const earlyFolder = process.argv[10] === "early-folder" ? .05 : 0;
    const common = process.argv[10] === "discount-common" ? .05 : 0;
    const guarded = process.argv[11] === "guarded";
    const find = guarded && filenameIndex([...data.files].map(([id, {item, path}], i) => ({
      identity: { drive: item.parentReference.driveId, item: id },
      kind: "file", name: item.name, aliases: [path], i,
    })));
    const shortlist = base.map((row, j) => {
      if (guarded) {
        const hits = find("filename_candidates", cases[j][0], "", {});
        assert.equal(hits.length, names.length);
        return guardedShortlist(hits, row, earlyFolder, digits(cases[j][0]));
      }
      return row.map(h => ({h, score: h.title + earlyFolder*h.folder - common*penalty[h.i] + h.bonus -
        (h.mismatch ? .15 : 0)})).sort((a,b) => b.score-a.score ||
        a.h.name.localeCompare(b.h.name) || a.h.i-b.h.i).slice(0,32);
    });
    const before = shortlist.map(row => row.findIndex(x=>x.h.relevant));
    const report = (model, weight, ranks) => {
      assert.equal(ranks.length, cases.length);
      const losses = {outside:0, belowFive:0, retained:0, promoted:0, demoted:0};
      for (const [j,rank] of ranks.entries()) {
        const previous = before[j];
        assert(Number.isInteger(rank) && rank >= -1 && rank < 5);
        if (previous < 0) {
          assert.equal(rank, -1);
          losses.outside++;
        } else if (previous < 5) {
          losses[rank < 0 ? "demoted" : "retained"]++;
        } else {
          losses[rank < 0 ? "belowFive" : "promoted"]++;
        }
      }
      const topFive = ranks.filter(x=>x>=0).length;
      assert.equal(losses.retained + losses.promoted, topFive);
      assert.equal(Object.values(losses).reduce((a,b)=>a+b), cases.length);
      console.log(model,weight,ranks.filter(x=>x===0).length,topFive,JSON.stringify(losses));
    };
    report("shortlist", 0, before.map(rank=>rank<5?rank:-1));
    if (process.argv[6] === "shortlist-only") process.exit(0);
    const setup = worker.split("import numpy as np")[0] + String.raw`
import numpy as np, onnxruntime as rt, tokenizers, time
rt.disable_telemetry_events()
tok = tokenizers.Tokenizer.from_buffer(load("tokenizer.json",20<<20,"62c24cdc13d4c9952d63718d6c9fa4c287974249e16b7ade6d5a85e7bbb75626"))
tok.enable_truncation(max_length=96)
tok.enable_padding(pad_id=1,pad_token="<pad>")
opts=rt.SessionOptions()
opts.intra_op_num_threads=2
opts.inter_op_num_threads=1
`;
    const code = setup + String.raw`
session=rt.InferenceSession(load("model_quint8_avx2.onnx",120<<20,"6c2513767fb63d008a4377bef7a7a3555433d9436342bb53e35a3a72ffc52d4b"),opts,providers=["CPUExecutionProvider"])
for query,titles in json.load(sys.stdin):
    start=time.perf_counter()
    logits=[]
    size=int(sys.argv[3])
    for offset in range(0,len(titles),size):
        rows=tok.encode_batch([(query,t) for t in titles[offset:offset+size]])
        attrs=dict(input_ids="ids",attention_mask="attention_mask",token_type_ids="type_ids")
        feed={k.name:np.array([getattr(r,attrs[k.name]) for r in rows],dtype=np.int64) for k in session.get_inputs()}
        logits.extend(session.run(None,feed)[0].flatten().tolist())
    print(json.dumps([logits,1000*(time.perf_counter()-start)],allow_nan=False))
`;
    if (process.argv[7] === "e5base") {
      const probe = setup + String.raw`
session=rt.InferenceSession(load("model_quantized.onnx",270<<20,"df7a9a29309e3ad491e1783adf8baee710262cc06079c7cbab63c630277fac94"),opts,providers=["CPUExecutionProvider"])
for text in json.load(sys.stdin):
    start=time.perf_counter()
    x=np.array([tok.encode(text).ids],dtype=np.int64)
    h=session.run(None,dict(input_ids=x,attention_mask=np.ones_like(x)))[0]
    v=h[0].mean(axis=0)
    print(json.dumps([(time.perf_counter()-start)*1000,(v/np.linalg.norm(v)).tolist()],allow_nan=False))
`;
      const dual = process.argv[9] === "dual";
      const folderContext = dual || process.argv[9] === "folder";
      if (folderContext) assert(["base","siblings"].includes(process.argv[4]));
      const passage = h => folderContext ? folders[h.i] + " / " + h.name : h.name;
      const prefix = process.argv[8] === "symmetric" ? "query: " : "passage: ";
      if (process.argv[11] === "all-files") {
        assert(dual);
        const screen = probe.split("for text in json.load")[0] + String.raw`
for text in json.load(sys.stdin):
    start=time.perf_counter()
    x=np.array([tok.encode(text).ids],dtype=np.int64)
    h=session.run(None,dict(input_ids=x,attention_mask=np.ones_like(x)))[0]
    v=h[0].mean(axis=0)
    v=v/np.linalg.norm(v)
    assert v.shape==(768,) and np.isfinite(v).all()
    sys.stdout.buffer.write(np.array([1000*(time.perf_counter()-start),resource.getrusage(resource.RUSAGE_SELF).ru_maxrss],dtype="<f4").tobytes()+v.astype("<f4").tobytes())
`;
        let peakKiB=0;
        function encodeBatch(batch) {
          const r=spawnSync(join(full,"python/bin/python3.12"),
            ["-IBS","-c",screen,resolve(process.argv[6]),join(full,"packages")],{
              input:JSON.stringify(batch),cwd:"/",timeout:20000,maxBuffer:4<<20,
              env:{OPENBLAS_NUM_THREADS:"1",TOKENIZERS_PARALLELISM:"false"}});
          assert.equal(r.status,0,r.signal??r.stderr.toString());
          assert.equal(r.stdout.length,batch.length*770*4);
          const data=new Float32Array(r.stdout.buffer,r.stdout.byteOffset,batch.length*770);
          return batch.map((_,i)=>{
            const [ms,rss]=data.subarray(i*770,i*770+2);
            peakKiB=Math.max(peakKiB,rss);
            return {ms,v:data.subarray(i*770+2,(i+1)*770)};
          });
        }
        const start=performance.now(), matrix=new Float32Array(names.length*768);
        for(let i=0;i<names.length;i+=16){
          const batch=names.slice(i,i+16).flatMap((name,j)=>[prefix+name,prefix+passage({i:i+j,name})]);
          const rows=[...encodeBatch(batch.slice(0,16)),...encodeBatch(batch.slice(16))];
          for(let j=0;j<rows.length;j+=2){
            for(let k=0;k<768;k++)matrix[(i+j/2)*768+k]=(rows[j].v[k]+rows[j+1].v[k])/2;
          }
          if((i+16)%400===0)console.log("embedded",i+16);
        }
        const buildSec=(performance.now()-start)/1000;
        const qs=[];
        for(let i=0;i<cases.length;i+=16)qs.push(...encodeBatch(cases.slice(i,i+16).map(([q])=>"query: "+q)));
        for(const scale of [0,127,32767]){
          const Type=scale===127?Int8Array:Int16Array;
          const stored=scale?Type.from(matrix,x=>Math.round(x*scale)):matrix;
          const bytes=stored.byteLength,times=[];
          const orders=qs.map(({v,ms})=>{
            const t=performance.now();
            const scores=names.map((_,i)=>{
              let value=0;
              for(let k=0;k<768;k++)value+=stored[i*768+k]*v[k];
              return {i,value};
            });
            const order=scores.sort((a,b)=>b.value-a.value).slice(0,32).map(x=>x.i);
            times.push(ms+performance.now()-t);
            return order;
          });
          const p95ms=times.sort((a,b)=>a-b)[75];
          assert.equal(orders.length,cases.length);
          const ranks=orders.map((order,j)=>{
            assert.equal(order.length,32);
            assert.equal(new Set(order).size,32);
            assert(order.every(i=>Number.isInteger(i)&&i>=0&&i<names.length));
            return order.findIndex(i=>cases[j][1].includes(i));
          });
          const hits=group=>[1,5,32].map(k=>group.filter(i=>i>=0&&i<k).length);
          console.log(JSON.stringify({scale,buildSec,bytes,peakKiB,p95ms,original:hits(ranks.slice(0,40)),extra:hits(ranks.slice(40)),total:hits(ranks)}));
        }
        process.exit(0);
      }
      const titles = [...new Set(shortlist.flatMap(row=>row.flatMap(({h})=>dual?[h.name,passage(h)]:[passage(h)])))];
      const texts = [...cases.map(([q])=>"query: "+q),...titles.map(t=>prefix+t)];
      const vectors = new Map(), times=[];
      for(let i=0;i<texts.length;i+=16){
        const batch=texts.slice(i,i+16);
        const r=spawnSync(join(full,"python/bin/python3.12"),
          ["-IBS","-c",probe,resolve(process.argv[6]),join(full,"packages")],{
            input:JSON.stringify(batch),cwd:"/",timeout:12000,maxBuffer:4<<20,
            env:{OPENBLAS_NUM_THREADS:"1",TOKENIZERS_PARALLELISM:"false"}});
        assert.equal(r.status,0,r.signal??r.stderr.toString());
        const rows=r.stdout.toString().trim().split("\n").map(line=>JSON.parse(line));
        assert.equal(rows.length,batch.length);
        for (const [j,[ms,v]] of rows.entries()){
          assert.equal(v.length,768);
          assert(v.every(Number.isFinite));
          assert(Math.abs(v.reduce((sum,x)=>sum+x*x,0)-1)<.001);
          vectors.set(batch[j],v);
          if(i+j<cases.length)times.push(ms);
        }
      }
      times.sort((a,b)=>a-b);
      console.log("unique titles, query p50/p95 ms",titles.length,times[39],times[75]);
      const sims = shortlist.map((row,j)=>{
        const q=vectors.get(texts[j]);
        const dot=t=>vectors.get(prefix+t).reduce((s,x,k)=>s+x*q[k],0);
        return row.map(({h,score})=>({h,score,context:dot(passage(h)),title:dual?dot(h.name):0}));
      });
      if (guarded || process.argv[11] === "compact") {
        assert(dual);
        // Average unit vectors without renormalizing: the mean dot product
        // is the equal-weight dual score. Compare direct fixed-point storage.
        for (const scale of [0,127,32767]) {
          const rows = new Map();
          const ranks = sims.map((row,j) => {
            const q = vectors.get(texts[j]);
            return row.map(({h,context,title}, index) => {
              if (!rows.has(h.i)) {
                const a = vectors.get(prefix+h.name), b = vectors.get(prefix+passage(h));
                const mean = a.map((x,k)=>(x+b[k])/2);
                const Type = scale === 127 ? Int8Array : Int16Array;
                rows.set(h.i, scale === 32767 ? packDual(a, b) : scale ? Type.from(mean,x=>Math.round(x*scale)) : mean);
              }
              const value = scale === 32767 ? scoreDual(rows.get(h.i), q) : rows.get(h.i).reduce((sum,x,k)=>sum+x*q[k],0)/(scale||1);
              if (!scale) assert(Math.abs(value-(context+title)/2)<1e-10);
              return {h,value,priority:shortlist[j][index].priority ?? 2};
            }).sort(compareGuarded).slice(0,5).findIndex(x=>x.h.relevant);
          });
          report("compact", scale, ranks);
        }
        process.exit(0);
      }
      for (const share of dual ? [0,.25,.5,.75,1] : [0]) {
        for(const mode of ["fused","dictionary"]) for(const weight of [0,.25,.5,1,2]){
          const ranks=sims.map(row=>row.map(({h,score,context,title})=>({h,
            value:weight*(mode==="fused"?score:h.bonus-(h.mismatch?.15:0))+
              (1-share)*context+share*title}))
            .sort((a,b)=>b.value-a.value).slice(0,5).findIndex(x=>x.h.relevant));
          report("e5base-"+mode+(dual?"-title"+share:""), weight, ranks);
        }
      }
      process.exit(0);
    }
    const withFolder = process.argv[8] === "folder";
    if (withFolder) assert.equal(process.argv[4], "base");
    const display = ({h}) => withFolder ? folders[h.i] + " / " + h.name : h.name;
    const out = [];
    const groupSize = 1;
    for (let i=0; i<shortlist.length; i+=groupSize) {
      const result = spawnSync(join(full,"python/bin/python3.12"),
        ["-IBS","-c",code,resolve(process.argv[6]),join(full,"packages"),process.argv[7]==="single"?"1":"32"],{
          input: JSON.stringify(shortlist.slice(i,i+groupSize).map((row,j)=>[cases[i+j][0],row.map(display)])),
          cwd:"/",timeout:12000,env:{OPENBLAS_NUM_THREADS:"1",TOKENIZERS_PARALLELISM:"false"}});
      assert.equal(result.status,0,result.signal ?? result.stderr.toString());
      out.push(...result.stdout.toString().trim().split("\n").map(x=>JSON.parse(x)));
    }
    assert.equal(out.length,80);
    const times=out.map(x=>x[1]).sort((a,b)=>a-b);
    console.log("inference ms",times[39],times[75],times[79]);
    for (const factor of [0,5,10,20]) {
      const ranks=shortlist.map((row,j)=>{
        assert.equal(out[j][0].length,32);
        return row.map(({h,score},i)=>({h,value:out[j][0][i]+factor*score}))
          .sort((a,b)=>b.value-a.value).slice(0,5).findIndex(x=>x.h.relevant);
      });
      report("cross", factor, ranks);
    }
  }
  process.exit(0);
}
if(process.argv[3]==="diagnose"){
  for(const [j,row] of base.entries()){
    const sorted=row.map(h=>({...h,value:h.title+h.bonus-(h.mismatch?.15:0)}))
      .sort((a,b)=>b.value-a.value||a.name.localeCompare(b.name)||a.i-b.i);
    const rank=sorted.findIndex(h=>h.relevant)+1;
    const target=sorted[rank-1];
    if(rank>5||target.value<((target.mismatch||target.numeric)?.2:.1)){
      console.log(j+1,cases[j][0],"->",target.name,rank,target.value.toFixed(3),"vs",sorted[0].name);
    }
  }
  process.exit(0);
}
for(const w of [0,.15,.3,.5]) {
  const ranks=base.map(row=>row.map(h=>({...h,value:h.title+w*h.folder+h.bonus-(h.mismatch?.15:0)}))
    .filter(h=>h.value>=((h.numeric||h.mismatch)?.20:.10))
    .sort((a,b)=>b.value-a.value||a.name.localeCompare(b.name)||a.i-b.i)
    .slice(0,5).findIndex(h=>h.relevant));
  const hits=a=>[a.filter(x=>x===0).length,a.filter(x=>x>=0).length];
  console.log({w,original:hits(ranks.slice(0,40)),extra:hits(ranks.slice(40))});
}

if(tokenMode){
  for(const w of [.25,.5,1,2]) {
    const ranks=base.map((row,j)=>row.map(h=>({h,value:h.title+w*matches[j][h.i]+h.bonus-(h.mismatch?.15:0)}))
      .filter(({h,value})=>value>=((h.numeric||h.mismatch)?.20:.10))
      .sort((a,b)=>b.value-a.value||a.h.name.localeCompare(b.h.name)||a.h.i-b.h.i)
      .slice(0,5).findIndex(x=>x.h.relevant));
    const hits=a=>[a.filter(x=>x===0).length,a.filter(x=>x>=0).length];
    console.log(process.argv[3],w,hits(ranks.slice(0,40)),hits(ranks.slice(40)));
  }
} else if (process.argv[3] && !cleanMode) {
  const full=resolve(process.argv[3]);
  assert.equal(await runtimeDigest(full,AbortSignal.timeout(10000)),
    "ed243b6df45c7a9c9f3f859e723e37c1a1840f228920ec28c85222b3ac35de1e");
  let mini=worker.split("import numpy as np")[0]+String.raw`import numpy as np, onnxruntime as rt, tokenizers
if (np.__version__,rt.__version__,tokenizers.__version__) != ("2.5.5","1.32.0","0.23.3"): raise ValueError()
rt.disable_telemetry_events()
tok = tokenizers.Tokenizer.from_buffer(load("tokenizer.json",10<<20,"2c3387be76557bd40970cec13153b3bbf80407865484b209e655e5e4729076b8"))
tok.enable_truncation(max_length=64)
tok.enable_padding(pad_id=1,pad_token="<pad>")
opts = rt.SessionOptions()
opts.intra_op_num_threads = opts.inter_op_num_threads = 1
session = rt.InferenceSession(load("model.onnx",120<<20,"98a01d88b7de996cdea58c32ca71208c09968d143798814b2ea09d3439dc334f"),opts,providers=["CPUExecutionProvider"])
def infer(texts):
    result = []
    # Do not share dynamic quantization ranges across inputs.
    for text in texts:
        rows = [tok.encode(text)]
        mask = np.array([r.attention_mask for r in rows],dtype=np.int64)
        inputs = dict(input_ids=np.array([r.ids for r in rows],dtype=np.int64),attention_mask=mask,token_type_ids=np.zeros_like(mask))
        hidden = session.run(["last_hidden_state"],inputs)[0]
        pooled = (hidden*mask[:,:,None]).sum(axis=1)/mask.sum(axis=1,keepdims=True)
        result.extend((pooled/np.linalg.norm(pooled,axis=1,keepdims=True)).tolist())
    return result
sys.stdout.buffer.write(np.asarray(infer(json.load(sys.stdin)),dtype="<f4").tobytes())
`;
  const e5=process.argv[4];
  if(e5) mini=mini.replace("2c3387be76557bd40970cec13153b3bbf80407865484b209e655e5e4729076b8","47a2f17e41a229a5b5811b31bfd6106b08a2e994a3deef7838b9b24d260d75fb")
    .replace("98a01d88b7de996cdea58c32ca71208c09968d143798814b2ea09d3439dc334f","dd476dd0c2514e9b9be83aeb3853fac0763e0bdf4a71645407587d77c48a2d88");
  const texts=e5?inputs.map((x,i)=>(i<cases.length?"query: ":"passage: ")+x):inputs;
  const outputs=[];
  const started=performance.now();
  for(let i=0;i<inputs.length;i+=160){
    const batch=texts.slice(i,i+160);
    const result=spawnSync(join(full,"python/bin/python3.12"),
      ["-IBS","-c",mini,e5?resolve(e5):full,join(full,"packages")],{
      input:JSON.stringify(batch),timeout:15000,cwd:"/",maxBuffer:9<<20,
      env:{OPENBLAS_NUM_THREADS:"1",OMP_NUM_THREADS:"1",TOKENIZERS_PARALLELISM:"false"}});
    assert.equal(result.status,0,result.signal??result.stderr.toString());
    assert.equal(result.stdout.length,batch.length*1536);
    outputs.push(result.stdout);
  }
  console.log("contextual build ms including repeated startup",performance.now()-started);
  const contextual=scores(Buffer.concat(outputs),384);
  for(const mix of [.25,.5,.75,1]) for(const folder of [0,.25]) for(const dict of [0,1]){
    const ranks=base.map((row,j)=>row.map(h=>{
      const [a,b]=contextual[j][h.i];
      const value=(1-mix)*(h.title+folder*h.folder)+mix*(a+folder*b)+dict*h.bonus-(h.mismatch?.15:0);
      return {value,h};
    }).filter(({h,value})=>value>=((h.numeric||h.mismatch)?.20:.10))
      .sort((a,b)=>b.value-a.value||a.h.name.localeCompare(b.h.name)||a.h.i-b.h.i)
      .slice(0,5).findIndex(x=>x.h.relevant));
    const hits=a=>[a.filter(x=>x===0).length,a.filter(x=>x>=0).length];
    console.log(mix,folder,dict,hits(ranks.slice(0,40)),hits(ranks.slice(40)));
  }
}
