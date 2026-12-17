// Fixed synthetic diagnostic; no caller inputs passed to the encoder.
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { resolve,join } from "node:path";
import { spawnSync } from "node:child_process";
import {runtimeDigest} from "../../src/onedrive-semantic-integrity.ts";
const runtime=resolve(process.argv[2]),model=resolve(process.argv[3]);
assert.equal(await runtimeDigest(runtime,AbortSignal.timeout(10000)),
  "ed243b6df45c7a9c9f3f859e723e37c1a1840f228920ec28c85222b3ac35de1e");
const source=readFileSync("src/onedrive-semantic.ts","utf8");
const prefix=source.split("const worker = String.raw`")[1].split("second = tokenizers.")[0];
const dual=source.split("return worker.slice(0,start) + String.raw`")[1].split("` + worker.slice(end)")[0];
assert(prefix.includes("seccomp_load") && dual.includes("model_quantized.onnx"));
const code="import time\nt=time.perf_counter()\ndef mark(label):\n    global t\n    now=time.perf_counter()\n    print(label, round((now-t)*1000,1))\n    t=now\n"+
  (prefix+dual).replace("import numpy as np","mark('sandbox')\nimport numpy as np")
    .replace("import onnxruntime","mark('numpy_tokenizers')\nimport onnxruntime")
    .replace("tok=tokenizers","mark('ort_import')\ntok=tokenizers")
    .replace("opts=rt","mark('tokenizer')\nopts=rt")
    .replace("session=rt.InferenceSession(load(","blob=load(")
    .replace("),opts,providers=",")\nmark('model_read_hash')\nsession=rt.InferenceSession(blob,opts,providers=")
    .replace("def infer","del blob\nmark('session')\ndef infer")+
  "\ninfer(['query: Bahnreise'])\nmark('query')\n";
for(let i=0;i<3;i++){
  const result=spawnSync(join(runtime,"python/bin/python3.12"),["-IBS","-c",code,model,join(runtime,"packages"),"stream"],{
    cwd:"/",timeout:5000,env:{OPENBLAS_NUM_THREADS:"1",OMP_NUM_THREADS:"1",TOKENIZERS_PARALLELISM:"false"}});
  assert.equal(result.status,0,result.signal??"worker failed");
  console.log(result.stdout.toString());
}
