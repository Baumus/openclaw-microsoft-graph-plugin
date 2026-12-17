// After npm run build. Input: trusted offline E5 runtime directory.
import assert from "node:assert/strict";
import {resolve} from "node:path";
import {preflightDigest} from "../../src/onedrive-integrity-preflight.ts";
import {runtimeDigest} from "../../src/onedrive-semantic-integrity.ts";

assert(process.argv[2]);
const root = resolve(process.argv[2]);
const modes = [
  ["serial",runtimeDigest,"6b31fbc7c13246e179fd7f5c5467aae828a6bb5576f6c23660fa36424aa602b6"],
  ["parallel",preflightDigest,"d4167ce8270742236bdebd549d24ccb8d017a07c05398148a21ede60fd799bd6"],
];
const samples = {serial:[],parallel:[]};
for (let i=0;i<=20;i++) {
  for (const [mode,check,pin] of i%2?[...modes].reverse():modes) {
    const signal=AbortSignal.timeout(10000);
    const start=performance.now();
    const actual=await check(root,signal);
    const ms=performance.now()-start;
    assert.equal(actual,pin);
    if(i===0) console.log({mode,firstMs:ms});
    else samples[mode].push(ms);
  }
}
for(const [mode,times] of Object.entries(samples)){
  times.sort((a,b)=>a-b);
  console.log({mode,n:times.length,p50:times[9],p95:times[18],max:times[19]});
}
