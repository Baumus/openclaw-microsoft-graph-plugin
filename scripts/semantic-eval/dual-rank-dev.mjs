// Cost only: no relevance, model, verification, persistence or network.
import assert from "node:assert/strict";
import {rankDual} from "../../src/onedrive-dual-vector.ts";
const hits = Array.from({length:10000}, (_,i)=>({i,score:i===0?0:Infinity}));
const bytes = Buffer.alloc(hits.length*1536);
let seed = 12345;
for(let i=0;i<bytes.length;i+=2){
  seed=(Math.imul(seed,1664525)+1013904223)>>>0;
  bytes.writeInt16LE((seed>>>21)-1024,i);
}
const rows = new Map(hits.map(({i})=>[i,new Int8Array(bytes.buffer,bytes.byteOffset+i*1536,1536)]));
const times=[];
for(let j=0;j<25;j++){
  const q=Array.from({length:768},(_,i)=>Number(i===j));
  const start=performance.now();
  const result=rankDual(hits,rows,q);
  if(j>=5)times.push(performance.now()-start);
  assert.equal(result.length,hits.length);
  assert.equal(result[0],hits[0]);
  assert.equal(new Set(result).size,hits.length);
}
times.sort((a,b)=>a-b);
console.log({node:process.version,n:times.length,p50ms:times[9],p95ms:times[18],maxms:times[19]});
