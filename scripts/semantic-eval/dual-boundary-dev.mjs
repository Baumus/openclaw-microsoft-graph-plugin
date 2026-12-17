import {runtimeDigest} from '../../src/onedrive-semantic-integrity.ts';
import {mkdtempSync,openSync,closeSync,writeSync,ftruncateSync,rmSync} from 'node:fs';
import {tmpdir} from 'node:os';
import {join} from 'node:path';
import assert from 'node:assert/strict';
const dir=mkdtempSync(join(tmpdir(),'split-test-'));
const fd=openSync(join(dir,'model_quantized.onnx'),'wx');
const size=278647662,cut=180<<20;
const check=lane=>runtimeDigest(dir,AbortSignal.timeout(10000),lane);
try{
 ftruncateSync(fd,size);
 const base=[await check(0),await check(2)];
 for(const pos of [0,cut-1,cut,size-1]){
   writeSync(fd,Buffer.from([1]),0,1,pos);
   assert.equal((await check(0))!==base[0],pos<cut);
   assert.equal((await check(2))!==base[1],pos>=cut);
   writeSync(fd,Buffer.from([0]),0,1,pos);
 }
 for(const delta of [-1,1]){
   ftruncateSync(fd,size+delta);
   for(const lane of [0,2])await assert.rejects(check(lane));
 }
 console.log('Boundary and size checks passed');
}finally{closeSync(fd);rmSync(dir,{recursive:true})}
