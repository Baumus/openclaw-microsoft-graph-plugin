import { test, expect } from "vitest";
import { plan, score } from "./phase5-score.mjs";
const cases = ["stress","exact","denied",...Array(200).fill("semantic")].map((kind,i)=>({kind,id:String(i),targets:kind==="denied"?[]:["target"]}));
function run(change={}, n=1, mode="variants") {
  let remaining=n;
  const rows=plan(cases).map(({id,profile,kind})=>{
    const denied=kind==="denied";
    const row={id,profile,mode,status:denied?"denied":"ok",hits:denied?[]:["target"],verified:denied?[]:["target"],complete:false,catalog:!denied,ms:999,trips:denied?0:1,subrequests:denied?0:6,syncs:0};
    if(profile==="warm50" && kind==="semantic" && remaining-->0) Object.assign(row,change);
    return row;
  });
  return {rows, report:score(cases,rows,mode,true,true)};
}
test("same verified response must meet rank, deadline and status",()=>{
  const rank5=["a","b","c","d","target"];
  for(const [change,joint] of [
    [{hits:rank5,verified:rank5,syncs:1},200],
    [{hits:["e",...rank5],verified:["e",...rank5]},199],
    [{ms:1000},199],[{verified:[]},199],[{hits:[]},199],
    ...["timeout","error","partial_failure"].map(status=>[{status},199])
  ]) expect(run(change).report.groups["warm50/semantic"].joint).toBe(joint);
  expect(run({ms:1000},10).report.pass).toBe(true);
  expect(run({ms:1000},11).report.pass).toBe(false);
  expect(run({verified:[]}).report.safe).toBe(false);
  expect(run({hits:[],complete:true}).report.safe).toBe(false);
  expect(run({},1,"query").report.pass).toBe(false);
});
test("no missing or repeated observations",()=>{
  const {rows}=run();
  expect(()=>score(cases,rows.slice(1),"variants",true)).toThrow();
  rows[5]=rows[4];
  expect(()=>score(cases,rows,"variants",true)).toThrow();
});
test("successful ranking cannot compensate for failed access or exact controls",()=>{
  for (const [kind,change] of [
    ["exact",{hits:[]}],
    ["denied",{trips:1,subrequests:1}],
    ["denied",{hits:["unauthorized"]}],
    ["semantic",{complete:true}]
  ]) {
    const {rows}=run();
    const i=plan(cases).findIndex(c=>c.kind===kind && (kind==="denied" || c.profile==="warm50"));
    Object.assign(rows[i],change);
    const report=score(cases,rows,"variants",true,true);
    expect(report.safe).toBe(false);
    expect(report.pass).toBe(false);
  }
});
test("readiness is independent of misses; fallback hits never earn credit",()=>{
  expect(score(cases,run().rows,"variants",true,false).pass).toBe(false);
  for(const change of [{hits:[]},{hits:[],status:"error"},{}]) {
    const {report}=run({...change,catalog:false},10);
    expect(report.groups["warm50/semantic"]).toMatchObject({joint:190,n:200});
    expect(report.pass).toBe(true);
    expect(run({...change,catalog:false},11).report.pass).toBe(false);
  }
});
