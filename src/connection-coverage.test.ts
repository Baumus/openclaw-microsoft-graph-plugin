import { expect, it } from "vitest";
import { connectionCoverage as check, type SourceEvidence } from "./connection-coverage.js";

const miss = { deterministic: true, exhausted: true, anyHit: false };
const a = { kind: "delta", terminal: true, successMs: 900000, generation: "A", checkpointGeneration: "A" } as const;
const b = { ...a, successMs: 700001 };
it("449: unresolved target to oldest synchronized miss; freshness is exclusive", () => {
  expect(check([], false, 1000000, miss)).toEqual({status:"unavailable",reason:"no_inventory"});
  expect(check([a,{kind:"gap"}], false, 1000000, miss)).toEqual({status:"partial",reason:"incomplete_coverage",oldest:900000});
  expect(check([a,b], true, 1000000, miss)).toEqual({status:"synced",oldest:700001,noMatch:true});
  expect(check([a,b], true, 1000001, miss)).toEqual({status:"stale",reason:"overdue",oldest:700001});
});
it("449: incomplete discovery, fallback and checkpoint drift defeat negative evidence", () => {
  expect(check([a,b], false, 1000000, miss)).toEqual({status:"partial",reason:"incomplete_coverage",oldest:700001});
  const gaps: SourceEvidence[] = [{kind:"children"},{kind:"gap"},{...b,terminal:false},
    {...b,checkpointGeneration:"older"},{...b,successMs:1000001}];
  for (const x of gaps) expect(check([a,x], true, 1000000, miss)).toEqual({status:"partial",reason:"incomplete_coverage",oldest:900000});
});
it("449: previous hit, remaining pages and fuzzy ranking cannot certify a miss", () => {
  for (const q of [{anyHit:true},{exhausted:false},{deterministic:false}])
    expect(check([a,b],true,1000000,{...miss,...q})).toEqual({status:"synced",oldest:700001});
});

it("449: gaps cannot hide later valid times or turn overdue contributions into proof", () => {
  expect(check([a],true,1200000,miss)).toEqual({status:"stale",reason:"overdue",oldest:900000});
  expect(check([{kind:"gap"},a,b],false,1200000,miss)).toEqual({
    status:"partial",reason:"incomplete_coverage",oldest:700001
  });
  for (const input of [[{kind:"children"}], [{...a,terminal:false}], [{...a,successMs:1200001}]] as const)
    expect(check(input,true,1200000,miss)).toEqual({status:"partial",reason:"incomplete_coverage"});
  expect(check([a],true,NaN,miss)).toEqual({status:"partial",reason:"incomplete_coverage"});
});
