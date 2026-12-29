import { expect, it } from "vitest";
import { connectionCoverage as check, type SourceEvidence } from "./connection-coverage.js";

const miss = { deterministic: true, exhausted: true, anyHit: false };
const a = { kind: "delta", terminal: true, successMs: 900000, generation: "A", checkpointGeneration: "A" } as const;
const b = { ...a, successMs: 700001 };
it("449: unresolved target to oldest synchronized miss; freshness is exclusive", () => {
  expect(check([], false, 1000000, miss)).toEqual({status:"unavailable"});
  expect(check([a,{kind:"gap"}], false, 1000000, miss)).toEqual({status:"partial"});
  expect(check([a,b], true, 1000000, miss)).toEqual({status:"synced",oldest:700001,noMatch:true});
  expect(check([a,b], true, 1000001, miss)).toEqual({status:"stale"});
});
it("449: incomplete discovery, fallback and checkpoint drift defeat negative evidence", () => {
  expect(check([a,b], false, 1000000, miss)).toEqual({status:"partial"});
  const gaps: SourceEvidence[] = [{kind:"children"},{kind:"gap"},{...b,terminal:false},
    {...b,checkpointGeneration:"older"},{...b,successMs:1000001}];
  for (const x of gaps) expect(check([a,x], true, 1000000, miss)).toEqual({status:"partial"});
});
it("449: previous hit, remaining pages and fuzzy ranking cannot certify a miss", () => {
  for (const q of [{anyHit:true},{exhausted:false},{deterministic:false}])
    expect(check([a,b],true,1000000,{...miss,...q})).toEqual({status:"synced",oldest:700001});
});
