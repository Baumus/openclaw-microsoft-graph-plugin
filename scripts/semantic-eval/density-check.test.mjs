import { test } from "node:test";
import assert from "node:assert/strict";
import { check } from "./density-check.mjs";

const start = 'shortlist 0 20 50 {"outside":1,"belowFive":29,"retained":50,"promoted":0,"demoted":0}';
const lines = [start];
for (const kind of ["dictionary","fused"])
  for (const fraction of [0,.25,.5,.75,1])
    for (const factor of [0,.25,.5,1,2])
      lines.push(`e5base-${kind}-title${fraction} ${factor} 24 60 {"outside":1,"belowFive":18,"retained":49,"promoted":11,"demoted":1}`);
const log = lines.join("\n");
test("complete dual sweep", () => assert.equal(check(log).size,51));
test("missing and duplicate variants", () => {
  assert.throws(() => check(lines.slice(0,-1).join("\n")));
  assert.throws(() => check(log+"\n"+lines[1]));
});
test("reject impossible ranks, inconsistent totals and shifted candidate coverage", () => {
  for (const changed of [log.replace("24 60","61 60"),log.replace("24 60","24 59"),
    log.replace('"outside":1,"belowFive":18','"outside":2,"belowFive":17'),
    log.replace('"retained":49','"retained":48')])
    assert.throws(() => check(changed));
});
