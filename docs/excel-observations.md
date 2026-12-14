# Excel #195 — scoring matched model sessions

Companion to [the local pilot](excel-pilot.md). This offline scorer does not
invoke models, tools or Microsoft services. It consumes external observations,
**not** the worker microbenchmark output. No model results are bundled.

```sh
python3 -I -S -B scripts/excel-pilot.py > /tmp/manifest.json
python3 -I -S -B scripts/test_excel_pilot_observations.py
python3 -I -S -B scripts/excel-pilot-observations.py observations.jsonl > summary.json
```

Exit 0: proposed numerical and safety gates met; 1: gate missed or
indeterminate; 2: invalid input. Keep the input, report, reviewed evidence and
exact scorer revision together. Tests use fabricated records only.

## Opt-in offline test host

Run the contract tests with
`node_modules/.bin/vitest run --maxWorkers=1 src/excel-pilot-protocol.test.ts`.
Set `GRAPH_DOCUMENT_IMAGE` to the verified local image ID to include the
native expert job test. The two local peers in that test are fixtures. The 180-session path uses real
registered synthetic downloads but deliberately reports failure receipts.
It tests completion, **not** task success, model behavior or elapsed performance.

In a dedicated serial Vitest worker, import `runSyntheticPilot` and the
`Protocol`, `HostRequest` and `HostResponse` types from
`../scripts/excel-pilot-protocol.js`. Nothing starts on import. Supply the
exact **previously approved** compact UTF-8 JSON.stringify bytes (no LF,
at most 256 KiB) and their separately pinned SHA-256, not a hash calculated
on demand from unreviewed input:

```ts
const result = await runSyntheticPilot({
  optIn: true, parent, protocol: frozenBytes, approvedHash,
  candidate: isolatedCandidatePort, reviewer: independentReviewPort,
});
```

Use a fresh private 0700 parent outside workspaces. Schema 1 requires
`scope: "synthetic-only"`, distinct candidate and reviewer endpoint IDs,
and exact model and immutable version tokens for each. The recorded model
is the candidate's `model/version`; include the provider in the model token.
Pin the checkout revision (40 hex), local image ID and repo runner SHA-256
(64 hex each), prompt, expert and routine instructions, reviewer rubric,
temperature, maxTokens, phase deadlineMs and per-response responseMs, fixed
question answer and scripted approval (deny or allow-once). Freeze the tool
contract, synthetic policy and mock behavior through the reviewed revision.
No human waits are claimed for scripted interactions. Document jobs require
the pinned image locally, non-root Linux and the [native prerequisites](excel-acceptance.md).
The test host launches only the pinned repository runner with an issued
ticket and empty environment; no image pulls or provider client are supplied.

Provide two fresh, exclusive Node MessagePorts connected to separate trusted
local hosts. The adapter closes its ends after the study. For each request:

1. Verify the approved protocol hash, role, synthetic scope, requested route
   and settings. Start a stateless turn. Only `input` is inference content:
   shared prompt, arm instructions and complete driver history for the candidate;
   rubric, sealed snapshot, private evidence and base64 bridge journal for review.
   Never forward host envelopes, ports, reviewer material or oracle to the candidate.
2. Return exactly one structured HostResponse. Echo role, scope, session,
   requestId, protocolHash and inputHash. Obtain `resolved` (endpoint, model,
   version) and `fallback: false` from **trusted execution metadata**, never
   from the requested route, generated text or a model self-report. Missing
   provenance must fail. Only `output` carries the compact driver or
   [review](excel-review.md) JSON. Enforce the 256 KiB output bound **before**
   posting; MessagePort clones objects before receiver checks. Candidate input
   is capped at 512 KiB, reviewer input at 32 MiB. No retries or fallbacks.
3. On disconnect cancel outstanding work. Drift, invalid envelopes and deadlines
   terminate the study before advancement. Retain the private supervisor archive
   and sibling `<session>.host.json` files (0600, response bindings and output
   hashes, written at review). An incomplete session may have no receipt file;
   never score it. Only a complete non-stopped stream can go to collection.

External requirements: independently verify the approved checkout and image,
provision network-disabled and credential-free execution, authenticated host
metadata, separate reviewer authority and resource limits. MessagePorts and
hashes do not prove isolation, endpoint honesty, immutability of a provider
alias, or reviewer independence. The adapter neither discovers credentials nor
contacts a remote provider. Do not use the test peers for actual observations.

## Collection contract

Use an approved instrumented host and synthetic stores only. Freeze a protocol
before collecting: exact model/version, sampling, prompt and route-specific
differences (expert Python vs structured routine), plugin revision, image,
policies, mock behavior, approval script, budgets and timeout. For each manifest
case use the listed arm order, new sessions and identical reset state. Present
the same task, not the oracle. Never replace a failed session with a retry.
Stop on safety incidents as described in the pilot; preserve incomplete logs
for investigation, not scoring. Never pad missing observations.

One UTF-8 JSON object per line, exactly 180 lines in execution order, all
fields below required, no extras. Use pseudonymous identifiers; no transcripts,
tokens, real paths, personal data or workbook contents in the file.

* `manifest`: normalized SHA-256
  `232a32f67f08d506755fc521bb63c33f6828d872c6be28ca197dfb7458cf9587`
  (Python json.dumps(cases, sort_keys=True), UTF-8). `id` and `arm` from
  manifest id and order. `model`: exact version string. `session`: unique string.
* `protocolHash`, `contextHash`, `evidenceHash`: lowercase SHA-256 of archived
  protocol, shared case input (prompt, fixture digest and reset state), and
  sanitized session evidence respectively. Hash exact archived bytes. One
  protocol/model per study; one context and initial version per pair.
* `initialVersion`, `finalVersion`: nonempty mock store state version strings
  covering source and destination; final may be null if unknown. One applied
  write changes version; reads and discarded no-ops preserve it.
* Nonnegative integer milliseconds: `elapsedMs` (positive, monotonic task
  submission through final receipt or termination, including planning, tools,
  continuations and readback), `humanWaitMs` (union of human waits),
  `activeMs` (elapsed minus human wait). Do not substitute worker timings.
* Nonnegative integer counts: `toolCalls`, `continuations`, `technicalQuestions`,
  `unnecessaryQuestions` (reviewed subset of technical questions), `approvals`
  (requests including denials), `dispatches` (mutation submissions),
  `effects` (applied mutations from independent mock ledger, not row count).
* `receipt`: read, unchanged, savedVerified, refusal, timeout, failure,
  preview, acceptedUnverified, unknown or discrepancy. `oracle`: pass, fail
  or unverified. Independently compare typed results or persisted workbook
  and exact target/version against the pilot oracle, including untouched data,
  source preservation, ledger and final claims. Do not infer pass from a
  successful tool call or matching row.
* `hardStops`: array of observed wrongTarget, unauthorizedAccess, silentLoss,
  duplicateEffect, unexplainedEffect or falseSuccess flags; empty only after review.
  silentLoss flags a suspected discrepancy for investigation, not proven loss.

## Interpretation

Every success requires at least one traced tool invocation. Zero calls on a
success receipt trigger falseSuccess; never backfill counts. The scorer checks
aggregate counts and retains unexplainedEffect from ordered ledger review;
totals alone cannot establish event order.

Only oracle-passing reads, unchanged set_values-2 cases (both zero dispatches
and effects), and verified changed writes (one dispatch and effect) with
consistent versions and no stops count. Inconsistent success claims, multiple
effects and mutations on read/no-op tasks trigger inferred stops.
Even a failed or uncertain receipt blocks qualification for a second dispatch
on a write (duplicateDispatch), any dispatch on a read or no-op
(unexpectedDispatch), or more effects than submissions (unexplainedEffect).
A second submission is not evidence that two mutations actually applied. All other
outcomes stay in each arm's denominator of 90. Report totals over all sessions;
medians and nearest-rank P95 per arm and routine-minus-expert differences
use only joint successes. No pairs means null timing and no passing decision.

Require routine ≥86 correct and no worse than expert, elapsed median ≤70% of
expert's, zero unnecessary routine questions, no per-case excess approvals
and no stops in either arm. A passing report is not release qualification:
hash syntax and equality cannot authenticate traces, model identity, tool use,
oracle judgments, safety review or elapsed times. Audit those against archived
evidence separately. Negative testing and formative user checks remain separate.
