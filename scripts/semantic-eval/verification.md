# Verification decision — #254 / #212

Base ea4e5eb; serial reference with measurement fixture only:
f5a52091f510a40dee7f967fae349557802c5133. No new permission, provider
endpoint, ranking, persistent state or opt-in.

## Dependency map

* Account, session, policy, authorized root and instruction gates, then
  token and storage binding precede catalog use. With a catalog, first
  check the anchor; then resolve each pin and requested scope in order.
  On the #251 shape this costs four serial GETs: root → Links → Shared
  alias → pinned target. A failed preflight must not start a live walk.
* The encrypted, authorized snapshot, route coverage, freshness, scoped
  candidate selection and rank/cursor validation precede **all** hit GETs.
  Never reuse a preflight across ranking. Never speculate about the
  identity of a parent or follow an unverified alias.
* Verify at most six hits at a time (default five plus lookahead). Join
  only simultaneous ancestor GETs inside this wave by exact logical prefix,
  stage, physical URL and projection. Delete on settlement. Each caller
  validates the full route; every leaf is a distinct live read with the
  original identity, parent, kind, version, name and timestamp checks.
  A direct folder/file costs two dependent GETs; remote hits with
  Links/Shared/folder/file still cost five, hence **nine** total rounds
  instead of six for a mixed wave. Larger pages require additional waves.
* Keep the original operation signal, deadlines and GET retry policy
  (two retries maximum; excessive Retry-After not retried). Guard each
  transport attempt, including descent and retries. Drain in-flight work
  before releasing the lock. A failed member invalidates the page including
  its cursor. Discovery verification failures suppress recursive fallback;
  deterministic misses can still use the independently gated live route.
  Preserve input order independent of settlement order, and recheck the
  generation, permissions, readiness and freshness before disclosure.
  The installed probe times the whole wave once, not the sum of its lanes.

## Network-only comparison (model, **not** wall-time evidence)

Warm mock fixture: one nested pin, six direct files in the same folder,
including the next unseen hit. One request per HTTP envelope except the
hypothetical batch. Peak is concurrent envelopes. Values are nearest-rank
p95 in ms over 20 synthetic schedules, excluding CPU, storage and inference.

| Choice | Serial rounds | HTTP | GETs | Peak | 20 | 50 | 100 | jitter |
|---|---:|---:|---:|---:|---:|---:|---:|---:|
| Serial | 16 | 16 | 16 | 1 | 320 | 800 | 1600 | 853 |
| Six lanes only | 6 | 16 | 16 | 6 | 120 | 300 | 600 | 405 |
| Six lanes + join (selected) | 6 | 11 | 11 | 6 | 120 | 300 | 600 | 388 |
| Join + eligible leaf batch | 6 | 6 | 11 | 1 | 120 | 300 | 600 | 366 |

To reproduce the model, number envelopes in dispatch order starting at 1.
For sample s=0..19, delay n by 10 + ((31s + 43n) mod 81) ms for jitter.
Sum four serial reads then either twelve serial reads, the slowest of
six parent→leaf pairs (dispatch children as parents finish), one shared
parent plus the slowest of six leaves, or a parent and a single envelope.
Take sorted entry 19 (one-based). Distinct parent folders reduce sharing.

A JSON batch of six sibling GETs (below 20, same scope) saves envelopes,
not a dependency round at fixed latency. Reject for now: replacing direct
GETs with POST requires new subresponse correlation, partial failure and
per-member throttling handling; cannot batch a child before validating
its parent. No batch parser ships. Tests inject missing, malformed and
duplicate bodies, reversed completions, mixed status codes, Retry-After,
timeout cancellation, session loss and revocation at the independent GET
boundary. A batch-shaped object is not valid item metadata.

## Reproduction and limits

Run separately at the serial reference and candidate, in a disposable
environment (no inherited credentials; set HOME, OPENCLAW_HOME,
OPENCLAW_STATE_DIR and OPENCLAW_CONFIG_PATH to temporary locations):

```sh
npm ci --ignore-scripts --offline --no-audit --no-fund
GRAPH_VERIFY_BENCH=1 flock /tmp/phase5-bench.lock npm test -- src/onedrive-catalog-search.integration.test.ts -t 'measures warm verification'
npm test -- src/onedrive-catalog-search.integration.test.ts scripts/semantic-eval/phase5.test.mjs
```

The opt-in test records elapsed time through the registered tool on a
small encrypted fixture with stubbed embeddings. It does not evaluate
retrieval quality or qualify the installed 10k gate.

Measured on Linux, 20 warm samples per profile, p95 milliseconds:
serial f5a5209 → candidate 2449f5e: 20 ms 404 → 172;
50 ms 851 → 352; 100 ms 1646 → 648; jitter 895 → 422.
Observed requests 16 → 11, peak 1 → 6. Candidate suite: 1764 passed,
32 skipped. Typecheck, build, metadata check, validation, packaging,
include smoke and inspector passed. Independent integrated review pending.

Rollback: revert 2449f5e (runtime and probe together); the reference
fixture is inert by default. No migration or catalog purge required.
