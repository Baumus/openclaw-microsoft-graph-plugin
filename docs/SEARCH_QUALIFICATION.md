# OneDrive search qualification (#222)

These are offline measurements on synthetic data, not service guarantees.
The [historical oracle](SEARCH_ORACLE.md) describes the pre-reconciliation
implementation. The performance comparator here is **current live traversal**
with the catalog off, not the historical runtime. No account is needed.

## Reproduce

After `npm ci`, use an isolated test state and the pinned local Python
environment and model from the [operator guide](SEARCH_OPERATIONS.md).
Set `MS_GRAPH_SEMANTIC_PYTHON` and `MS_GRAPH_SEMANTIC_MODEL` to absolute
paths before the real run. Do not use production settings.

```sh
export OPENCLAW_STATE_DIR="$(mktemp -d)"
node_modules/.bin/vitest run src/onedrive-search-oracle.test.ts
node scripts/semantic-eval/score.mjs --verify
SEARCH_222_REAL=1 SEARCH_222_BENCH=1 node_modules/.bin/vitest run --maxWorkers=1 src/onedrive-search-benchmark.test.ts
for mode in live catalog semantic; do
  SEARCH_222_MODE="$mode" SEARCH_222_BENCH=1 node_modules/.bin/vitest run src/onedrive-search-benchmark.test.ts -t 'compares public deep-hit cost' || exit 1
done
```

The timing loop uses seed 21301, 20 repetitions and a 1 ms simulated
request delay. Mock hybrid isolates retrieval overhead; it does not measure
inference. Use the independent [held-out scorer](../scripts/semantic-eval/README.md)
for ranking quality. A semantic suggestion never proves completeness.

## Reference replay

Linux, Node 26.14.0. All seven oracle tests passed. The root listing reached
five distinct folder identities. The delayed full-text index returned no
match before refresh and one afterwards. Traversing the index is not evidence
that the file does not exist.

The location and legacy root searches each reached 63/63 identities in
seven calls (50 Graph attempts); scoped traversal reached 40/40 in four
calls (24 attempts). All three returned zero duplicate identities. Root
exact search reached six identities in two calls (35 attempts). Nested
metadata lookup took one call and five attempts.

## Memory boundaries

Use separate invocations per mode for Node peak RSS. The high-water mark
includes the test runner and previous stages of the same process, not the
Python child. Do not subtract stage readings or sum independent peaks.
A separate Linux process running the production Python worker on the single
synthetic input `launch checklist` produced a 384-dimensional vector and
peaked at 691,352 KiB (RUSAGE_CHILDREN in a fresh parent). This includes
model loading, not just vector storage, and is not a bound for larger batches.

## Local model cross-check

In the combined replay with the real worker, hybrid Recall@5 was 1.0 and
MRR@10 was 0.89375, versus 0 and 0 for lexical retrieval on the deliberately
non-overlapping paraphrases. Neither method returned a denied hit. These
figures describe this challenge set, not typical user queries. The hybrid ranker placed a hard negative first on
seven paraphrases despite perfect top-five recall. Both methods ranked
all four exact targets first. Verify the selected path before using a match.
The first hybrid query including vector construction took 3,703.12 ms.
The next 47 queries took 1,866.36 / 2,268.57 ms p50/p95.
The separate standard registration smoke
used 11 Graph requests (two children requests) fresh and five (no children
requests) warm, at 4,692.67 and 2,182.73 ms respectively. These last two
values are individual observations, not percentiles. Local inference can
dominate wall time even when the catalog reduces Graph traffic.

## Deep-hit comparison

Each cell is p50 / p95 over 20 runs per mode. Graph includes Delta. Calls
count all agent pages; first and deep are the call numbers of the first
verified match and the nested target respectively. Bytes are fixture store
file sizes. RSS samples are cumulative within each mode as described above.

| Stage | ms | Calls | First | Deep | Graph | Delta | Bytes | Node RSS KiB |
|---|---:|---:|---:|---:|---:|---:|---:|---:|
| live | 72.03 / 89.92 | 2 / 2 | 1 / 1 | 1 / 1 | 35 / 35 | 0 / 0 | 0 / 0 | 254868 / 256660 |
| cold | 178.71 / 223.14 | 2 / 2 | 1 / 1 | 1 / 1 | 58 / 58 | 4 / 4 | 20480 / 20480 | 272920 / 277272 |
| refresh | 116.7 / 142.68 | 1 / 1 | 1 / 1 | 1 / 1 | 31 / 31 | 2 / 2 | 40960 / 40960 | 273304 / 277528 |
| warm | 61.99 / 77.72 | 1 / 1 | 1 / 1 | 1 / 1 | 29 / 29 | 0 / 0 | 40960 / 40960 | 273304 / 277528 |
| mockHybrid-cold | 170.4 / 260.26 | 2 / 2 | 1 / 1 | 1 / 1 | 58 / 58 | 4 / 4 | 20480 / 20480 | 277188 / 282948 |
| mockHybrid-refresh | 136.98 / 176.18 | 1 / 1 | 1 / 1 | 1 / 1 | 31 / 31 | 2 / 2 | 200704 / 200704 | 277316 / 283076 |
| mockHybrid-warm | 75.44 / 92.67 | 1 / 1 | 1 / 1 | 1 / 1 | 29 / 29 | 0 / 0 | 200704 / 200704 | 277316 / 283076 |

## Local verification

All nine CONTRIBUTING checks passed: npm test (two workers, 1,642 passed,
27 skipped), typecheck, build, plugin:build:check, plugin:validate,
package:check, check-include-save, ClawHub package validation and Git
whitespace checks. The separate offline benchmark with both opt-in gates
enabled passed all 16 tests. These runs do not establish live tenant coverage.
