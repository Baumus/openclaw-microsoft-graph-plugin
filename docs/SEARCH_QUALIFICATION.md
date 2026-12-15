# OneDrive search qualification (#222)

These are offline measurements on synthetic data, not service guarantees.
The [historical oracle](SEARCH_ORACLE.md) describes the pre-reconciliation
implementation. Compare both historical and current live traversal.

## Reproduce on the exact candidate

Use a disposable checkout with locked dependencies already installed,
Git, tar and the local #213 production base object. Set
`MS_GRAPH_SEMANTIC_PYTHON` and `MS_GRAPH_SEMANTIC_MODEL` to absolute paths
for the pre-provisioned pinned offline worker from the
[operator guide](SEARCH_OPERATIONS.md). No account or downloads needed.
Run from the repository root in a fresh shell:

```sh
set -eu
umask 077
export OPENCLAW_STATE_DIR="$(mktemp -d)"
export GIT_NO_LAZY_FETCH=1
unset SEARCH_222_MODE SEARCH_222_REAL SEARCH_222_HISTORY SEARCH_222_BENCH
git rev-parse HEAD
git status --short
node -v
git cat-file -e '1ea88bdd812a2c7fd0994c725a544937f92e2220^{commit}'
bench=src/onedrive-search-benchmark.test.ts
run() { node_modules/.bin/vitest run --maxWorkers=1 "$bench" "$@"; }
node_modules/.bin/vitest run src/onedrive-search-oracle.test.ts
node scripts/semantic-eval/score.mjs --verify
SEARCH_222_HISTORY=1 SEARCH_222_BENCH=1 run -t 'measures historical public deep-hit cost'
run
: "${MS_GRAPH_SEMANTIC_PYTHON:?}" "${MS_GRAPH_SEMANTIC_MODEL:?}"
SEARCH_222_REAL=1 run -t 'frozen oracle|real offline public hybrid|real installed'
for mode in live catalog semantic; do
  SEARCH_222_REAL=1 SEARCH_222_MODE="$mode" SEARCH_222_BENCH=1 run -t 'compares public deep-hit cost'
done
```

Record aggregate JSON and failures, not raw traces. History extracts pinned
source into a temporary directory, using candidate dependencies and the
same Graph and credential mocks. Both runtimes drain the automatic root
query Atlas-14.txt (seed 21301, index 19), using rootLabel on the old API
and location today. Each timing mode runs 20 repetitions at 1 ms per mocked
request. History has no catalog refresh or store. It must reproduce 31
requests; duplicate aliases and incomplete coverage are reported, not accepted
for the candidate. Compare firstPageGraph separately from total graph. Warm
totals must improve on both history and current live. Each filtered catalog
or semantic run also measures live and checks every paired request total. Do not discard
additional suggestion pages or treat a failed comparison as a pass.

Without REAL, synthetic vectors isolate overhead. REAL uses production local
inference for the frozen tree and scoped replay, held-out scoring, installed
smoke and semantic timing. Cold falls back to live, refresh builds 63 vectors,
warm embeds only the query. A semantic suggestion never proves completeness.
Use the [held-out scorer](../scripts/semantic-eval/README.md) for quality.

The reference replay and standalone Python memory sample below predate this
harness update. The local model cross-check and deep-hit comparison are
new offline measurements with mocked Graph traffic and sockets blocked.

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
The first hybrid query including vector construction took 3,665.42 ms.
The next 47 queries took 1,897.29 / 2,044.47 ms p50/p95.
The separate standard registration smoke
used 11 Graph requests (two children requests) fresh and five (no children
requests) warm, at 5,592.43 and 2,940.51 ms respectively. These last two
values are individual observations, not percentiles. Local inference can
dominate wall time even when the catalog reduces Graph traffic.

## Deep-hit comparison

Each cell is p50 / p95 over 20 runs per mode. Graph includes Delta. Calls
count all agent pages; first and deep are the call numbers of the first
verified match and the nested target respectively. Bytes are fixture store
file sizes. RSS samples are cumulative within each mode as described above.

| Stage | ms | Calls | First | Deep | First page Graph | Total Graph | Delta | Bytes | Node RSS KiB |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| historical | 64.71 / 81.84 | 2 / 2 | 1 / 1 | 1 / 1 | 25 / 25 | 31 / 31 | 0 / 0 | 0 / 0 | 280524 / 282828 |
| live | 72.02 / 85.52 | 2 / 2 | 1 / 1 | 1 / 1 | 23 / 23 | 35 / 35 | 0 / 0 | 0 / 0 | 251340 / 255692 |
| live (catalog control) | 70.1 / 135.6 | 2 / 2 | 1 / 1 | 1 / 1 | 23 / 23 | 35 / 35 | 0 / 0 | 0 / 0 | 255516 / 256796 |
| cold | 211.3 / 284.93 | 2 / 2 | 1 / 1 | 1 / 1 | 46 / 46 | 58 / 58 | 4 / 4 | 20480 / 20480 | 264348 / 270708 |
| refresh | 142.61 / 216.83 | 1 / 1 | 1 / 1 | 1 / 1 | 31 / 31 | 31 / 31 | 2 / 2 | 40960 / 40960 | 264348 / 271092 |
| warm | 70.68 / 95.28 | 1 / 1 | 1 / 1 | 1 / 1 | 29 / 29 | 29 / 29 | 0 / 0 | 40960 / 40960 | 267252 / 271092 |
| live (semantic control) | 73.38 / 84.67 | 2 / 2 | 1 / 1 | 1 / 1 | 23 / 23 | 35 / 35 | 0 / 0 | 0 / 0 | 251672 / 256536 |
| realHybrid-cold | 194.76 / 253.84 | 2 / 2 | 1 / 1 | 1 / 1 | 46 / 46 | 58 / 58 | 4 / 4 | 20480 / 20480 | 267448 / 267448 |
| realHybrid-refresh | 4239.02 / 4519.26 | 1 / 1 | 1 / 1 | 1 / 1 | 31 / 31 | 31 / 31 | 2 / 2 | 200704 / 200704 | 267448 / 267448 |
| realHybrid-warm | 1997.71 / 2241.49 | 1 / 1 | 1 / 1 | 1 / 1 | 29 / 29 | 29 / 29 | 0 / 0 | 200704 / 200704 | 267448 / 267448 |

The historical run returned three distinct identities and two duplicates
with incomplete coverage. Warm searches used 29 requests in total versus
31 historically and 35 for current live traversal. The first page alone
cost more (29 versus 25 and 23), but avoided a second tool call. Both
controls ran in the same process as their corresponding candidate mode.
These are request savings, not a latency improvement guarantee. Even an
exact name incurs local inference before unrelated suggestions are removed.

## Local verification

Run all **ten** [CONTRIBUTING](../CONTRIBUTING.md) gates separately on the
same candidate with the benchmark flags unset. Earlier nine-check reports
omitted the standalone plugin build and cannot establish this result.

```sh
set -e
npm test
npm run typecheck
npm run build
npm run plugin:build
npm run plugin:build:check
npm run plugin:validate
npm run package:check
node scripts/check-include-save.mjs
npx --no-install clawhub package validate .
git diff --check
```

Inspect any generated manifest diff. Record skips, failures and missing
prerequisites as gaps. No live tenant coverage is implied.
