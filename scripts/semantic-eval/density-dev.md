# Development density screen (#255)

Not a gate. Never load a qualification split here. Keep the 40 original
development queries and add 40 hand-authored DE/EN development examples
(query | immediate folder | filename stem), 120 Cartesian distractors,
the four control files and 9,796 numbered archive files. The archive
controls remain in the candidate pool, not the semantic denominator.

Use the verified static runtime and, optionally, the earlier paired runtime
with MiniLM and ONNX Runtime. For E5 pass a third directory with the
#252 model as model.onnx and tokenizer.json compacted by compare-probe.mjs
after verifying the upstream pins. From the repository root:

    node scripts/semantic-eval/density-dev.mjs "$static" "$paired"
    node scripts/semantic-eval/density-dev.mjs "$static" "$paired" "$e5"

Output pairs are Hit@1 and Hit@5 counts, original then extra. Static
rows vary folder weight w. Contextual rows give contextual share, folder
weight, dictionary multiplier and both count pairs. Folder similarity is
additive, not concatenation. Score each item independently; no normalization
using competing files. Quantization uses JS rounding. No lexical promotion,
Graph verification, persistent index, restart or authorization measurement.
The time includes repeated process startup, not the installed rebuild cost.
Do not compare concurrent timings or infer installed latency.

Static with dictionary, folder weights 0 / .15 / .30 / .50: 63 / 62 / 63 /
59 top-five hits out of 80. Do not add a separate folder vector on this
evidence alone.

With words instead of the paired directory (no E5 argument), add the
mean of each query word's best nonnegative title-word cosine. Use up to
12 unique letter sequences of length >=3 per input. Weights .25 / .5 /
1 / 2 yielded 62 / 63 / 61 / 58 top-five hits. No improvement over the
static baseline. This is a synthetic-only word pool, not a shipping cache.

## Additional development results

Replace the paired directory with clean for a fixed DE/EN function-word
filter on the embedded query (not the dictionary input), coverage for
the harmonic mean of both directions of the words screen, or diagnose
for development-only target ranks. Clean: 63/63/64/61 at the same
folder weights. Coverage: 62/63/62/60 at the same word weights.
All 17 baseline misses ranked below fifth before thresholding, and
all had sufficient scores for admission. Lowering the floor cannot
recover those top-five hits.

MiniLM with dictionary, no folder, half contextual: 25/33 and 30/34
(first/top-five), i.e. 55/67 of 80, tying the best MiniLM top-five
count. E5 Small at .75 contextual, .25 folder, no dictionary: 22/31
and 27/37, i.e. 49/68 of 80. E5 prefixes query and passage separately.
The 16 mixtures per encoder are exploratory, not independent evidence.
Neither justifies shipping a larger runtime: even the best observed
top-five result is 85% before verification and latency. No change to
the release decision or product. Future qualification needs fresh cases.

## Shortlist ceiling (development only)

    node scripts/semantic-eval/density-dev.mjs "$static" depth base
    node scripts/semantic-eval/density-dev.mjs "$static" depth rotate

Before thresholding or live verification, static plus dictionary at
K=1/5/10/20/32/50/100 recovers 40/63/69/79/79/79/80 of 80.
Subtracting .05 times the mean log document frequency of title terms
improves this to 46/72/75/79/80/80/80. This may just penalize the
repetitive distractor vocabulary. Replace 160 archive rows with
recombinations of development titles (rotate suffixes by 1 and 17):
33/51/65/73/79/79/80 without penalty, 33/55/69/76/79/79/80 with it.
Only original targets count; recombinations may be ambiguous. These
are correlated stress tests, not independent samples. Reject frequency
alone. Test reranking K=32 locally without expanding live Graph reads.

## Local cross-encoder screen

Use cross-encoder/mmarco-mMiniLMv2-L12-H384-v1 revision
1427fd652930e4ba29e8149678df786c240d8825 (Apache-2.0 metadata).
Place tokenizer.json and onnx/model_quint8_avx2.onnx by basename
in a separate directory; both SHA-256 pins are checked before parsing.

    node scripts/semantic-eval/density-dev.mjs "$static" depth base "$paired" "$cross"
    node scripts/semantic-eval/density-dev.mjs "$static" depth rotate "$paired" "$cross"

Each query forms one dynamic quantization batch of 32 query/title pairs
in static rank order (no frequency penalty). Do not combine queries.
One query per process by default, two intra-op threads. Report tokenization and
inference p50/p95/max excluding startup and all other search costs.
Cross rows are static score multiplier, Hit@1, Hit@5; add the raw
cross-encoder logit to the weighted static score. Not a package test.

Initial runs (four queries/process; same per-query batches, no shared
input ranges between queries) at multipliers 0/5/10/20:
base Hit@5 57/66/69/68, rotate 57/64/66/62. Tokenization plus inference
ms 132/184/237 and 135/169/221 respectively. No combination reached
76/80 even before live verification. Dynamic batch quantization also
allows candidate interactions; do not adopt this in the shipping path.
Append single for independent pair inference or batch folder for
immediate folder plus title (base only; rotation folder names are
artificial). Use one query/process for these higher-cost variants to
stay inside the same CPU ceiling.

Folder context (base): Hit@5 59/66/70/69, ms 160/232/282.
This misses the development threshold even excluding all other costs.

## Shortlist-only E5 Base

Use Xenova/multilingual-e5-base revision
1ec9243030a27d1a115d5c340572074c125b58b2 with tokenizer.json
and onnx/model_quantized.onnx by basename in a separate directory.
The tokenizer has the same SHA-256 as the cross-encoder tokenizer.
The script checks both pins inside the isolated worker.

    node scripts/semantic-eval/density-dev.mjs "$static" depth base "$paired" "$e5base" e5base
    node scripts/semantic-eval/density-dev.mjs "$static" depth rotate "$paired" "$e5base" e5base

Independent forward passes, 16 inputs/process, mean pooling and L2
normalization. Only compute title vectors for the union of static
top-32 lists. This saves experiment time, not an index design. The
query timing excludes model startup, title embeddings, integrity,
storage, verification and ranking. Add the weighted static score to
E5 cosine; rows give static multiplier, Hit@1 and Hit@5 out of 80.

Single-pair cross inference on base: 60/66/71/68 Hit@5 and
244/321/406 ms. E5 Base with asymmetric prefixes gives 73/73/70/68/68
on base and 68/69/63/60/57 on rotate, using 202 and 360 distinct
title strings respectively. Query p50/p95 were 12/19 and 13/22 ms
under concurrent development load. Appending symmetric uses query:
on both sides; appending asymmetric folder or symmetric folder uses
immediate folder context on base or siblings. Report transitions from static
top five; outside counts targets absent from the top 32. Dictionary
rows weight just the translation bonus and numeric penalty, not static
cosine. No changes to the installed ranking.

Asymmetric folder on base: 75/73/70/69/68. Symmetric title-only on
base: 58/68/69/68/67. To avoid a spurious signal from synthetic
rotation directory names when evaluating folder context, use:

    node scripts/semantic-eval/density-dev.mjs "$static" depth siblings "$paired" "$e5base" e5base asymmetric folder

Like rotate, but the first shift inherits the prefix source directory
and the second shift the suffix source directory. The folder string
cannot distinguish the original from all recombinations. Neither profile
is independent acceptance evidence.

### Dual-view development comparison

    for p in base siblings; do
      node scripts/semantic-eval/density-dev.mjs "$static" depth "$p" "$paired" "$e5base" e5base asymmetric dual > "$p-dual.log"
      node scripts/semantic-eval/density-dev.mjs "$static" depth "$p" "$paired" "$e5base" e5base asymmetric dual early-folder > "$p-early.log"
    done
    node scripts/semantic-eval/density-check.mjs base-dual.log siblings-dual.log base-early.log siblings-early.log

Title share is the fraction of E5 similarity from title alone; the rest
uses folder / title. Early-folder adds 0.05 times static folder cosine
before selecting 32 candidates (also affects the fused score but not
dictionary-only weighting). The depth diagnostics preceding shortlist
remain title-based. Compare dictionary rows to isolate admission effects
from score changes; shortlist order can still break ties. The checker
requires one baseline and 50 variants per log, then prints model, weight,
minimum Hit@5 count and per-log counts in argument order. It checks
aggregate transitions, not file provenance or unique query identities.
These are repeated views of the same 80 queries, not independent samples.

### Storage and admission controls

    node scripts/semantic-eval/density-dev.mjs "$static" depth siblings "$paired" "$e5base" e5base asymmetric dual discount-common
    node scripts/semantic-eval/density-dev.mjs "$static" depth siblings "$paired" "$e5base" e5base asymmetric dual baseline compact
    node scripts/semantic-eval/density-dev.mjs "$static" depth siblings "$paired" "$e5base" e5base asymmetric dual baseline all-files

Discount-common subtracts 0.05 times mean log document frequency of
distinct title terms during shortlist selection. Compact averages the two
unit vectors without renormalizing, checks equivalence to the two-dot
score and compares rounding at fixed scales 127 and 32767 on that
baseline shortlist. All-files instead embeds every document twice in
serial batches of 8 documents per isolated CPU worker, with no static admission filter, reporting
Hit@1/5/32. Scale 0 is the unquantized reference. Stable ties in this
control use corpus order rather than static rank. Bytes are raw matrix
sizes only, peak KiB is maximum sampled worker high water excluding Node,
build includes repeated worker startup, and query p95 includes worker encoding (excluding startup and IPC), Node matrix
scoring and sorting only. Concurrent experiments can affect these times.
None of these controls includes encrypted I/O, lexical priority, network
verification or end-to-end acceptance. Do not reuse the existing
1024-byte static cache format for these 768-component means.

For equal title/context weight and no additional rerank bonus, the
base / siblings Hit@5 counts are 76 / 75 with static admission,
76 / 76 with early-folder, and 77 / 74 with discount-common. Prefer
early-folder over discount-common for further development on the weaker
profile. All counts are out of 80, before lexical protections, final
verification and deadline accounting. The 32-slot early-folder list
still excludes one target in each profile.

Baseline compact shortlist, base / siblings Hit@1 and Hit@5 out of 80:
unquantized 60,76 / 51,75; Int8 56,75 / 44,73; Int16 60,76 / 51,75.
These are aggregate counts, not proof of identical ordering. The initial
screen used typed arrays. The compact screen now exercises an explicit
little-endian Int16 row (1,536 bytes; 15,360,000 bytes for 10k before
encryption and metadata). No persistent schema or product change.

Use early-folder guarded in place of baseline compact to run the filename
index on the same corpus. Include the lexical bonus, numeric mismatch
penalty for nonliteral hits, admission floors and path/name/stem priority
before truncation. Preserve that priority on rerank (not the soft bonus).
This is a candidate screen, not proof of exact-control completeness.
The 16-document full-corpus run ended with SIGKILL before its first
progress marker; cause unknown. Halve the inputs per process without
changing CPU limits, per-input inference, or the document population.

Early-folder compact (base / siblings): unquantized and Int16 both
60,76 / 51,76; Int8 56,75 / 44,73. These runs used the original
typed-array implementation. Guarded base with explicit Int16 codec:
63,76 (same counts as unquantized); Int8 58,75.
Guarded siblings with explicit codec: 51,76 for Int16 and unquantized,
45,73 for Int8. Neither guarded profile has any margin at 95%; one
target per profile is outside the shortlist. No installed E5 claim.

### Global ordering cost (not installed)

Run node scripts/semantic-eval/dual-rank-dev.mjs for 5 warmups and
20 timed sorts of 10,000 synthetic packed rows. Node v26.15.0:
p50 21.8 ms, p95 25.1 ms, max 26.4 ms under concurrent development load.
This tests only score computation and stable ordering, not relevance or
end-to-end latency. A fixed shortlist can change which surviving records
receive contextual scores after removal of another candidate. Do not
ship that prefilter based on the 76/80 development result. The global
ordering helper is not wired into the installed route.

### Isolated dual worker smoke

Run node scripts/semantic-eval/dual-worker-dev.mjs "$paired" "$e5base".
Uses the verified paired Python/packages tree, separately pinned E5 Base
artifacts and a synthetic in-memory three-document cache. The German rail
expense query ranked the English rail expense title first on three calls:
2243 ms cold (including document build), 13.6 and 13.7 ms warm. Only the
query was encoded on reuse. This is not a managed install, an encrypted
restart, or a Graph test. In particular, worker recycling can incur another
cold start; these two warm timings do not establish the latency gate.

Append recycle to repeat the identical warm synthetic query 80 more
times without bypassing worker retirement. Observed p95 19 ms, max
2056 ms, 2/80 at or above 1000 ms, after a 2143 ms initial call.
This measures repeated-query tail cost, not 80 independent queries.
The two slow calls are consistent with retirement at 32 frames; the
test does not attribute process startup separately. No failures removed.

### Startup attribution

Run node scripts/semantic-eval/dual-start-dev.mjs "$paired" "$e5base"
and node scripts/semantic-eval/dual-stages-dev.mjs "$paired" "$e5base".
Three cold processes per graph mode, two fixed inputs then one warm
query. Cold milliseconds (all/basic/disabled/extended): 2030–2292 /
2109–2435 / 2066–2504 / 2133–2521. Basic and disabled changed output
components by up to 3.56e-6 vs first all; extended matched on those
inputs only. Keep the default. Separate instrumented processes measured
tokenizer load 880–921 ms, model read and hash 268–436 ms, session
creation and blob release 582–614 ms, first query 10–13 ms. Times
include concurrent development load. These measurements do not support
trading away integrity checks or increasing worker limits to meet latency.

### Managed E5 document preparation (#255, development only)

Run `node scripts/semantic-eval/dual-worker-dev.mjs "$runtime" "$runtime" bulk`
with the freshly provisioned managed E5 directory. The pinned real worker
processes 96 synthetic files with an in-memory cache, not Graph or SQLite.
One observed run retained 72 rows after 12,001 ms with no semantic results,
then completed 96 rows and returned the expected first hit after another
4,988 ms (14 embedding calls total including interrupted work and query).
Progress per invocation is machine-dependent. This tests resumption, not
warm latency, durable persistence or the qualification corpus.

Managed package lifecycle (057b051, development only): archive SHA256
938cc3d000098e93f4ab0463607f783426f97a496455d4423aefb1429a9c4227,
previous 8638b68 archive 30bb5c2de227638a091865f4f38dbdc9a1adac95802aa44deafe74708077e3a6.
Run SEARCH_247_PREVIOUS="$old" SEARCH_247_FEED=confirmed node scripts/semantic-eval/installed-search.mjs "$archive" "$artifacts"
with offline dependencies, mocked downloads and synthetic Graph.
Initial ready: 10 artifacts, one scan. Rollback preserved managed state;
restart ready: zero downloads and scans. Both catalog canaries passed with
1564-byte sealed rows. Revocation, disable, purge and old-package exact
search after purge passed. This does not cover live distribution.

### E5 integrity cost (5a9018b)

After npm run build, run
`node scripts/semantic-eval/dual-integrity-dev.mjs "$runtime"` against
the trusted provisioned E5 directory. Each call checks its own full digest;
exclude the first pair and alternate order over 20 pairs. Serial p50/p95
413/460 ms, parallel 194/226 ms on the development host with concurrent
fixture work. First pair 462/277 ms; an earlier unpaired serial first
read took 3451 ms. Not an isolated cold benchmark, not end-to-end.
Resident workers already use parallel preflight; these differences cannot
be subtracted from warm search latency. No change to verification policy.

### Clean dependency install and long input development check

5a9018b archive 70209093ead877fc43988ac5154398593734b0a592b02aaaf95810bfe0d40640
(Node 26.15.0, npm 11.21.3): repeat the lifecycle command above with
SEARCH_247_CLEAN=1 and this archive. Fresh npm dependencies, local pinned
artifacts and mocked Graph: baseline, initial ready (10 artifacts, one scan),
rollback, restart ready (zero downloads/scans) and clean all passed.

Subsequent change, not covered by that archive:
node scripts/semantic-eval/dual-worker-dev.mjs "$runtime" "$runtime" stress
on the managed E5 directory. Two runs of long synthetic inputs returned
unavailable at 8 documents per fresh dispatch, successful at 4/2/1.
With the length heuristic, dualRank completed all eight in two document
dispatches and one query. This approximates cost by capped UTF-16 length,
not actual token count. Neither the 12-dispatch document cap nor worker
limits change. This is not a guarantee of progress under all loads.
