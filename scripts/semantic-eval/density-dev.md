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
