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
