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
