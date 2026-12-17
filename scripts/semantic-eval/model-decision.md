# CPU encoder decision — #252 / #212

Development only, not a held-out result or production SLA. No shipping change.

## Decision: keep MiniLM

On the frozen development route, E5 Small lost five first-place hits and one
top-five hit. It gained a top-five hit each on German paraphrases, German
abbreviations and en-de typos, but lost both de-en typo hits. It also suggested
a result for the warm50 absent target where MiniLM returned none. Neither
model achieved even one joint semantic success. Keeping MiniLM avoids a new
artifact pipeline and full rebuild; it does **not** qualify the current route.

E5 had lower embedding and end-to-end p95 times, but a higher end-to-end
median and a 16.5 s longer rebuild. Median verification alone took hundreds
of milliseconds versus single-digit median embedding time. Investigate route
latency without dropping verification; an encoder swap alone did not solve it.
Small slices and shared-host load (including overlapping checks) limit
generalization. This compares fixed hybrid settings, not tuned model ceilings.

### Warm50 semantic counts: Hit@1 / Hit@5 / joint

| Slice | n | MiniLM | E5 Small |
| --- | ---: | ---: | ---: |
| de-abbreviation | 2 | 1 / 1 / 0 | 2 / 2 / 0 |
| de-paraphrase | 6 | 5 / 5 / 0 | 5 / 6 / 0 |
| de-typo | 2 | 1 / 2 / 0 | 1 / 2 / 0 |
| de-en-abbreviation | 2 | 2 / 2 / 0 | 1 / 1 / 0 |
| de-en-paraphrase | 6 | 3 / 5 / 0 | 2 / 4 / 0 |
| de-en-typo | 2 | 0 / 2 / 0 | 0 / 0 / 0 |
| en-abbreviation | 2 | 2 / 2 / 0 | 2 / 2 / 0 |
| en-paraphrase | 6 | 6 / 6 / 0 | 4 / 6 / 0 |
| en-typo | 2 | 1 / 1 / 0 | 1 / 1 / 0 |
| en-de-abbreviation | 2 | 1 / 1 / 0 | 1 / 1 / 0 |
| en-de-paraphrase | 6 | 4 / 5 / 0 | 1 / 5 / 0 |
| en-de-typo | 2 | 1 / 1 / 0 | 2 / 2 / 0 |
| Total | 40 | 27 / 33 / 0 | 22 / 32 / 0 |

### Observed costs

| Metric | MiniLM | E5 Small |
| --- | ---: | ---: |
| Cold first response (ms) | 13048 | 13583 |
| Cold through ready (ms / calls) | 160265 / 13 | 176750 / 15 |
| Restart first response (ms) | 3452 | 3776 |
| Restart through probe (ms / calls) | 4115 / 2 | 4562 / 2 |
| Warm50 semantic p50 / p95 / p99 (ms) | 1553 / 1980 / 2927 | 1645 / 1880 / 3384 |
| Embedding p50 / p95 (ms) | 8.52 / 20.96 | 7.25 / 9.81 |
| Verification p50 / p95 (ms) | 619 / 647 | 774 / 929 |
| HTTP trips p50 / p95 | 16 / 16 | 19 / 22 |
| Node peak KiB, cold / restart phase | 434732 / 483136 | 459012 / 485516 |
| Worker peak KiB, cold / restart phase | 693028 / 692220 | 692832 / 692668 |
| Encrypted index bytes, unchanged on restart | 25489408 | 25477120 |

Both passed #251 safety checks: zero disclosures, false completeness claims,
denial failures or exact failures. Both hit both warm50 exact targets and an
accepted ambiguous target first, missed stress in every profile and recorded
errors on all eight injected failures. Warm50 semantic errors: zero each.
At 100 ms per envelope (three semantic cases), MiniLM vs E5 had 3 vs 2
top-five hits, 2622 vs 2667 ms median and no joint hits.

Private evidence SHA-256, MiniLM then E5:
`66899cc0641fb73374b7ca0f64e4aba06b2c32183529f094c88a74964980997e`,
`361deae3508da12b2b09c04570943bb01e0f257cf9a28f6890211241896ecbd4`.

## Reproduce

Use the #251 [installed harness prerequisites](README.md) on Linux x86-64 AVX2,
without TPM access. Use a disposable HOME and OpenClaw paths. Prepare the
trusted offline manifest directory from `src/onedrive-semantic-release.ts`
and a separate E5 directory containing the two upstream files below under
their basenames. No downloads during inference. Use fresh output names.

```sh
export HOME="$(mktemp -d)"
export OPENCLAW_HOME="$HOME" OPENCLAW_STATE_DIR="$HOME/state" OPENCLAW_CONFIG_PATH="$HOME/config.json"
npm ci --ignore-scripts
npm run build
npm run plugin:build
archive="$PWD/$(npm pack --ignore-scripts --silent)"
d=scripts/semantic-eval
flock "$LOCK" node "$d/compare-models.mjs" minilm mini.json "$archive" "$MANIFEST"
flock "$LOCK" node "$d/compare-models.mjs" e5 e5.json "$archive" "$MANIFEST" "$E5"
node "$d/compare-report.mjs" mini.json e5.json
npm test -- scripts/semantic-eval/phase5.test.mjs scripts/semantic-eval/compare-models.test.mjs
```

Set LOCK to a shared local benchmark lock path. Both runs use fresh installs,
one opt-in, mocked downloads/OAuth/Graph, confirmed synthetic subtree feeds,
the same encrypted 10k catalog design and #251 dev schedule, including a process
restart and all controls. The 40 warm semantic queries use 50 ms per HTTP
envelope. No retries for scoring. Hit@k requires an authorized live-verified
target; joint also requires actual semantic work and first response <1,000 ms.
The scorer is unchanged; per-slice numerators mask other labels, never rows.
Results below use one run per encoder on a shared host, not confidence bounds.

* MiniLM: sentence-transformers/paraphrase-multilingual-MiniLM-L12-v2
  `e8f8c211226b894fcb81acc59f3b34ba3efd5f42`, QUInt8 AVX2, no prefixes.
* [intfloat/multilingual-e5-small](https://huggingface.co/intfloat/multilingual-e5-small/tree/614241f622f53c4eeff9890bdc4f31cfecc418b3)
  (MIT), literal English `query: ` and `passage: ` prefixes even for German.
  SHA-256 verified against the LFS oids from the pinned HF API
  [onnx tree](https://huggingface.co/api/models/intfloat/multilingual-e5-small/tree/614241f622f53c4eeff9890bdc4f31cfecc418b3/onnx)
  and [root](https://huggingface.co/api/models/intfloat/multilingual-e5-small/tree/614241f622f53c4eeff9890bdc4f31cfecc418b3):
  `model_qint8_avx512_vnni.onnx` (118,346,824 bytes)
  `dd476dd0c2514e9b9be83aeb3853fac0763e0bdf4a71645407587d77c48a2d88`;
  `tokenizer.json` (17,082,730 bytes)
  `0b44a9d7b51c3c62626640cda0e2c2f70fdacdc25bbbd68038369d14ebdf4c39`.
  Verify before JSON.parse/stringify; separately pin the compact 9,081,374-byte
  serialization to keep the 10 MiB worker cap. No model-specific code downloaded.
* Both: titles from filename and logical path, pointwise 64-token cap, masked
  mean of last hidden state, L2 normalization, 384 float32 components persisted,
  same hybrid weights and thresholds. Only the installed bundle in memory
  receives the E5 pin, encoder identity and prefix substitutions. The original
  manifest URLs are mock keys, not a distribution design; the MiniLM notice
  stays in the test runtime. No E5 release or license packaging is implied.
  Original complete-tree integrity, worker byte checks, CPU provider, seccomp,
  time, memory, access and live verification constraints remain in place.

## Measurement identity

Runtime source `ea4e5ebc265d882bb713469bc5b2076841d667e2`. Reused #251
archive SHA-256 `481906e2d2d3820f6e3b25fa80aa5fb838eaddcf366d5ff75b95a86ab848d835`;
rebuilt entry and archived entry both SHA-256
`b5efe6a2cf0d05b0f48dd46069cdbdfe7269aed6ae1cb64c3d368dff5be3092e`.
Linux 7.0.0-43-generic, AMD EPYC (8 logical CPUs, AVX2, no AVX-512
advertised), Node v26.14.0. The VNNI label describes the quantization
variant, not an instruction-set promise. No GPU or hosted inference.

Dev fixture SHA-256 `21cbe48ab320d03e424943e9a5e37aa4fe9e3ab71cf8f0f366038302b809ef27`;
corpus `4ebb70b7e9ef0275a1701194511b40218b9ef3d709f9bcc44bfbe602414a4d8e`.

## Cost definitions

| Bytes | MiniLM | E5 Small |
| --- | ---: | ---: |
| ONNX | 118453870 | 118346824 |
| Upstream tokenizer used as input | 9081518 | 17082730 |
| Model + tokenizer before local compaction | 127535388 | 135429554 |
| Staged tokenizer | 9081518 | 9081374 |
| All staged manifest artifacts | 205810634 | 205703444 |

The last row includes 78275246 unchanged bytes (including the test notice),
not extracted disk usage. Cold and restart each time one stress search before
preparation. Rebuild cost sums cold search and subsequent search calls through
the first successful semantic readiness probe; includes mocked sync and live
checks, excludes install, opt-in and provisioning. Restart uses the persistent
catalog in a fresh process and includes a mandatory readiness probe after the
first search. Neither is pure inference time. SQLite size is logical encrypted
main-file length at phase end. Peak RSS is separate for Node (maxRSS) and the
largest observed managed Python child (Linux VmHWM sampled every 50 ms,
including setup children; short peaks can be missed). Do not sum peaks.
The shared lock serializes benchmarks, not other host work such as tests.

## Screen

* [E5 Base](https://huggingface.co/intfloat/multilingual-e5-base/tree/d128750597153bb5987e10b1c3493a34e5a4502a/onnx):
  even the smallest listed ONNX (QInt8 VNNI, 278,686,411 bytes) exceeds
  the 120 MiB model cap. Do not relax it to run a larger 768-wide model.
* [EmbeddingGemma 300M](https://huggingface.co/google/embeddinggemma-300m/tree/57c266a740f537b4dc058e1b0cda161fd15afa75):
  Google’s canonical release requires login and Gemma license acknowledgement
  (HF metadata `gated: manual`). Not an anonymous one-step download; no
  approved redistributable mirror. Neither excluded model was run.

## Compatibility and recovery

A future switch requires reviewed license/notices and automatically provisioned,
size-bounded, digest-pinned artifacts including compact tokenizer provenance,
isolated CPU runtime, full-tree verification and a readiness self-test.
Bind each vector generation to encoder revision, model/tokenizer hashes, runtime,
prefixes, title preprocessing, truncation, pooling, normalization, quantization
and format, plus existing authorization/snapshot/alias keys. Width is not
compatibility. Never reuse incompatible rows. Fully re-embed after a change;
commit encrypted batches transactionally and resume only verified rows for the
same current generation and scope, discarding stale or corrupt work. Use safe
lexical fallback until all rows validate. Recheck access and freshness before
publication and exposure. Roll back by selecting the previous pinned runtime
and only its still-current, complete generation, otherwise rebuild. Purge
obsolete state with existing protections. This is a design constraint, not
tested migration code. Here rollback is simply to remove the comparison files
and harness hooks; disposable installs and keys are deleted on normal exit.

## Worker startup screen (#255)

Using the offline pins, disposable environment and lock above, run
`flock "$LOCK" node scripts/semantic-eval/startup-dev.mjs "$MANIFEST"`
from the repository root. The test changes session options only inside
an in-memory development bundle. Provision once, rotate the three modes
over three rounds, and measure a fresh one-shot call on the same four
synthetic strings, including runtime integrity, startup and inference.
This is not installed-tool latency. No query or vector export.

Linux x86-64, Node 26.14.0, runtime source 62046e8. Observed ms in
execution order within each mode; max absolute component delta against
the first default call:

| Graph optimization | Calls (ms) | Median (ms) | Max delta |
|---|---|---:|---:|
| Default | 2739, 2453, 2344 | 2453 | 0 |
| Basic | 2313, 2412, 2366 | 2366 | 0.011418 (upper bound) |
| Disabled | 2551, 2181, 2352 | 2352 | 0.011418 (upper bound) |

Reject both changes: every sample still exceeds one second before any
Graph verification and neither alternative reproduces the original vectors.
Three runs cannot establish a stable speedup. Preserve the existing revision,
CPU budget, retirement limit and idle expiry. No migration or rollback needed.

### Additional MPNet CPU screen (#255, development only)

Do not switch directly. On Linux AMD EPYC (shared host), the isolated
768-dimensional quantized model took 1811, 2008, 2079 and 2020 ms from
spawn through first parsed response. The remaining 124 single-query frames
had nearest-rank p50/p95/p99 of 13.7/19.8/25.0 ms; maximum child RSS
1,159,272 KiB. This excludes catalog and Graph work. A synchronous
replacement every 32 requests would spend roughly three percentage points
of the five-point miss budget on startup alone if these timings persist.
This is a risk estimate, not a measured joint rate.

Reproduction parameters (a4f61c7): model.onnx SHA256
280b5fe103cc79d891d672f47826067835b7feed8b0b1865e34ed38f21719b49,
tokenizer.json b60b6b43406a48bf3638526314f3d232d97058bc93472ff2de930d43686fa441.
Use the isolated managed Python runtime and worker limits, one CPU thread,
64 tokens, padding ID 1, input IDs and attention mask only, masked mean
of last_hidden_state and L2 normalization, one text per inference. Cycle
the 40 dev queries in file order over four fresh processes of 32 frames
(retire at 2.8 CPU seconds or frame 32). Folder scoring ran concurrently.

Offline ranking on all 10k dev files: embed extensionless basename and
reversed parent segments separately (replace runs of underscore, period
or hyphen with a space, trim, cap at 512 characters). Normalize the sum
of name and weighted folder vectors; use query cosine with the #253
numeric discount and lexical tiers. Sweep weights 0/.15/.30/.50 and
cutoffs .30/.35/.40/.45. At .35, adding .15 folder weight restored
stress rank 3 from absent but left Hit@5 at 38/40 and raised aggregate
admitted candidates from 9,838 to 17,069. Both produced five suggestions
on the absent control. Among configurations returning none, the best
Hit@5 was 35/40 (.30 or .50 weight at .45), missing stress. These are
pre-verification ranks, not installed-route evidence. No held-out queries
were used. No provisioning, persistence or worker limits changed.

### MPNet follow-up (6a0f015, #255, synthetic development only)

Replayed the above folder experiment from private, batch-hashed vectors.
All eight control cells (weights 0/.15 × four cutoffs) matched the previous
aggregate report. At .15/.35, normalize each blended document, scale its
largest absolute coordinate to 127 or 7, round each coordinate with JS
Math.round, then normalize again; leave queries unchanged. Full float,
8-bit and 4-bit had identical counts (33 first, 38 top five of 40, stress
third, five absent suggestions), with 17069/17061/13714 admitted respectively.
Counts do not establish equal ranks or encrypted storage performance.

Separate full-precision trial: use dictionary SHA-256
3d35eb52adc0d98a4a299f5e0bb602bc552d727e7ddfb95396ad857dda99d451.
Align pipe-separated senses across :: sides, remove annotations, split
on semicolon or slash, tokenize lowercase Unicode letter runs of length
at least three. Expand single-token forms to all aligned tokens of length
at least four; for unknown words of length six or more also try adjacent
swaps. Skip sets larger than 80. Add .10 per matching query token (cap
two) before admission for whole title tokens or contained expansions
of length at least six. At .15/.35: 34 first, 39 top five, stress third,
17087 admitted, five absent suggestions. One extra hit does not justify
shipping another artifact or changing the provisioning contract.

Worker screen, same limits and pins as above: feed single-item frames
("synthetic document for travel expenses") until retirement, measure
spawn through first parsed frame in ms, run forward then reverse:
default 1881/1914; session.disable_prepacking=1 1882/1917;
ORT_ENABLE_BASIC 1920/1891; both 1967/1744. BASIC changed the first
vector fingerprint. None met 1 s even without Graph or catalog work.
Do not promote this swap on rank-only evidence. No held-out run.

### Installed selective expansion screen (#255, dev only, base 4894964)

Private prototype archive SHA-256
d51c705fbb98912fa500bcf3974a05ff4987d56aa12964d7382d21f5843b4892,
Node 26.15.0, Linux x64, AMD EPYC (8 logical CPUs), model pin
98a01d88b7de996cdea58c32ca71208c09968d143798814b2ea09d3439dc334f.
Run: node scripts/semantic-eval/phase5.mjs run dev OUTPUT TARBALL ARTIFACTS
(with warmup diagnostics on stderr). Same dictionary source and alignment
as above; prototype only, GPL-2.0-or-later data not included in this repo.
For each filename token of length >=4, keep the first dictionary split
with both parts >=4, append parts and first different translation per
whole/part (ordered unique, eight additions max). Skip expansion for a
numbered stem with at most one letter run. Normalize the 60:40 blend of
original and expanded unit vectors. For nonliteral candidates require
raw similarity >=.10; add .30 per matching query token (max two) before
the .30 threshold, retaining existing tiers and numeric discount.

10k warm50: 30/40 first, 38/40 verified top five, **36/40 jointly
under 1 s**, lexical 0/40. Hybrid p50/p95/p99 729/1007/2708 ms;
median integrity 449, catalog 147, scoring 38, verification 110 ms
(component percentiles are not additive). Cold stress missed; restart
stress first in 4165 ms; warm stress first in 820 ms. Both modes zero
disclosures, false completeness, exact or denial failures in this run.
Development runs cannot qualify by design. Do not ship this prototype:
no recall margin, two additional latency misses, and distribution of
the dictionary would require separate licensing and provisioning review.

### Verification overlap bound (same installed dev archive)

Using the same warm50 semantic rows and verified Hit@5 predicate as
phase5-breakdown, count hits with ms - timing.verification < 1000.
Holding all other costs and ranks fixed, even fully hiding verification
would yield only 37/40. Of two late verified hits, the worker-start
case took 2708.39 ms including 111.61 ms verification; the resident
case took 1006.69 ms including 262.90 ms verification. Advancing only
guaranteed lexical checks cannot save more in this replay. This is a
counterfactual, not a measured improvement or a change to gate scoring.

### Static multilingual screen (#255, dev only)

At 9ec25d5, Node 26.15.0, same Linux CPU and managed runtime as above.
From sentence-transformers/static-similarity-mrl-multilingual-v1
revision b68f4122911bcffcd6e1f695f2d99cd6788972d8 stage
0_StaticEmbedding/tokenizer.json and onnx/model_int8.onnx by basename
in a private directory. SHA-256 pins are in static-dev.mjs.
Run from repo root with the managed semantic-4d48… directory (not its parent):
flock "$LOCK" node scripts/semantic-eval/static-dev.mjs "$RUNTIME" "$ARTIFACTS"

Filename stems only, no special tokens, normalized prefixes, all 10k
candidates, stable fixture-order ties. Hit@1 / Hit@5 out of 40,
without and with .15 numeric mismatch penalty on all candidates:
384: 25/31 → 27/32; 512: 22/31 → 23/34; 1024: 25/36 → 27/36.
Not hybrid ranking: no lexical tiers, threshold, Graph, or storage.
Even full width misses four before deadlines; do not switch on this
evidence. The 384-wide prefix is not compatible with MiniLM vectors.

### Static word matching (same dev inputs and pins)

Run static-token-dev.mjs in place of static-dev.mjs above. Columns:
signal, signal weight (remainder full-width stem cosine), Hit@1, Hit@5.
Use positive word cosine maxima; signals 0–6 respectively average over
query words, average over filename words, arithmetic and geometric means
of these directions, RMS over query words, strongest single match, and
query average including folder matches. Keep the .15 number discount.
Across 35 combinations none exceeded 38/40. Signal 1 at .25 improved
27/36 to 29/38; signal 0 at .50 got 25/38. This does not leave margin
for latency misses. This synthetic offline matrix uses a transient shared
word table for computation only, not a proposed persistent index. No
installed latency or safety claim. Do not change runtime or vector pins.

### Static hybrid int8 screen (dev only, base 71b3cb6)

Same static pins, host and dictionary SHA-256 as above; no dictionary
distributed. Run from repository root:
flock "$LOCK" node scripts/semantic-eval/static-hybrid-dev.mjs "$RUNTIME" "$ARTIFACTS" "$DICTIONARY"

Use 1024-wide stem embeddings. For each document scale max absolute
component to 127, round to signed bytes and renormalize after decoding.
Queries remain floating point. This simulates 1024 raw bytes per stored
row versus 1536 today, not an installed storage or RSS measurement.
Keep filenameIndex ordering for ties and lexical tiers. Require nonnegative
raw similarity for semantic admission and add .10 per aligned dictionary
match (cap two) before cutoff. Columns: numeric mismatch penalty, bonus,
cutoff, semantic first, semantic top five, stress rank (0 miss), absent
suggestions. At both penalties .15/.35 and cutoffs 0/.10: 29/40 first,
40/40 top five, **stress miss and five absent suggestions**. Two broader
scratch runs were killed; bounded four-row comparison reproduced without
raising limits. The unquantized stem-only comparison with .10 bonus
and .10 minimum *raw* similarity reached only 38/40; do not attribute
the gain to quantization. No wall-clock gate, live checks or held-out run.
Do not promote without stress recovery, negative-control analysis,
artifact licensing/provisioning and a versioned protected rebuild.

### Dual encoder feasibility (55bd414, development only)

In the static hybrid screen above, 15 files outranked the stress target
(score .128875, zero translation matches); none had a numeric mismatch.
The strongest absent-control score after discount (.170778) exceeded
the weakest required semantic score (.108086). A global cutoff cannot
separate them. Reweighting numeric mismatches alone cannot fix stress.

Private offline replay: use the same static stem document bytes and
query floats as above plus MiniLM pointwise-v2 on the original title
(stem then reversed folders) and raw query. Reuse first pool of four
(mean including specials, body mean, CLS, max) from synthetic batches
of 48, little-endian float32, unique strings in insertion order (semantic,
stress and absent queries in fixture order then titles).
Text JSON SHA-256 ea1e745b161d47471b75e5b1a63241580526fd1ef0be1f2507bd315441a6d6a4;
pool bytes f864cb34d538399b5ff80f8e3669445ac4b2aa4507189108df8497759a05dbb1.
Apply the same per-document int8 quantization and renormalization to
MiniLM, normalize query floats separately. Both payloads together
would use 1408 raw bytes per document before protection and framing.
Use lexical tiers and stable ties as above. Score = weighted cosine
mean + translation bonus + literal offset (or -.15 on nonliteral
numeric mismatch). Admit literals or final scores >=.20.

MiniLM weights .30/.40/.50 with .10 bonus per match: first 32/33/32,
top five 38/40/40 of 40, stress miss/miss/fourth, absent suggestions
0/0/0. With zero bonus: first 30/32/30, top five 36/37/37, same
stress and absent results. Development separation only: at equal
weights with bonus, minimum required semantic .211, stress .216 and
maximum absent .175. One negative cannot validate a cutoff.

Separate process probe (same host and pins): load MiniLM then static
in one sandboxed managed interpreter, each with its own tokenizer and
single-threaded session. Run both pointwise on "synthetic travel allowance"
32 times without IPC, stopping at cumulative 2.8 CPU seconds. Three
fresh processes reached 32; first pair used 2.186/2.224/2.064 CPU s,
last 2.357/2.391/2.232 s, peak RSS 933868/930964/930932 KiB.
Process wall including teardown 2812/2833/2657 ms, excluding original
tree verification (335/314/327 ms) and Graph. Static bytes individually
pinned, not a combined runtime tree proof. Do not infer warm latency.
A 32-frame cap implies at least six new starts over 200 single-frame
queries even with an initially fresh resident worker. This leaves at
most four other failures if those starts miss the deadline. No changes
to shipping defaults, permissions or worker lifetime.
