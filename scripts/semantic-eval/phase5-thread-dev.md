# #255 — integrity preflight overlap (development only)

Installed dual encoder prototype, embedded digest worker (not the packaged
worker in b9e9ec4). Synthetic 10,000 files, simulated Graph, warm50 hybrid.
Raw SHA256 6fc6bf1951bb75648378c23a6b928ce30ad64446accfca996a21edb647a239cf
Archive SHA256 b94dc15d5c79b63bc98bc475708b609d19efea4df9888c000b939d4b17611d49

Replaying phase5.mjs score dev on the raw file returned 1 and reproduced
the saved JSON byte for byte. Hybrid safe, no exact failures. 40/40 Hit@5,
37/40 joint (92.5%), median 731 ms, p95 1013 ms. Three late hits:
1013 ms without spawn, 3194 ms with spawn and no sync, 4584 ms with spawn
and two sync calls. The traces do not identify the retirement reasons.
Do not attribute both spawns to refresh. Even eliminating the marginal
overrun would leave no margin in this sample.

Earlier inline preflight run (raw SHA256
bfb60880a5de913fa6682ddff71f204837645d931571311794eaeeb077533117)
had 17/40 joint. Separate runs are not a controlled estimate of effect:
host load and refresh placement may differ. Neither is acceptance evidence.

## Paired encoder without dictionary (development only)

Installed archive SHA256 5859c93c8419673473145f48a6e727c340c70e3a13a2ded26e6bb4b5f6a250c5
Raw SHA256 dc04c3e0ba8528bcbe25168b3bcb06cb7a86aa4f9e40fac120aa7d2c84100413
Warm50 hybrid: 37/40 Hit@5, 36/40 joint, median 698 ms, p95 882 ms,
p99 2943 ms; 2/2 exact first, zero disclosure, false completeness or
denial failures. Even zero latency cannot reach 38/40 with this ranking.

Offline paired-token-dev.mjs takes runtime, artifacts and pinned synthetic
pool directory (texts, vectors). Eight groups of five queries independently
score all 10k titles under the same worker CPU cap. Keys are contextual
weight / token reduction index / fraction of static score replaced.
42 settings including duplicated zero-weight controls. At contextual weight
0.3 the control scores 31 first and 37 top-five; the best token variants
score 33 first but still only 37 top-five. Reject extra token storage.
These are ranking screens, not end-to-end timings or acceptance evidence.

paired-center-dev.mjs (same arguments): subtract 0, half or all of each
encoder's mean normalized document vector from both queries and documents,
normalize again and mix contextual weight k/6 (k=0..6). Output columns:
center fraction, k, first, top-five. Best top-five by fraction: 37, 37,
37 of 40. No gain to justify per-catalog mean state or recomputation.

## Setup-only dictionary, installed development measurement

Ding German-English dictionary, Frank Richter (1995–2023), GPL-2.0-or-later,
https://dict.tu-chemnitz.de/ ; Ubuntu Universe trans-de-en 1.9-7.
Neither dictionary nor transformed index ships in npm. The authorized
setup downloads the pinned archive, never installs it, and locally builds
a sorted lookup index. Archive, exact source slice, index and entire tree
are digest bound. No user text is submitted to the dictionary provider.
Do not redistribute the runtime as part of the npm package.

Archive SHA256 0326cecb754e3c0c03583a9b2ffc615362db5a42ffab18f68c4dc30a711b02fe
Raw SHA256 420933b2069994c491f12f8d07ec4a0f508276cd3f07288fdde34f4ca12876d1
Warm50 hybrid 40/40 Hit@5, 37/40 joint; p50 793 ms, p95 1069 ms.
Safe, zero exact failures. Late: 4270 ms with spawn, 1069 and 1075 ms
without spawn. Development only, below target.
