# MiniLM ranking experiment (#253, parent #212)

**Freeze:** keep #252 MiniLM, combined titles, 0.30 admission, lexical
fusion and exact tiers. Subtract 0.15 (half the admission threshold)
only from admitted semantic-only hits whose filename stem and query
have different sequences of decimal digit runs. Preserve run boundaries
and leading zeros; ignore the filename extension and folder numbers.
No vocabulary, corpus frequency, file-type or language rules.

This is a soft preference, not numeric filtering. Unnumbered queries can
demote relevant dates, versions and numbered documents. A strong match
can still win and all admitted results remain reachable. Grouping improved
the stress result too, but depends on which other records survived; an
unverified sibling could change visible order. Do not ship it. The chosen
rule uses only the individual authorized candidate and query. Separate
vectors would also add storage, preparation and migration costs.

## Reproduction

Use the [#252 environment and artifact pins](model-decision.md). Linux x86-64
AVX2, Node 26.14.0, local CPU only. Set MANIFEST to the trusted offline
release files, LOCK to the shared lock path and OUT to a private, fresh
directory outside the repository. Use a disposable HOME, OPENCLAW_HOME,
OPENCLAW_STATE_DIR and OPENCLAW_CONFIG_PATH. From the project root:

```sh
npm ci --ignore-scripts
npm run plugin:build
d=scripts/semantic-eval
flock "$LOCK" node "$d/ranking-ablation.mjs" "$MANIFEST" > "$OUT/ablations.json"
archive="$OUT/$(npm pack --ignore-scripts --silent --pack-destination "$OUT")"
flock "$LOCK" node "$d/compare-models.mjs" minilm "$OUT/candidate.json" "$archive" "$MANIFEST"
node "$d/ranking-installed.mjs" "$BASELINE" "$OUT/candidate.json" > "$OUT/summary.json"
npm test -- src/onedrive-catalog-search.integration.test.ts src/onedrive-semantic.test.ts scripts/semantic-eval/phase5.test.mjs scripts/semantic-eval/compare-models.test.mjs scripts/semantic-eval/ranking-report.test.mjs
```

BASELINE is the #252 MiniLM run (or reproduce the same command using
the archive and checkout at fa2bcd43dd5439194cdc0694ba9a9be4717ae94b,
a fresh private output and the same manifest). Keep trial files private.
Both runs use the same frozen dev fixture, 10,000 synthetic files and
one confirmed nested shortcut. Installed results use the unchanged #251 scorer. No held-out
data or inference. Every timing is a single shared-host observation.

## Rank-only experiment

The synthetic projection contains only authorized logical paths. Run the
real verified managed worker on distinct texts in batches of at most 96.
Reuse its pointwise float32 vectors in memory only. Rank the entire scoped
set, with no shortlist. Times include filename lookup, fusion and sorting,
not embedding, catalog access or Graph. A missing target contributes zero
reciprocal rank. This diagnostic is not evidence of live verification.

Baseline uses the shipping combined title. Filename strips the extension
and omits the path. Separate mixes filename and nearest-first folder cosine
3:1. MaxSeparate takes the stronger of those two, blend averages combined
and filename. NoFusion removes the lexical bonus but preserves exact tiers.
Group delays repeated digit-normalized filenames behind the first five
distinct choices without dropping rows. Numeric subtracts 0.15 for different
digit runs. Lower uses 0.20 admission instead of 0.30; numericQuarter,
numericLower and numericLoose combine the penalty with 0.25, 0.20 and
0.15 respectively. Unfiltered shows raw ranks without admission.
Each output array contains Hit@1 count, Hit@5 count, absent count, mean
reciprocal rank, p50 and p95 milliseconds. Stress rank is one-based; null
means not admitted.

| Rank-only variant | H@1 | H@5 | Absent | MRR | p50 ms | p95 ms | Stress rank | Stress ms |
| --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: |
| baseline | 27 | 33 | 5 | 0.74 | 30 | 43 | 3636 | 37 |
| filename | 27 | 33 | 4 | 0.737 | 27 | 33 | miss | 22 |
| separate | 27 | 31 | 6 | 0.717 | 39 | 53 | miss | 38 |
| noFusion | 27 | 33 | 5 | 0.74 | 26 | 34 | 3636 | 38 |
| group | 27 | 34 | 5 | 0.746 | 32 | 43 | 2 | 38 |
| numeric | 27 | 34 | 5 | 0.752 | 33 | 39 | 1 | 34 |
| lower | 27 | 33 | 1 | 0.748 | 31 | 37 | 3636 | 29 |
| numericLower | 27 | 34 | 1 | 0.763 | 29 | 41 | 1 | 42 |
| numericQuarter | 27 | 34 | 2 | 0.76 | 30 | 40 | 1 | 41 |
| numericLoose | 27 | 34 | 1 | 0.763 | 31 | 48 | 1 | 46 |
| unfiltered | 27 | 33 | 0 | 0.748 | 35 | 39 | 3636 | 32 |
| blend | 28 | 34 | 3 | 0.769 | 37 | 54 | miss | 34 |
| maxSeparate | 25 | 32 | 4 | 0.699 | 38 | 50 | 4757 | 38 |

Five of the six remaining numeric misses are below admission. Lowering
the threshold admitted more targets but did not put them in the top five.
Blend had the highest MRR but lost the stress target and would need a
second representation. Removing lexical fusion gave no gain on these
semantic queries. Keep the existing lexical behavior. The stress target
is outside the 40-query denominator; its rank here is before live checks.

## Installed development results

Candidate archive SHA-256 `fbadfc129fa131b30c3a3442bf4d6e49efb0c9912300511732441c7b1f60c476`,
entry `efb6ed8a1abd3278d0a5fdfe7a0aaaebec65a0205c38f1b3b895b304aa1c7f9a`.
Baseline archive and fixture hashes are in the #252 decision.
Warm 50 ms envelope profile: counts are Hit@1, Hit@5 and joint (verified
semantic top-five response in strictly less than a second); latency pairs
are p50 and p95 in ms, nearest rank.

| Slice | n | Baseline counts | Numeric counts | Baseline ms | Numeric ms |
| --- | ---: | --- | --- | --- | --- |
| de-en-typo | 2 | 0 2 0 | 0 2 0 | 1604 1666 | 1433 1660 |
| de-en-paraphrase | 6 | 3 5 0 | 3 5 0 | 1599 1681 | 1441 1540 |
| de-paraphrase | 6 | 5 5 0 | 5 5 1 | 1296 2927 | 1160 2444 |
| en-paraphrase | 6 | 6 6 0 | 6 6 1 | 1208 2274 | 1095 1632 |
| en-de-typo | 2 | 1 1 0 | 1 2 0 | 1628 1830 | 1507 1614 |
| en-abbreviation | 2 | 2 2 0 | 2 2 1 | 1030 1294 | 912 1243 |
| de-abbreviation | 2 | 1 1 0 | 1 1 0 | 1470 1517 | 1454 1477 |
| en-de-paraphrase | 6 | 4 5 0 | 4 5 0 | 1273 1980 | 1269 1410 |
| de-en-abbreviation | 2 | 2 2 0 | 2 2 0 | 1132 1553 | 1088 1483 |
| en-de-abbreviation | 2 | 1 1 0 | 1 1 0 | 1652 1739 | 1557 1607 |
| de-typo | 2 | 1 2 0 | 1 2 0 | 1626 1799 | 1501 1529 |
| en-typo | 2 | 1 1 0 | 1 1 0 | 1381 1566 | 1256 1449 |
| Overall | 40 | 27 33 0 | 27 34 3 | 1553 1980 | 1424 1632 |

The separate archive stress target went from a first-page miss to verified
rank 1 at warm50 (2709 → 1392 ms), restart (3452 → 3705 ms), warm20,
warm100 and jitter. Both missed cold (13048 → 12927 ms) and under injected
failure. The three semantic sensitivity queries all hit top five in both
runs at 20/100 ms and jitter; candidate joint counts were 2/0/0 versus
0/0/0. Both kept warm50 exact 2/2 and ambiguous 1/1 at rank 1 and returned
nothing for the absent control. Zero disclosures, false completeness,
denial failures or exact failures. Median warm50 semantic requests stayed
at 16 envelopes. The shared lock serializes benchmarks, not other host
activity. Do not attribute timing variation to this ranking change.

**Limit:** 34/40 is below the 38/40 development aim. The one additional
verified top-five result is in en-de-typo. Neither model admission nor
verification was relaxed. This is not a qualification run or an SLA.

## Safeguards and rollback

No change to the encoder, title bytes, cache identity, schema, preparation,
authorization, live verification (including lookahead), instruction checks,
explicit modes or cursor representation. No new derived state. The installed
route freezes the full ordered list of scoped indices for pagination.
Regression tests walk all seven pages of a fixed snapshot including tied
series, compare entire visible responses (except opaque cursor bytes) and
embedding inputs with 30 extra excluded files, and exercise numeric runs,
stable ties, exact precedence and explicit modes. This proves those
synthetic cases, not independent security assurance.

Roll back by reverting the ranking commit and restarting consumers; begin
a fresh search, never splice pages across restarts. Protected MiniLM rows
remain compatible in both directions. No rebuild or migration required.

## Supplemental word alignment screen (#255)

Development only. Use the same offline environment and lock above:
`flock "$LOCK" node scripts/semantic-eval/word-dev.mjs "$MANIFEST" > "$OUT/words.json"`.
The comparator embeds individual Unicode letter runs of at least three
letters from the query and filename. Average each query word's best
filename-word similarity, then average this with the combined title
similarity. Peak uses the strongest pair; Both averages the two directions.
No evidence from other files enters the score.

With 40 queries over 10k files, original MiniLM numeric ranking achieved
27 first / 34 top-five, stress rank 1. Avg achieved 28 / 35, stress rank 4;
Peak 26 / 32, rank 2; Both 27 / 34, rank 1. Lowering admission from 0.30 to
0.20 did not improve any top-five count. Avg increased median ranking time
from 39 to 72 ms, excluding embedding, storage and live checks. No installed
latency claim. Reject extra word vectors: one additional hit still leaves
five misses before verification, with more protected state and rebuild cost.

### #255 — offline expansion screen, not qualification

From the repository root at 8815698 plus this experiment, use Node 24:
`node scripts/semantic-eval/expansion-dev.mjs "$FIXTURES" "$DE_EN"`.
FIXTURES contains the pinned managed runtime artifacts. DE_EN is the
uncompressed de-en dictionary from Debian trans-de-en 1.9-7 (Ding,
Frank Richter, GPL-2+). The script checks its SHA-256 before use.
Neither the dictionary nor a derived vocabulary is bundled or provisioned.

40 synthetic development queries, 10,000 candidates each. The separate
stress target ranked first in each row below. Two runs (title screen
and combined replay) agreed on these counts:

| Input and fusion | First | Top 5 | Absent |
|---|---:|---:|---:|
| original:direct:none | 27 | 34 | 5 |
| original:direct:admit | 30 | 37 | 3 |
| title:max:none | 29 | 36 | 2 |
| title:max:admit | 30 | 38 | 1 |

The combined replay also reached 38 with the title boost capped at 0.10.
The compound bonus in admit mode is applied **before** thresholding:
a word association can admit a below-threshold result. This is not
evidence of an equivalent-confidence reranker. With five original
targets absent, reranking alone can reach at most 35/40 on this set.
The extra title vector also adds indexing and persistence costs.
No Graph checks, installed-route timing or held-out claims here.
Keep this diagnostic out of the shipped search path.

Across 84 development configurations, strict admission (original cosine
or lexical match) peaked at 35/40, including original:direct:strict
(30 first, five absent, stress first). Requiring the selected cosine
before the compound bonus reached 37/40 for title:max:rerank and
title:bounded:rerank (31 first, two absent, stress first). Only the
pre-admission bonus reached 38. Reject a reranking-only fix; lowering
the original cutoff alone also failed to improve Hit@5 above.

Replacing rather than supplementing the original title also lost the
stress target (title:direct:admit 37/40; title:direct:rerank 36/40).

### #255 — packed static-table prototype replication (development only)

Two fresh installs of the same experimental archive (SHA-256
b58071ab34685a6e9e7ecb310f03c09a6653cc399fb593ac901c95a7e525153a)
on Linux x64, Node 26.15.0, AMD EPYC (8 logical CPUs), 10k synthetic
files, simulated 50 ms RTT. Both used the same 40 development cases;
they are not 80 independent queries. Raw SHA-256, in run order:

- 60612a4e3a2d50540d46acf413da55dacd4a169b36c6ccc17cb879e8a34fd6f4
- f14b17ba7cd2800d7c24989b98b91189b459d3789333cad420fd4d67b7ed388c

Both hybrid reports: 40/40 verified top five, 38/40 joint, safety
checks passed. Median/p95/p99 in ms: 717/965/2942 and 747/966/2931.
At position 32 a new process cost roughly 1.92 s in embedding alone
both times. The other late request varied (1016 and 1081 ms, no new
process). No spare joint margin. Do not relax process or integrity limits.

This archive was a private experiment using equal cosine weights,
a local dictionary bonus, compact document vectors and a direct
pinned static table. Not a qualification artifact: neither the dictionary
nor the experimental float-backed byte layout should be inferred to
be in the release. Repeat on the actual candidate before qualification.
