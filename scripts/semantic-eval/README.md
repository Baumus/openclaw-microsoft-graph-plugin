# Offline semantic evaluation

This is an independent scorer, not a search implementation. The frozen
synthetic English/German fixture is evaluation data only. Do not tune on
it. Preserve its bytes (UTF-8, LF). From the repository root:

```sh
node scripts/semantic-eval/score.mjs --verify
npx --no-install vitest run scripts/semantic-eval/score.test.mjs
node scripts/semantic-eval/produce.mjs results.json &&
  node scripts/semantic-eval/score.mjs results.json
```

Verification checks the pinned SHA-256, labels, language flags, exact
targets and disjointness of lowercase Unicode letter/number runs between
each paraphrase and its positive filename and logical path. There are 20
allowed candidates and two denied lookalikes. Each of the 40 paraphrases
(20 English, 20 German; 20 cross-language) has one relevant item and an
explicit hard negative. All other candidates are nonrelevant. Four exact
and four denied probes are separate from the paraphrase metrics.

## Production run

Before running the producer, export MS_GRAPH_SEMANTIC_PYTHON and
MS_GRAPH_SEMANTIC_MODEL as absolute paths to the provisioned offline
interpreter and model directory described in [the architecture guide](../../docs/ARCHITECTURE.md).
Use a supported Node version with native TypeScript stripping. The
producer imports the working tree sources directly, verifies the fixture,
and invokes the real local worker sequentially once per query. It does
not download anything. A fallback aborts the run with nonzero status
before any JSON is emitted. Use a new output file (no overwrite) outside version control or omit
its argument for stdout.

The fixture access flag simulates authorization **before** indexing.
Consequently zero denied hits checks output identities, not policy
enforcement or reauthorization. The producer uses root-relative aliases
(removing the leading slash), submits every query unchanged including
absolute logical paths, and captures all hits from filename_ranked vs
filename_candidates followed by hybridRank. It bypasses the tool, catalog
sync, pagination and provider boundaries. The small synthetic snapshot
does not measure generalization, large-catalog latency or concurrency.

## Producer contract

Run both production modes against the same mocked snapshot. Supply access
labels to the authorization boundary, not the ranker. Only authorized
filenames and logical paths are indexable. Pass query text alone; never
use judgments, language, kind, flags or identifiers as relevance signals.
Keep stable item identities across duplicate filenames. Request at least
10 hits and capture every returned ID, best first, without post-filtering,
deduplication or truncation. Abort on execution errors rather than silently
substituting misses. Emit one JSON object (abbreviated here):

```json
{
  "sha256": "463d5c6d352b0c124824eea50d0db877f98d722177af525a50fabbc2563de0be",
  "lexical": [{ "id": "q1", "hits": [] }],
  "hybrid": [{ "id": "q1", "hits": ["c2", "c1"] }]
}
```

Compute the digest from the raw fixture bytes. Each array must cover all
48 query IDs exactly once in any order. Hits must be unique candidate ID
strings; an empty array is a valid miss. Do not include raw queries, paths,
model inputs or traces.

The JSON report gives mean Recall@5 and MRR@10 (zero outside cutoff),
hard-negative first-place count on paraphrases, exact first-place count
and denied occurrences at **any** rank across all queries. Allowed near
matches on denied probes are not disclosures. Exit 0 requires strictly
better hybrid Recall@5, all four exact hits first in both runs and no
denied IDs in either. MRR is reported, not gated. Exit 1 means a failed
quality or disclosure gate; 2 means invalid input. Verification alone
exits 0 on a valid fixture.

Self-tests exercise scoring with invented rankings. Neither those tests
nor an ID-only report prove model execution, pre-scoring authorization,
absence of diagnostic leaks, or completeness of search.

### Installed upgrade and rollback (#245–247)

On the supported Linux x86-64 AVX2 test host without a TPM, use a disposable
profile and only trusted local archives. Build the previous package from
8638b68 and the candidate in separate clean checkouts with npm ci,
npm run plugin:build and npm pack --ignore-scripts. Keep their tarballs in
different directories: both can have the same version. The offline fixture
directory must contain the pinned public artifacts under their manifest names.

```sh
for feed in children confirmed; do
  SEARCH_247_PREVIOUS="$old_tarball" SEARCH_247_FEED="$feed" \
    node scripts/semantic-eval/installed-search.mjs "$candidate_tarball" "$artifacts"
done
```

The harness installs the two packages separately with local dependencies
and runs each phase in a fresh process against one disposable state directory.
Graph and artifact transport are simulated. The confirmed feed uses synthetic
proof; the children-only case must remain degraded. First check ordinary search
on the previous version, enable on the candidate, then test the previous
version without cleanup as a compatibility probe only. It must leave the
managed files unchanged and return no semantic suggestions. Reopening the
candidate must reuse the runtime and return a semantic hit. Finally disable,
purge, verify disabled and check ordinary search on the previous version.
Only the final, cleaned downgrade is the documented operator procedure.
