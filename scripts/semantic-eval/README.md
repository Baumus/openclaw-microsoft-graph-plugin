# Offline semantic evaluation

Historical MiniLM/E5 runs below require the code, archive and artifact pins from commit `9ec25d515cb1f4bdd36b7319d9c9bc511c3a84b1`. The managed E5 Base encoder is not a MiniLM baseline.
For the #253 MiniLM rank ablations and installed dev comparison, see the
[ranking decision](ranking-decision.md).

For the development-only installed MiniLM/E5 comparison (#252), see the
[encoder decision and reproduction steps](model-decision.md).

## Phase 5 installed benchmark (#251; parent #212)

The original 200-case split is retired after the [disclosed failed run](https://github.com/Baumus/openclaw-microsoft-graph-plugin/pull/260#issuecomment-7806858757)
and subsequent development. The CLI rejects both run and score for that pin.
Use the historical evaluator revision only to reproduce historical results.
Before a new qualification, independently author and review at least 200 new
answerable intent families, disjoint from development and exposed cases.
Freeze the new fixture and digest before evaluation; do not change the joint
gate or discard cases after inspection. Keep the candidate archive fixed.

Use the Linux x64 AVX2, no-TPM, trusted local artifacts and offline dependencies
described below. From the repository root, after npm ci:

```sh
npm run plugin:build
out=$(mktemp -d)
tarball="$out/$(npm pack --ignore-scripts --silent --pack-destination "$out")"
npm test -- scripts/semantic-eval/phase5-fixtures.test.mjs scripts/semantic-eval/phase5.test.mjs
node scripts/semantic-eval/phase5.mjs run dev "$out/dev.json" "$tarball" "$artifacts" > "$out/dev-summary.json"
# Final evaluator only, AFTER replacing and independently reviewing the retired split:
node scripts/semantic-eval/phase5.mjs run heldout "$out/final.json" "$tarball" "$artifacts" > "$out/final-summary.json"
node scripts/semantic-eval/phase5.mjs score heldout "$out/final.json"
```

Exit 0 = final gate passed, 1 = valid nonqualifying report (including dev),
2 = invalid/incomplete run. Use fresh output paths. Preserve the private mode
0600 raw file, exact git revision and package digest with the evaluator. Share
only aggregates; never use held-out cases, ranks or reports to tune. No
publication, activation, real credentials or real Graph calls. Roll back by
discarding the harness changes and private outputs; installed state is temporary.

The runner checks the frozen query-file digest before parsing each split.
Both modes install the same private tarball copy; its digest is checked after
each mode. This detects drift, not malicious tampering. Offline score replay
does not authenticate the archive: independently compare its SHA-256 with
the report and keep the raw report digest with the release evidence.

**Frozen v1.** Each split constructs its own 10,000-file snapshot with one
positive per semantic intent, a pinned nested cross-drive shortcut, and
numbered Archive near-duplicates filling unused slots. The #222 launch
checklist → Shelf49/Readiness.xlsx stress case remains separate; its rank is
first-page rank or miss. This is a mixed corpus, not the original all-archive
snapshot. Exact direct and nested names, two plausible same-name files,
an absent topic and a revoked read grant are independent controls. Seed,
case order, targets, generation, fixture bytes and scoring are versioned in
this directory; any changed benchmark needs a new baseline. No labels enter
tool parameters. The digest checks bind rescoring to these inputs, not to
authentic execution. Validate the split independently before qualification.

**Protocol.** Two isolated installs use the same local npm archive, synthetic
confirmed subtree feeds and operator enable flow. Compare explicit
filename_ranked against default discovery. Cold = first search after
provisioning; restart = first search in a new process using persisted state.
Both use the stress probe. Separately warm with a fixed archive name until
the index (and for hybrid, inference) is ready; report attempts and elapsed
time. No retries, pagination, answer cache or concurrent callers on measured
cases. Wall ms spans tool.execute through its first response, including
authorization and lookahead. Graph GETs cost 50 ms each; each envelope
is one subrequest today. OAuth and artifact transport are local setup mocks.
20/100 ms, deterministic 10–90 ms jitter and HTTP 403 from envelope two
onward use the first three semantic cases and non-denied controls only.
Revoke read last. Wall time includes natural catalog refreshes. Count each
request with a refresh once; a refresh alone does not disqualify a joint hit.
No production SLA, user study, content relevance or live provider claim.

**Scoring.** Nearest-rank p50/p95/p99 per profile and case kind, all trials
in the denominator. Wrong first means a nonempty first result outside the
verified relevance set. Hit@1/5 counts verified catalog hits regardless of
lateness; joint additionally requires actual hybrid inference, verification,
no failed request, and strictly under 1,000 ms on that same response.
Require ≥95% joint on ≥200 final warm50 semantic trials, all healthy exact
controls recovered, no denied/unverified results or false completeness in
either mode. Ranked catalog coverage must be partial, even for lexical
hits and empty no-answer responses. A successful unranked cold scan that
finds its expected target may report complete but earns no catalog credit.
Normal partial ranked coverage is not a failed subrequest.
Errors and lexical-only fallback never qualify. No-answer and ambiguous
responses are diagnostic, not semantic positives.

Timing probes use Node module load hooks on the installed bundle in memory
only; no shipped code or on-disk package changes. They measure runtime tree
digest, embedLocal (including worker IPC), catalog access (including SQLite,
scope checks, authenticated snapshot and vector reads/decryption), lexical
matching plus fusion loop, ranking sorts, and live hit verification including
ancestor checks and lookahead. These are diagnostic wall times with probe
overhead, not a partition of total latency. Bundle anchor drift aborts the run.

## Original small-corpus evaluation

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

The lifecycle probe (not timed trials) checks the disposable scope immediately
after the initial semantic hit and again after restart. Expect one SQLite
database with both tables populated. Every snapshot must be a BLOB longer
than the 28-byte nonce and tag overhead; every vector must be a 1564-byte
BLOB (384 float32 values plus overhead). Shape does not prove authenticity.
The probe rejects the
synthetic filenames or query in catalog filenames or raw file bytes (UTF-8
and UTF-16LE), including sidecars. It does not inspect sibling keys. Passing
only rules out these literal markers, not every possible disclosure or
encoding. Retain separate authenticated encryption and tamper tests.
Only the final, cleaned downgrade is the documented operator procedure.

See the [Phase 5 development baseline](phase5-baseline.md). For CLI checks use a disposable HOME, OPENCLAW_HOME, OPENCLAW_STATE_DIR and OPENCLAW_CONFIG_PATH; never point the pinned CLI at a real profile.

### Supplemental aggregate report (#255)

Run `node scripts/semantic-eval/phase5-breakdown.mjs dev RAW_JSON ARCHIVE.tgz`
(or substitute the frozen split after qualification). Use trusted local files.
The archive digest must match the recorded run. Exit 0 means the original
gate passed, 1 means a valid nonpassing report (including development), 2
rejects invalid input. Keep raw trials private. Per warm50 semantic slice,
ranks count verified hits at positions 1–5. The denominator equals misses
(including invalid results) + late hits (≥1000 ms) + fastNonJoint (e.g.
lexical fallback without semantic evidence) + joint successes. The original
scorer remains authoritative; this view does not change any threshold.

The supplemental slice breakdown counts warm50 semantic requests with at
least one local inference worker start attempt (withStartAttempt), and how
many of those took at least 1000 ms end to end (slowWithStartAttempt).
These are requests, not processes or confirmed successful starts. A slow
request with a start is not proof of causation. Both counts are null for
older uninstrumented traces. No attempt is excluded from scoring, even
at the 32-frame retirement boundary. No process arguments are recorded.

For new installed hybrid and lexical runs, phase5-breakdown.mjs also reports cold and
restart process resources using the #252 observer: Node maxRSS (KiB),
largest sampled managed child VmHWM (KiB, Linux, every 50 ms; short peaks
may be missed, includes setup), and encrypted SQLite main-file length in
bytes at phase end. These are separate peaks, not simultaneous memory.
The lexical control selects filename_ranked with the same opt-in setup;
it is not a no-install baseline. Historical runs report null, as does a
lexical phase with no observed worker peak (not a measured zero). Sampling is
included in wall time. Neither model adaptation nor scoring changes are
enabled by resource reporting.

Collection validation (#255): run and score reject a failure-profile trial
without the mock's partial_failure marker and at least two HTTP envelopes.
The mock injects 403 starting at the second envelope. A generic error or
a request that never reached injection is not evidence of this outage.
This check does not change the frozen scoring formula or exclude trials.

For paired encoders retain a companion pin report alongside the benchmark:
`node scripts/semantic-eval/package-runtime-pins.mjs "$TARBALL" > pins.json`.
Use a trusted local archive and its corresponding checkout. Compare the
archive hash with the benchmark report before citing either. The frozen
report's model field identifies MiniLM only. The companion checks for
presence of expected download URLs, filenames, hashes and the runtime
tree pin in the shipped bundle; it cannot establish which code executed
or replace installed-route and runtime integrity tests.
