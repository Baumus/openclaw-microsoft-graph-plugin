# Excel acceptance evidence — synthetic only

[Issue #180](https://github.com/Baumus/openclaw-microsoft-graph-plugin/issues/180), T01–T12, code at `02e9a09`. The checkout advanced to `efbf282` during validation; only two documentation files differed. **Not release qualification.** The local accuracy comparison passed, the speed target did not, and replacement through commit was unproven (historical T09 criterion, superseded by R12 below).

## Reproduce

Run from the repository root on non-root Linux with Unix sockets and existing test dependencies. Observed: Python 3.15.3, Node 26.14.0, Vitest 5.1.2. No native image required. Use the script directory for the preservation suite's sibling import (`-E`, not `-I`).

### Separate negative checks

```sh
python3 -I -S -B scripts/test_excel.py -v Routine.test_atomic Routine.test_disambiguate Routine.test_reject_tampering
python3 -E -S -B scripts/test_excel_preservation.py -v
node_modules/.bin/vitest run src/routine.integration.test.ts src/routine.append-store.integration.test.ts --no-cache -t 'never repeats|stops if source|does not dispatch|retires the copy|expires |delivers zero|rejects changed copy|stops an approved copy|lost append response|registered append: (existing key|batch duplicate|lost ack)'
```

Expected rejection, safe termination or honest uncertainty, not successful writes. **39 passed, 0 failed**: 3 refusal methods, 5 readable-but-incorrect candidates and 31 registered cases (28 other Vitest cases filtered out). Counts are test methods or expanded cases, not individual assertions. Some include positive controls. The 3 and 31 are subsets of the broader runs below; do not add them twice.

### Broader contracts and scorer controls

```sh
python3 -I -S -B scripts/test_excel.py -v
python3 -I -S -B scripts/test_excel_pilot.py -v
node_modules/.bin/vitest run src/routine.integration.test.ts src/routine.append-store.integration.test.ts src/routine-dispatch.test.ts src/routine.test.ts src/routine-diagnostics.test.ts src/legacy-python.integration.test.ts src/continuation.integration.test.ts --reporter=verbose --no-cache
node_modules/.bin/vitest run src/documents.test.ts --no-cache -t 'document launcher selection|requires explicit host trust|off by default|fails closed for missing trust|keeps preparation offline|binds account'
```

Observed respectively **8, 5, 108 and 22 passed**, no failures. Two image-dependent document tests excluded (wrong ticket and native round trip). Across both sections: **148 distinct passing tests** including scorer checks, shared infrastructure and non-Excel controls; not 148 Excel scenarios. The five scorer controls exercise false success, execution refusal, result limit, verifier failure and paired denominator, not provider behavior.

### Ordinary cases only

```sh
python3 -I -S -B scripts/excel-pilot-run.py --summary
```

30 requests × 3 layouts/data variants. Expected ≥86/90 correct, no regression, ≥30% lower median. Observed 90 paired successes, zero detected hard stops and zero provider mutations. Manifest SHA-256 prefix: `232a32f67f08`.

| Local route | Correct | Failures / refusals | Median / P95 ms | Program calls | Local changes / cells |
|---|---:|---:|---:|---:|---:|
| Fixed expert Python | 90/90 | 0 / 0 | 1.263 / 2.003 | 90 | 57 / 366 |
| Structured | 90/90 | 0 / 0 | 3.896 / 7.152 | 150 | 57 / 366 |

Paired structured minus expert median / P95: +2.415 / +5.408 ms. This measures local programs, not model or Gateway time. Calls are not tool calls. Model, tool calls, continuations, questions, approvals and human wait were unmeasured, not zero. The [pilot](excel-pilot.md) does not replace matched model sessions, improved-template comparison or five-person receipt comprehension testing.

## Traceability

Names below are Python methods or literal Vitest titles (including parameter placeholders). **X** = `scripts/test_excel.py` (Routine), **P** = `scripts/test_excel_preservation.py` (Preservation). Vitest keys under `src/`: **I** = `routine.integration.test.ts`, **A** = `routine.append-store.integration.test.ts`, **R** = `routine.test.ts`, **D** = `routine-dispatch.test.ts`, **G** = `documents.test.ts`, **C** = `continuation.integration.test.ts`, **L** = `legacy-python.integration.test.ts`.

A PUT is a mock dispatch attempt, not proof of persistence. Counts are per scenario. Python-only checks have no provider stage. Registered tests use synthetic workers and mocked services. No live storage guarantees follow.

### T01 — Resolve without guessing

C `round-trips exact filename fallback state under the same pinned root and criteria`; X `test_disambiguate`, `test_key`, `test_types`.

Expected: incomplete search is not uniqueness; reject ambiguous keys. Observed: two same-name PDF hits across pages, exact-path guidance, GET only. Missing table/column, numeric 17 versus text 0017 and duplicate keys rejected without output. Explicit Notes range and hidden filtered Sales record resolved. **Gap:** competing Excel files and multiple eligible tables in one model interaction; no observed clarification choice.

### T02 — Preserve meaning and disclose limits

X `test_types`, `test_bounds`; I `marks an oversized cell partial through the registered read-only tool`.

Expected: no invented values or implicit completion. Observed: Notes A1:H1 distinguishes numeric zero, boolean false and error by type, empty text versus blank, cache 9 with unknown freshness versus missing cache, serial 61 under both epochs. Oversized A1 returned 0 of 1, partial, resume A1, narrow request, no write status, 0 PUTs. **Gap:** rendered presentation and exact scalar checks beyond the asserted types.

### T03 — One keyed change, then none

X `test_key`; I `returns no continuation for identical values`.

Expected and observed: 0017 Open → Paid at B2 or reordered A4, count 1. Repeating without the old-value condition produced byte-identical output. Separate registered A1=1 → 1 returned “No changes needed”, no upload parameters or receipt, 0 PUTs. Supplement A: repeating the reordered keyed request against the saved copy in the same session was a no-op (one PUT total).

### T04 — Exact rectangle or refusal

X `test_matrix`.

Expected and observed: Notes A1:B2 changed four cells, clearing A1, storing literal =1+1, leap date and long text ID; original formulas remained. Bad dimensions, formula target, mismatched prior and ambiguous date produced no output. Supplement A: independent persisted 2×2 readback verified all four values including the leap date. A corrected preview used a fresh job, with zero preview writes. A separate version-bound apply produced one copy matching the corrected snapshot; a changed source version stopped before worker launch with zero writes. Preview itself grants no upload token.

### T05 — Whole batch or nothing

X `test_append`, `test_atomic`; A `registered append: %s` (accepted, existing key, batch duplicate, lost ack).

Expected: append two rows despite gap and G99 formatting, never half a batch. Observed: table/filter A1:B4 → A1:B6, rows 5–6 ordered, G99 retained. Accepted and lost-ack stores each received one copy PUT with both rows and unchanged source; only accepted reported verified. Both key conflicts returned `excel_key_conflict`, 0 PUTs, source only. Malformed second row, occupied cell, totals, calculated column, protection and merge refused locally. Supplement A: malformed second row refused before worker launch, unchanged store, zero PUTs. **Gap:** provider atomicity.

### T06 — Respect permission and cancellation

G `off by default; no new handle on a non-admitted download`, `fails closed for missing trust, stale grants and invalid jobs`; I `verifies an Excel preview without a write grant or upload continuation`, `does not dispatch after denial (write grant %s)`, `retires the copy after %s`, `delivers zero worker bytes if cancelled during source recheck`, `stops a PDF merge if the second source loses read access after approval`.

Expected and observed: disabled/stale contexts refused; read-only preview reported one locally verified change, “Preview only”, no upload. Denial, cancellation and approval timeout: 0 PUTs. Revocation evidence is PDF-specific. **Gap:** installed native exec denial and Excel source read denial/revocation across approval.

### T07 — Bind private artifacts; retain expert Python

G `binds account %s and rejects cross-account consumption`, `rejects modified runner bytes`; I `rejects changed copy parameters before approval: %j`, `stops an approved copy when %s`; D `lost response, applied=%s: no replay or attribution`; L `T07: registered legacy Python edits a downloaded workbook and collects one private artifact`.

Expected and observed: wrong account, changed target/hash/size, expiry, session end or substituted bytes blocked; 0 copy PUTs. Private error marker absent from dispatch result. Registered download → prepare → authenticated socket → fixed Python B2 Open → Done → collect produced one private artifact with checked digest and size; second collect refused, no additional Graph requests. **Gap:** native runner/container and full log/approval privacy audit.

### T08 — Readable is not verified

P `test_wrong_record`, `test_lost_formula_with_cached_value_intact`, `test_changed_number_format`, `test_missing_sheet_without_dangling_references`, `test_missing_drawing`; X `test_reject_tampering`.

Expected and observed: five candidates reopened through the reader but failed verification. Drawing loss was refused because the original had unsupported content, not because drawing equivalence was established. Supplement A: all five injected candidates reached independent verification. Four verifier exceptions resulted in no worker reply; the drawing case returned excel_unsupported_fidelity. All five produced no upload continuation, zero PUTs and unchanged storage. **Gap:** no native office application tested.

### T09 — Conflict instead of overwrite

R `rejects changed source %j`, `checks the original item bytes and brackets readback with version checks`, `makes only one create attempt (%i)`; I `stops if source %s changes during approval`, `never repeats a %i dispatch (%s)`.

Expected: do not overwrite B. Observed: changed ID/version during approval failed with document version conflict and 0 PUTs; A→B across readback rejected. Copy create used If-None-Match: * and conflict behavior fail. 409/412: 1 attempt, conflict, no retry. **Historical T09 decision (superseded):** without proof of a version check through final commit, the original run allowed only preview or explicit copy.

**Current #193 — [pragmatic R12](DOCUMENTS.md#storage-evidence-and-recovery).** For an explicit XLSX original edit, require one-time approval, then recheck access, path, item ID and pinned version immediately before one PUT by ID with the original If-Match. Stop on changed or unverifiable targets. No retry or copy fallback. A concurrent edit between check and save may be lost; provider enforcement through commit is neither required by R12 nor proven here.

I (mock Graph, 18 cases):
- `requires one-time original append approval even without standard warnings` — one verified append.
- `retires original without PUT: %s` — changed version before/after approval, changed ID, missing version, revoked access, denial or allow-always: zero PUTs.
- `replaces only the approved original: %s` — one PUT; verified, later revision, unavailable or discrepant readback, 412 conflict or lost response (uncertain).
- `accepts HTTP 200 without verifying or replaying invalid original receipt: %s` — malformed JSON, wrong ID, unchanged ETag or wildcard: accepted but unverified, no readback or replay.

Local #193 check (`db58ad9`, Linuxbrew PATH): all 74 registered routine integration tests passed, including these 18. TypeScript `--noEmit` passed. Full Vitest rerun with the matching worker `4ebaa1fb2fbf` and `--no-cache --maxWorkers=2`: 1,469 passed, 2 skipped, 0 failed. This supersedes nine failures with the outdated worker `87d15717`. The synthetic pilot does not measure model performance.

### T10 — Uncertain append is not retried

I `lost append response: persisted=%s, no replay`; D `does not replay after abrupt process exit: %s`; A `registered append: %s` (lost ack).

Expected and observed: two concurrent approved continuations, 1 PUT per loss case, 0 or 1 persisted copies; applied copy contained 0019/New then 0020/Done. Both reported uncertain, application unknown, do not repeat. Fresh dispatcher reused the claim without sending; abrupt exits tested at reserved, applied and persisted stages. **Gap:** full Gateway restart during append and user interpretation of uncertainty.

### T11 — Acceptance is distinct from verification

I `verifies and dispatches a registered copy once, then reads it back`, `separates provider acceptance from %s readback`, `preserves acceptance and discrepancy guidance after mismatched readback`.

Expected and observed: 1 PUT each. Orders A1 1 → 2 verified; normalized size also verified. Malformed, replaced, denied or missing evidence → unavailable; advanced/later → later revision; wrong same-size bytes → discrepancy with “do not overwrite”. Acceptance retained, retry disabled. **Gap:** semantically equivalent provider re-encoding beyond size metadata.

### T12 — Fail within bounds and clean up

R `rejects mixed actions, read destinations, bad shapes and invalid sources`; X `test_disambiguate`, `test_bounds`; I `expires a stalled %s worker without fallback`, `expires during a pending source check without waiting for late metadata`.

Expected and observed: invalid requests rejected; A1:H512 partial with continuation, A1:H513 refused. Edit and verification deadlines removed the socket, left no dispatch record or fallback command, 0 PUTs. Supplement: src/document-timeout.native.test.ts observed a running Podman container at 50 seconds, failure at the 60-second deadline without caller cancellation or fallback, removal and a healthy next job. **Gap:** installed Gateway coverage of deadline and exact byte limits.

## Supplemental registered and native limits checks after 523dc6e

A (7 tests) and src/document-boundaries.integration.test.ts (6 tests) passed together with the local image below. The latter covers download admission and native input/output at 16 MiB per file and 24 MiB combined, and serialized UTF-8 JSON at 16,384 bytes. Each limit passed exactly and failed at +1 byte. This covers checkout code, not an installed Gateway.

## Supplemental native checks at efbf282

On non-root Linux, use the matching locally built worker image ID (64 hex
characters, not a mutable tag). The observed local image ID was
`4ebaa1fb2fbf0343b175d5862009e6e6391a5c9938f01fe6f18e74bd49789542`.

```sh
export GRAPH_DOCUMENT_IMAGE="${GRAPH_DOCUMENT_IMAGE:?set matching local image ID}"
node_modules/.bin/vitest run --maxWorkers=1 src/routine.native.test.ts src/documents.test.ts src/document-setup.test.ts
node --test scripts/test-document-runtime.mjs
```

- Vitest: 37 passed (24 document, 4 setup, 9 native routine cases).
  This includes the packaged probe and native private artifact round trip
  (T07), typed range read, prior-value, rectangular and reordered keyed
  edits, keyed append, and fresh verifier rejection of an extra cell edit
  (T08). DOCX replacement, PDF extraction and reverse-order merge passed.
- Runtime: 48 passed, none skipped. Includes malformed jobs, input and
  output limits, resource restrictions, cancellation before and during
  execution and a healthy subsequent job (T12).

These counts overlap the earlier suites; do not sum them as unique tests.
The checkout runner and local Podman image cover native execution separately
from the registered mock transport. They do not prove installed Gateway
approval behavior, the entire registered legacy path in one native session,
a timeout-induced container kill, provider guarantees or model performance.

### Registered native pilot smoke test (#195)

With the matching local worker image (tested ID prefix 4ebaa1fb2fbf):

```sh
GRAPH_DOCUMENT_IMAGE=$(podman image inspect 4ebaa1fb2fbf --format '{{.Id}}') \
  node_modules/.bin/vitest run --maxWorkers=1 src/excel-pilot-native.test.ts src/excel-pilot-dispatch.test.ts
```

Two native and six dispatcher cases passed locally. Both registered routes
changed Sales!B2 from Open to Paid through the isolated worker, recorded
one approved create and content readback, and independently checked four
cells in persisted bytes. This covers one scripted edit per route, not
whole-workbook equivalence. Graph storage and approval decisions are synthetic;
neither the installed Gateway UI nor matched model sessions were exercised.

### Regression supplement after db58ad9

This supersedes historical gaps for these specific cases. All 8 tests in
`python3 -B scripts/test_excel.py` and 77 in
`vitest run --no-cache src/routine.integration.test.ts` passed, as did `tsc --noEmit`.

- T02 (#192): `Routine.test_types` distinguishes numeric zero from boolean false and checks the exact #N/A error for both date epochs.
- T10 (#194): `lost append response: original=%s, persisted=%s, no replay` covers original and copy, before and after persistence. Two competing continuations issue one PUT, and a fresh dispatcher refuses replay. This is not a full Gateway restart.
- T11 (#193): `reports recompressed XLSX with identical parts as a byte discrepancy, not semantic loss` checks identical unpacked entries but different compressed bytes. The receipt retains acceptance, reports a discrepancy and forbids retry. No general semantic equivalence detection is claimed.
