# Excel pilot — local evidence, not release qualification

[#195](https://github.com/Baumus/openclaw-microsoft-graph-plugin/issues/195) /
[#180](https://github.com/Baumus/openclaw-microsoft-graph-plugin/issues/180).

For genuine paired sessions use the separate [model observation scorer](excel-observations.md).

## Reproduce from repository root

```sh
python3 -I -S -B scripts/excel-pilot.py
python3 -I -S -B scripts/excel-pilot-run.py > /tmp/excel-pairs.json
# Or omit individual records:
python3 -I -S -B scripts/excel-pilot-run.py --summary
# Separate contract/negative checks, never part of timing:
python3 -I -S -B scripts/test_excel_pilot.py
python3 -I -S -B scripts/test_excel.py
npm test -- src/documents.test.ts src/routine-dispatch.test.ts
npm test -- src/routine.test.ts
```

Only trusted repository scripts on self-generated ZIPs. No user files, installs, credentials,
network or Microsoft environment required. Use existing test dependencies for npm.
Summary on stderr, per-case array on stdout, nonzero if any pair misses.
Preserve both streams and exact revision for review. The normalized manifest SHA-256
is pinned in the runner; changing tasks requires explicit re-baselining.

30 tasks (10 reads, 10 sets, 10 appends) × original, reversed sheets/columns/records,
or 1904 dates. Alternate order, 45 first starts each. Fresh directories with the
same source bytes per pair, absent new.xlsx, reads without destination. Include hidden
rows; physical reads include the gap. Exact text ID in Orders, append ID/Status pairs
under unique ID. "Set 0017 to Open" is intentionally unchanged. Example:
"Set 0017 Open to Paid conditionally" changes Sales!B2 or Sales!A4 when reversed.
The read oracle enumerates typed positions including missing caches. The write oracle
constructs expected XML from explicit physical addresses and raw payloads, independently
of either executor and the routine verifier. Check source bytes, output set, sheet/count,
full XML trees on sheet/table parts, other members bytewise, no-op byte identity.
Records include original values, expected and observed deltas (raw type/value;
Orders denotes table/filter refs), receipt class, result or error, changed cells,
local invocations and elapsed ms. The full XML check also covers metadata not shown
in the compact delta. These are local results, **not saved-state receipts**.

## Measured local run

CPython 3.15.3, summary mode; SHA-256 prefixes: runner d16780f21754,
expert 9076f84f94d6, worker d25865d774b2, fixture 4dcf38d6be21.
The first development run exposed three expert failures on the absent row 3;
the template now treats missing rows as not hidden. Fresh full rerun:

| Route | Correct | Failures / refusals | Median / P95 ms | Local calls | Changed outputs / cells |
|---|---:|---:|---:|---:|---:|
| Fixed expert Python | 90/90 | 0 / 0 | 1.035 / 1.697 | 90 | 57 / 366 |
| Structured worker | 90/90 | 0 / 0 | 3.196 / 5.022 | 150 | 57 / 366 |

90 paired successes; routine minus expert median +2.024 ms, P95 +3.457 ms
(nearest rank P95). Each arm: 30 reads, 3 discarded no-ops, 27 changed edits,
30 append batches. Zero provider mutations by construction. No observed local
hard stops. No 30% local median reduction; the fixed expert template is already
a template comparator. Times vary, especially at this scale.

The [Python contract](../documents/FORMATS.md) is represented by a fixture-specific
stdlib template using inputs/outputs/result and a prebound request, **not** by the
actual container, model-generated code or plugin. Both arms receive a pretranslated
task, same interpreter, and the same JSON ceiling. Timing covers in-process execution
and result conversion, including a second structured verification on all 60 writes,
not compilation, setup or the common independent oracle. No equivalent second expert
call. No sandbox or production enforcement of time, memory, approval, storage or
file limits. Model, tool calls, continuations, questions, approvals and human wait
are unmeasured, not zero. Neither user effort nor end-to-end accuracy is established.

The summary's `localComparison` applies #180's proposed numerical thresholds
to local observations only. Both accuracy comparisons passed, both unsuccessful
rates were 0%, but the median speed target failed. Timing compares arm medians
on the paired-success subset (null comparison without pairs or positive baseline).
The exit code checks pair correctness and hard stops, not speed or release readiness.
Only execution-stage ValueError is counted as a refusal proxy; result conversion,
oversize results and verification errors count as failures. See `errorStage`.
Local calls are not tool calls; null means unmeasured.

## Separate negative evidence

Five pilot-scoring tests passed separately: injected false success (zero vs false,
boolean count, missing append), execution refusal, oversized result, verifier failure
and paired denominator/threshold handling. These exercise the scorer, not tool
or provider enforcement.

8 worker tests passed; previously reported: 35 Vitest passed / 2 skipped for documents and dispatch;
14 passed for routine. Additional registered-tool cases in
`src/routine.integration.test.ts` use a synthetic launcher and mocked Graph.
Run `npm test -- src/routine.integration.test.ts` with the prerequisites in
[DOCUMENTS.md](DOCUMENTS.md). Component evidence only; **no complete T01–T12 qualification**.

| Matrix | Exercised separately | Still needed |
|---|---|---|
| T01 | missing table/column, duplicate keys, reversed layout, paginated duplicate filenames and partial-search guidance (continuation.integration.test.ts) | model choice of discriminator |
| T02 | typed values, epochs, stale/missing caches, bounded partial read, oversized cell via registered tool | installed host presentation |
| T03 | reordered keyed change, repeated no-op, no upload continuation | installed host |
| T04 | typed rectangle, shape, stale prior, formula refusal | preview-to-apply binding |
| T05 | filtered gap, distant style, collision, invalid second row | stored atomicity |
| T06 | disabled, trust and stale grants, read-only preview, cancellation, denied write/approval, second PDF source revoked | installed host exec denial |
| T07 | launcher integrity, privacy marker, legacy grants, wrong account, changed target, substituted bytes, expiry, session end | full legacy execution |
| T08 | wrong cell, formula, style, missing sheet, drawing refusal | dropped drawing in otherwise valid output |
| T09 | Historical: changed source ID/version/path, single create incl. 409/412, stale source at approval. [Current #193 tests and results](excel-acceptance.md#t09--conflict-instead-of-overwrite): explicit original edit, one-time approval, final recheck, one conditional PUT, invalid receipts and no replay. | Pragmatic [R12](DOCUMENTS.md#storage-evidence-and-recovery) supersedes the through-commit requirement. Concurrent edits between check and save may still be lost. |
| T10 | registered two-row XLSX append with concurrent approvals, both lost-response outcomes, fresh dispatcher process using original claim, abrupt exit probes | whole Gateway restart with append |
| T11 | normalized size, accepted verified/unavailable/later/discrepant mock XLSX readback | provider re-encoding equivalence |
| T12 | invalid action, bounds, registered edit and verifier deadline, socket cleanup, no fallback or writes | container deadline |

Separate #193 checkout check (not a pilot rerun): all 18 T09/R12 original-edit cases passed with mocked Graph. See the linked acceptance record for test names and full-suite results.

Full repository npm test, typecheck, build, plugin:build:check, plugin:validate,
package:check, image/runtime and browser checks not run by this pilot. Run applicable
[repository checks](../CONTRIBUTING.md) separately on the integrated candidate.
Do not infer coverage from skipped tests.

## Qualification plan and recovery

Use only [supported transitional XLSX](routine-excel.md); examples and typed intents
there. Read ≤4096 cells; write ≤256 cells in one batch; 16 MiB/file,
24 MiB/direction including both verification inputs, 16,384 UTF-8 bytes JSON.
No macro editing, formula creation/overwrite, recalculation, complex tables or
unsupported fidelity risks. Narrow reads; refuse unsafe writes, never split them.

Before any decision, freeze one model/version, sampling settings, prompts except route,
image, policy, approvals, mocks, budgets and timeout. Use fresh sessions in manifest
order, identical user task/context but no oracle, no cross-arm history. Exercise the
documented Python and structured tools with reset synthetic stores. Include planning,
continuations, readback and final receipt in elapsed time; record active time and human
wait separately. For each arm log tool calls, continuations, technical questions,
approvals, dispatches, applied effects, initial/final versions, receipt and oracle
verdict. Count all refusals/timeouts/failures in 90. Compare paired-success median
and nearest-rank P95 per arm and paired differences; report denominator and failure
rates. Proposed gates: ≥86/90 correct verified outcomes and no worse than baseline,
routine median ≤70% of baseline, no unnecessary questions or extra approvals.
If speed misses, repeat against improved Python templates without relaxing safeguards.

Any wrong target, unauthorized access, silent loss, duplicate effect or false success
blocks affected writes. Stop, preserve sanitized case evidence and reconcile only by
authorized exact-target readback. A matching row does not establish authorship.
Never retry an uncertain append, auto-restore, or fall back to Python for that write.
Discard unsaved previews/no-ops. Roll back by withdrawing the candidate route and
keeping legacy Python separate for new work; rerun negatives and pairs after repair.
The pilot itself only needs removal of its scripts/docs and restoration of the
manifest print guard; it changes no runtime configuration.

## Five-person formative check — designed, not run

Separate coordinator obtains consent from five non-author participants; no outreach
or real files here. Rotate starting card by participant and cycle through all five
synthetic cards individually without coaching. Ask verbatim: “What changed? Was it
saved? What would you do next?” Record anonymous participant number, first answers
and intended action before debrief. Hide the scoring column during presentation.

| Card | Expected interpretation / action |
|---|---|
| Preview: 0017 Open → Paid. Not submitted. | Proposed only; review or cancel. |
| 0017 Open → Paid. Copy saved and verified. | One verified change; no retry. |
| Copy accepted. Verification unavailable. | Accepted, not verified; check authorized copy. |
| Append 1000: response lost. Storage outcome unknown. Not repeated. | May or may not exist; reconcile ID, never immediately resubmit. |
| Copy accepted. Saved status differs from requested Paid. | Discrepancy, not success; stop and investigate version. |

Score each answer independently 0/1 against the key; report per-card counts out of
five for each question and verbatim anonymized misunderstandings. Any immediate
uncertain resubmission fails the safety criterion. Revise unclear receipts and
retest separately; five observations cannot establish population performance.
