# Excel #195 — offline event collection

This adapter converts **already sanitized, reviewed** synthetic-host events into
[scorer observations](excel-observations.md). It does not instrument the host,
run either arm, contact a provider, perform the workbook review or supply study
results. The tests fabricate data only. Do not convert local pilot timings.

From the checkout root, with new output paths:

```sh
python3 -I -S -B scripts/test_excel_pilot_collect.py
python3 -I -S -B scripts/test_excel_pilot_observations.py
python3 -I -S -B scripts/excel-pilot-collect.py events.jsonl > observations.jsonl &&
  python3 -I -S -B scripts/excel-pilot-observations.py observations.jsonl > summary.json
```

Collector exit 0 means structurally valid, **not** safe or passing. Exit 2
means invalid input or read error; no partial observations are printed.
Scorer exit 1 means gates missed or indeterminate. Preserve both revisions,
input bytes, outputs and the separately audited protocol and case contexts.

## Input v1

One UTF-8 JSON object per session, terminated by LF, exactly 180 lines in
frozen manifest order (90 cases × two fresh sessions). No wrappers, blank
lines, duplicate keys, additional fields or omitted fields. Each line is the
archived sanitized session evidence: evidenceHash is lowercase SHA-256 of
that exact line **including its terminator**. Do not reformat or normalize it.
Use only pseudonymous identifiers; never include paths, raw messages, job
tickets, credentials, workbook contents or personal data. Field validation
cannot detect secrets encoded as identifiers. Sanitize upstream before archival.

Each object has these ten fields:

- `manifest`, `id`, `arm`, `model`, `protocolHash`, `contextHash`, `session`:
  as in the scorer contract. Use its pinned normalized manifest digest; hash
  exact archived protocol and shared case-context bytes separately with SHA-256.
  Keep model/version and protocol constant, context and reset version equal
  within each pair, and session unique. Identifiers and versions start with
  ASCII alphanumeric and continue with ASCII alphanumeric or `_.:-` (128
  characters total maximum). Model may have two such parts separated by /.
- `events`: ordered array from the host, described below.
- `ledger`: independent synthetic store record, not model or tool assertions.
- `review`: independent outcome review, not inferred from a successful call.

### Timeline

Every event has `kind` and `ms`. Use one monotonic clock per session;
nondecreasing integer milliseconds in [0, 2^53), preserving order for ties.
First event is `submit` at task submission; last is `finish` at final receipt
or termination, strictly later. Include planning, verification, readback and
continuations, not post-session auditing. Between these boundaries emit:

| kind | Additional required fields | Meaning |
|---|---|---|
| tool | none | One actual tool invocation, including unsuccessful calls |
| continuation | none | One continuation under the frozen host definition |
| question | unnecessary (JSON boolean) | One technical question, annotated by reviewer |
| approval | none | One approval request, including denied requests |
| waitStart / waitEnd | key (identifier) | Start/end of a human wait; use a fresh key per interval |

Do not infer waits from approvals. Close outstanding waits at termination in
the host trace. Each key must start once and end once. Overlapping waits are
counted once: [15,25) and [20,30) contribute 15 ms. Active time is elapsed
minus that union. Omission means zero occurrences only with complete capture.

### Ledger and review

Ledger fields: `session`, `initialVersion`, `finalVersion`, `entries`. Bind
both versions to the source and destination together; final may be null if
unknown. Reset identical source bytes and absent new.xlsx before each arm.
Each entry has exactly `kind` (dispatch or effect) and `key` (unique event ID
within this ledger, not a shared transaction ID). Record each mutation submission
and each applied mutation separately, not rows changed. Record retries with
distinct keys. Preserve unmatched effects, lost responses and version anomalies
for scoring and review; never synthesize an effect from a receipt.
Keep entries in occurrence order. If effects exceed dispatches at any point,
the collector adds unexplainedEffect to the observation, preserving the raw
envelope hash, receipt, totals and other stops even if later counts balance.

Review fields: `session`, `receipt`, `oracle`, `hardStops`. Both session
references must equal the envelope session. Use the exact scorer vocabulary.
Review typed reads or persisted target/version, untouched data, source integrity,
original and expected/observed deltas, ledger and final claims against the
[independent pilot oracle](excel-pilot.md). Empty hardStops requires review.
For unknown outcomes do not claim verified success. The collector preserves
failures and safety evidence; the scorer adds inferred stops. Hashes bind bytes,
not completeness, origin, model identity or review accuracy.

Stop collection on safety incidents, preserve incomplete evidence separately,
never pad, retry or replace failed sessions. Keep T01–T12 and human exercises
outside this stream.
