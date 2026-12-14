# Excel pilot: private supervisor protocol v1

Synthetic fixtures only. This coordinator connects [Study](excel-host.md) and
[independent review](excel-review.md); it does not run models or tools. Test with
`python3 -I -S -B scripts/test_excel_pilot_bridge.py`. Test streams (including
180 timeouts) are **not measurements**.

## Transport

From a trusted checkout on Linux, spawn `python3 -I -S -B scripts/excel-pilot-bridge.py`
directly, no shell, sanitized environment, private anonymous stdin/stdout pipes
or inherited Unix socket pairs. Keep stderr separate. One trusted supervisor
owns both directions; never grant a model, tool or worker access to this channel.
Do not pass credentials, paths, code, transcripts, or non-synthetic files.
Descriptor checks do not authenticate the supervisor or guarantee exclusivity.

Send one UTF-8 JSON object plus LF, await one reply before sending another.
Exact keys, no duplicates. Every request has `op` and integer `seq` (0 then +1
across the entire study); all except init also carry the current `session`
(unique pseudonym chosen at start, repeated verbatim). Every reply echoes
`seq`. Below, only additional fields are listed; blank replies are acknowledgments.
Byte fields use canonical padded standard base64 (Node Buffer). No caller timestamps.

## Exchange

1. **init** `model, protocol` (pinned identifier and exact archived protocol
   bytes) → `manifest, total` (digest and 180). Freeze configuration and
   approval policy as in [observations](excel-observations.md).
2. **start** → `id, arm, context` (exact context bytes). Prepare fresh isolated
   state before start. Submit starts the clock inside Study; include the bridge
   round trip, planning and all subsequent work. Archive context unchanged.
   Present only shared task/context and frozen route instructions, not case ID,
   oracle, trace or ledger. Interpret append tuples as Orders ID/Status pairs.
3. **tool** opens one actual invocation; **toolEnd** closes it even on failure.
   Serialize calls, never nest. Inside or outside a tool, send **continuation**,
   **question**, **approval** (including denials), **waitStart** → `key`,
   **waitEnd** `key` as observed. Only actual human waits count. Do not count
   worker internals or provider callbacks as separate model tool calls.
4. Only inside a tool: **metadata** `name` (source.xlsx or new.xlsx) →
   `size, eTag` (both null if absent; otherwise byte length and source SHA-256
   or destination combined store version). No workbook bytes. Use this for
   Graph metadata GETs, never as a create pin or readback. Only Graph content
   GETs (by path or ID) use **read** `name` →
   `data, version` (bytes or null; combined store SHA-256). **create**
   `expected, data` submits new.xlsx only, after reading source.xlsx. Pass the
   original source-read version, not a refreshed pin. Reply: `version, stop`
   or `error, stop` (stale or exists). Failed creates still count. On stop,
   only toolEnd, finish and review remain; do not retry. Preserve actual
   submitted and read-back bytes privately for review. No external mutation
   or fault injection endpoint.
5. **finish** outside a tool at final receipt or termination → `snapshot`
   (sealed, not collector input). Close outstanding human waits automatically.
   Stop immediately on incidents. Preserve incomplete evidence separately.
6. **review** `receipt, hardStops, claim, questions` from an independent
   reviewer, not the agent. Use the [review schema](excel-review.md), null for
   absent claims, explicit stop array and one boolean unnecessary flag per
   technical question. No supplied oracle verdict. Success additionally requires
   a source content read and, for savedVerified, a nonempty destination content readback.
   Reply: `record, stop, complete`. Append decoded record bytes including LF
   unchanged to a new private archive. Stop overrides complete; otherwise
   repeat start until complete. Only a complete non-stopped stream goes to
   the [collector](excel-collection.md).

Exit 0 means collection finished, not that gates passed; 1 means reviewed
stop; 2 means invalid/incomplete stream. Treat EOF, signal or missing reply
as incomplete. Never pad, replace or resume failed sessions. Preserve genuine
timeouts/failures through finish and review when evidence is intact.

## Limits and remaining duties

512 KiB per frame including LF, 1,024 requests and 16 MiB combined traffic
per session, 256 KiB nonempty protocol or workbook. Synthetic output only:
≤64 stored/deflated UTF-8 parts, ≤2 MiB declared expanded total, no NUL or
DOCTYPE. Unsupported packages abort review; these restrictions are not a
sandbox. Process alarm 24 hours; supervisor must enforce shorter frozen
session and I/O deadlines, resource isolation, durable archives and cleanup.
No crash recovery. Supervisor must enforce real tool routes, approvals,
hook coverage, exact-target evidence and reviewer separation. The bridge
cannot attest those properties or distinguish fabricated callbacks.

## Local TypeScript supervisor

`scripts/excel-pilot-supervisor.ts` runs the bridge with caller-supplied
driver and review callbacks. Spread `...pilotDriver(ports)` into the supervisor
options for registered tools. Before sending start, the supervisor prepares
the private state directory, fetch isolation and registration using only the
new session ID and cancellation signal. The returned driver binds the arm
and context only after submission. After the finish snapshot it closes the
dispatcher (session-end hooks, global restoration, directory removal) before
review. Setup, measured drive, cleanup and review each get a separate
monotonic budget of `deadlineMs`. Driver failure aborts the session and still
attempts cleanup; a failed or overdue phase stops the study as incomplete.
Do not reuse an isolated worker with unsettled callbacks. Question and
approval waits stay inside drive; only human interactions open wait intervals.
The plain `drive` callback form remains for tests without host setup.
Driver exchanges have at most five seconds or the remaining driver budget,
whichever is shorter. Synchronous work cannot be preempted in-process:
late results are rejected, not counted. Use isolated workers for untrusted
work. The synthetic callbacks in `src/excel-pilot-supervisor.test.ts`
exercise the protocol, not model performance or reviewer independence.
