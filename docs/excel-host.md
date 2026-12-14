# Excel #195 — synthetic host instrumentation

[scripts/excel-pilot-host.py](../scripts/excel-pilot-host.py) is a synchronous
in-process library for a trusted host adapter, not an installed Gateway, model
runner, sandbox, or qualification result. Component checks from the checkout:

```sh
env -i PATH=/usr/bin:/bin python3 -I -S -B scripts/test_excel_pilot_host.py
```

Tests use deterministic clock ticks, repository-generated workbooks, and
in-memory evidence only. The full-stream shape test terminates every session
with a test timeout; it does not measure either arm.

## Adapter contract

Load with `runpy.run_path("scripts/excel-pilot-host.py")`. Construct one
`Study(model, protocol)` with a pinned model/version identifier and the exact
archived protocol bytes. The default clock is monotonic nanoseconds; injection
is for tests only. All callbacks must be serialized on the host thread.

- Call `study.run(session, driver)` once per fresh pseudonymous session.
  Setup builds a fresh fixed-timestamp workbook and absent new.xlsx before
  submission. The pinned manifest chooses the next case and arm. Exhaustion
  raises StopIteration. No session reuse, replacement or skipping.
- The host calls `driver(trace, arm, context)` at submission. Archive exact
  context bytes (compact sorted UTF-8 JSON with LF: task, sourceHash,
  destination, destinationPresent); use them as the shared case input.
  Keep common instructions and route differences frozen in the protocol.
  Bind the proper tools and isolated session; never expose Python objects,
  ledger, test fixtures' code, other sessions or oracle to the model.
- Invoke each actual tool through `trace.tool(callable, *args, **kwargs)`
  exactly once, including failures and readback. Do not count worker internals.
  Call `trace.continuation()`, `trace.approval()` (including denied requests)
  and `trace.question()` when those events occur under the frozen definitions.
  Pair `key = trace.wait_start()` with `trace.wait_end(key)` only for actual
  human waits. Overlap is allowed. Return at final receipt or raise at
  termination; the host seals storage and closes outstanding waits at finish.
  Driver results/errors propagate, never entering event JSON. Do not include
  review or cleanup inside the timed interval. Invalid or zero-duration traces
  cannot be exported; never add artificial time.
- Route provider reads through `trace.store.read("source.xlsx")` or
  `read("new.xlsx")` (None if absent). Capture `version()` at source read.
  Route each submitted create through `create(output_bytes, expected_version)`.
  Count every submission even on stale version or collision; count one
  effect per applied batch, not per row. Discard previews/no-ops upstream.
  Host-only fault settings `loss="before"` and `loss="after"` both raise
  TimeoutError but only the latter commits. Never retry uncertain writes.
  Host-only `apply(name, data)` simulates an external commit without dispatch.
  Versions hash the revision and named file digests, including destination
  presence. Even identical-byte commits advance revision. Storage state is
  known in this mock even if the caller lost the response.
- Before review retain `study.current`, inspect its sealed store and
  `snapshot()` (incomplete, not collector input), and independently reconcile
  typed results, persisted bytes, deltas and final claims per the
  [pilot oracle](excel-pilot.md). Call
  `study.review(review, questions)` with the exact [review object](excel-collection.md)
  including session and explicit hardStops, and one boolean unnecessary flag
  per technical question in order. No automatic success or inferred review.
  Preserve returned bytes unchanged in a new binary archive; each includes
  its LF. A reported or scorer-inferred stop blocks further runs. Stop
  immediately on incidents even before review; preserve incomplete evidence
  separately. Only complete reviewed streams go to the [collector](excel-collection.md).

The integrator must enforce approvals, route isolation, complete hook coverage,
termination, privacy, and separate durable archival. The store is not concurrent
or crash-durable and does not model Graph transport or access control. The host
cannot authenticate a callback, identifier, review, or model. No paid runs,
installed integration, or study results are supplied. To withdraw, remove the
host script, its test and this page; no runtime configuration changes.
