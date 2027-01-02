# Scoped filename evidence (#446)

A synchronized negative is a statement about a catalog, not about live inventory.
Only report it when coverage.catalog_no_match is true. Include the requested scope,
filters and coverage.catalog_as_of (UTC). No implication of global uniqueness.
Live metadata verification still applies to every returned candidate.

For an exact connection search, `catalog_oldest_contribution` (UTC) dates
only the oldest known valid contribution when coverage is partial
(`incomplete_coverage`) or stale (`overdue`). It is not a scope timestamp
or a negative result. Do not infer absence from either status. A busy
worker cannot certify a miss.

## Evidence and bounds

- onedrive-sync.ts persists complete targets only after the round ends, excluding
  incomplete projections and children walks. A unit timestamp is sampled when
  work begins, not the wall time of the last response. Use the minimum of those
  observations for completed feeds. Never advance the claim from a pending page.
- onedrive-catalog-search.ts checks current grants, binding and freshness. A
  supported explicit mount set requires checkpoints for all contributing feeds.
  Requiring the entire partition can conservatively withhold a narrower answer.
  A timestamp in the future or age >= 300000 ms is not fresh.
- Local drive roots with unknown shortcut discovery and trusted children walks
  remain partial. Parent delta and observed aliases do not certify remote coverage.
  A previously searched linked index can suppress redundant discovery for an
  empty partial answer only. It cannot grant access, verify a hit or date a miss.
- Stale or unavailable: do not infer absence. Check background health, narrow
  to a known path or wait for a successful refresh. Explicit exhaustive scans
  are separate. Respect acknowledgement and retry deadlines on every page.
- onedrive-catalog.ts caps each serialized snapshot at 16 MiB before encryption,
  not the database as a whole. On access, requested current/staging slots with
  changed revision, future write or age >= 24 h are removed first. The incidental
  sweep reads up to 64 rows, stopping at eight removals or 25 ms. This is not a
  wall-clock deletion guarantee for an idle store. No separate negative store.
- Regression anchors: catalog-worker.test.ts (provider deadlines, queue and stop),
  catalog-revocation.test.ts (startup purge, pending page cancellation, failed
  purge fence, sibling isolation), onedrive-catalog-search.integration.test.ts
  (410, restart, alias retarget, acknowledgement and 446 cases).

## Reproduce the controlled comparison

Run GRAPH_SCOPED_BENCH=1 npm test -- src/onedrive-catalog-search.integration.test.ts
-t '453: mixed' as one command. For 2c87ca2 append just the benchmark test to
that revision's fixture and additionally set GRAPH_SCOPED_BASE=1. Use isolated
empty OpenClaw state. The eight-file workload alternates 100 hits with 100
misses at 5 ms simulated transport delay. Report p95 and total calls per case.
Do not interpret component timings as Microsoft service guarantees.

## Private RC acceptance (separate operator step)

1. Record approved commit, archive SHA-256, installed version and previous archive
   digest privately. Verify both archives, preserve prior config and validate
   restoration in isolation before activation. Stop on mismatch or missing approval.
2. With the existing agent and unchanged grants, replay the nine prior hit checks.
   Compare exact drive/item sets, including last page and resumed searches.
   Never log names, IDs, paths, credentials or cursors publicly.
3. Check absent synthetic names in a normal scope, two authorized linked scopes
   and their union. Record status, timestamp, call counts and live completeness
   separately. Unknown discovery, inaccessible targets and stale or missing feeds
   must not certify absence. A partial response is not a passed dated-miss case.
4. Stop on identity drift, false evidence, unexpected enumeration or lost hits.
   Restore the verified prior package and configuration through the supported
   host installer, reload as required, verify version and repeat the hit controls.
   Publish only sanitized counts and limitations; leave unmet criteria open.

## Automatic connection catalog (#446)

First reader starts the catalog; last reader removal stops it. No separate setup.
For migration and rollback gates see the [connection
catalog boundary](ARCHITECTURE.md#approved-connection-catalog-boundary-446-solution-b). Advance root Delta to a terminal checkpoint
through validated pages; atomically publish rows, generation, checkpoint and
success time. Reconcile nested shortcuts separately by drive and item, preserving
aliases and rejecting cycles. On moves, retargets or deletions invalidate old
route evidence. Folder-only paginated reconciliation can support hits but cannot
prove coverage. Uncertain access quarantines affected records.

For a fully evaluated deterministic filename miss, require complete authorized
discovery and fresh terminal checkpoints for every relevant source, with no gaps.
Report the oldest contributing sync, never live absence. At 300000 ms age the
evidence is stale. An unresolved branch makes usable evidence partial; no usable
inventory means unavailable. A previous hit precludes a miss on the last page.
Ordinary misses never launch recursive inventory or rebuilding.

### Shared storage and cleanup

Measure freshness from the first request, publishing only after terminal
success. Freshness is separate from restart retention. The automatic queue
limits a partition to 1,024 roots and up to 1,024 targets, 300,000 rows and
96 MiB of charged row/checkpoint and staging data (including dormant bases).
These are accounting limits, not process memory or disk caps. The encrypted
store allows 32 MiB of plaintext for the compact payload or manifest, **plus**
up to 4,096 encrypted blocks of at most 512 KiB each, 512 MiB aggregate
plaintext. The queue budget still applies. These are not the separate
16 MiB scoped snapshot limits above.

Restart state binds the root IDs and authority digest to complete Delta
bases: drive/item IDs, opaque checkpoint, optional saved time, and rows
with item and parent IDs, basename, folder flag and, when needed, version,
shortcut target drive/item and listing-only marker. Parent chains reconstruct
paths; no full path, web URL, file body, query history or miss cache is
needed. Mixed filtered bases lose their checkpoint; staged pages and standalone
folder scans are memory-only. Restored feeds cannot prove current coverage.
Unreachable links drop out at reconciliation and publication.

On store reads and publications, discard the generation payload and blocks
at 24 hours since writing or on clock rollback. Restore skips individual
feeds aged 24 hours or dated in the future (saved time or generation write
time). This is lazy eviction, not a wall-clock deletion guarantee. No legacy
catalog is imported.

The registered worker reconciles without a search, including after restart.
A confirmed last-reader withdrawal or explicit account retirement clears
the account's stored payloads and blocks locally, even with no open lease
or provider request. Missing or invalid inventory is not proof of withdrawal.
Malformed or ambiguous session bindings quarantine the view without deleting
stored data; a valid explicit empty binding list withdraws all readers.
Successful dormant cleanup is cached per account and state directory for the
worker lifetime. Stop the worker before restoring files to the same directory
and restart it afterwards; an in-place restore may otherwise escape cleanup.
Storage failures retry on reconciliation. Revision tombstones and the host
identity epoch fence late writes; identity fingerprints, revisions, timestamps
and retry deadlines are scheduling or fencing state, not item data.
The host owns the private state directory and microsoft-graph-connections
subdirectory (0700), account SQLite files and rollback journals (0600).
WAL/SHM are refused. Logical cleanup is not secure erasure; operators must
protect and expire backups and any diagnostic copies separately. See the
[operator trust boundary](ARCHITECTURE.md#operator-trust-boundary-variant-c-2026-12-29).

### Folder fallback

The isolated pilot tries a folder listing after HTTP 501 from Delta.
For linked targets only, a Delta 403/404 requires an independent successful
metadata check of the exact folder before listing. A denied root never
authorizes traversal. The worker requests one children page per turn,
validates each next link against the current folder and walks local folders
by ID. Shortcuts schedule separate feeds. A completed listing replaces prior
rows in memory only; it has no Delta checkpoint and cannot certify a miss.
A restart discards staged listings. Only validated opaque Delta tokens
are stored; the current target supplies the endpoint on resume. Unsupported
checkpoint shapes cannot establish dated misses. Retirement does not remove host key material. Other provider-specific unsupported
responses are not yet qualified for fallback.

The original #446 exact-name pilot is not the current routing limit.
Follow the [registered decision map](ARCHITECTURE.md#scoped-search-decisions)
for eligible scoped exact and ranked hints. Ranked hits cannot prove absence. One file can have several verified alias paths. Additional physical
matches use an opaque continuation bound to the caller and search criteria.
Resume rechecks routes and rejects a replaced queue, changed revision or
changed result set. A terminal page does not certify complete inventory.
