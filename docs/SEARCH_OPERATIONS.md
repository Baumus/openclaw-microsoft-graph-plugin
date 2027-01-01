# OneDrive search operations

The [connection catalog](ARCHITECTURE.md#approved-connection-catalog-boundary-446-solution-b)
starts automatically on eligible connections, including upgrades. Acquisition
is not disclosure. The optional setup and disable/purge procedures below
concern the separate scoped catalog, not a switch for connection acquisition.
See [scoped search](scoped-search.md) for current routing and limits.
A shortcut is not a grant: keep the current caller, account,
delegated OneDrive read access, allowed root, shortcut policy and folder
instruction checks. Never widen access to recover a missing result.

## Upgrading from a model-enabled build

The legacy `oneDriveSemanticSearch` boolean is accepted but ignored, even
when true. No semantic model or inference worker is needed. The upgrade does not automatically
delete old model files. Keep the existing catalog opt-in and authorization
settings. Start a fresh query rather than reusing an old page token.
Use the shipped tool instructions; no separate agent skill is required.

## Search and verify

Use one location from capabilities and one query for the first page:

```json
{"location":"Example Workspace","query":"launch checklist"}
```

For deterministic filename matches within a known folder:

```json
{"location":"Example Workspace","relativePath":"Releases","query":"launch","fileExtension":"xlsx","findAll":true,"limit":5}
```

Use `filename_exact` for known names. With an enabled encrypted catalog,
automatic location discovery and `filename_ranked` combine exact matches,
word fragments, one-edit tolerance and folder context. A root-relative path
is compared exactly (NFC, case-insensitive), never used as a request route.
For topical searches the agent can supply up to four additional filename
terms of 1–200 characters (synonyms, abbreviations or translations) in
`variants` alongside `query`. Preserve names, numbers, years and scope.

```json
{"location":"Example Workspace","query":"invoice 2026","variants":["Rechnung 2026","INV 2026"],"fileExtension":"pdf"}
```

All terms share one scope and filters; the plugin adds no terms. Exact paths
and names precede approximate matches. A physical file appears once within the ranked snapshot.
Eligible live fallback ranks one authorized children page at a time. It does not
combine catalog snapshots with live cursors or promise global order. Trusted
folder checks take precedence; fallback may be unavailable. Repeat
the same variants in order, filters and limit when paging. Without a usable
catalog, variant or path discovery returns partial coverage, not a confirmed
miss. For deterministic matching omit variants and use `findAll: true`.
Use `filename_stem` without the final extension, or `filename_contains`
  for a fragment. Use `findAll: true` for deterministic collection, not ranking.
- **Compatibility:** existing `rootLabel` and optional `accountId` calls still
  work; use them instead of `location`, not alongside it. Omitting both
  `location` and `findAll` preserves legacy automatic routing, which can use
  provider search. Keep existing explicit modes and filename `exhaustive`
  requests; if both flags are supplied, `findAll` and `exhaustive` must agree.
  Explicit `provider` and `full_text` bypass the catalog. Microsoft
  index lag is unknown; even a complete scan cannot establish a body match
  or absence. No document downloads or body indexing are added for discovery.
- Check `match_satisfied` separately from `scan_complete`, `coverage`,
  `freshness` and `match_rule` where present. Stop at a verified hit if one
  suffices. For read-back use `onedrive_read` with `mode: "metadata"`,
  `root_label` as `rootLabel`, returned `accountId` if present and
  `items[].relative_path` as `relativePath`. Do not resolve physical targets.
- Search defaults to five results. Keep earlier pages and repeat identical
  criteria (including limit) in the same session with only the newest opaque
  `continuation`. Never advance Graph pages yourself. An empty partial page
  is not absence. Honor `retry_after_ms`; live traversal can end at 1,024
  slices, after repeated stalls or at a state budget. Without a cursor, check
  `coverage.terminal_reason`; narrow to a verified folder and start over.
  A live scan observes changes during traversal, not a point-in-time snapshot.

## Optional setup

Use the Control UI with operator
administrator access. Under the named account's applied OneDrive folder
grant, choose **Check search index** for the agent, then **Enable search
index**. The grant must permit reading descendants. Do not expand a grant
just to use the index. The index stores encrypted metadata, not content.
The agent must run an authorized location search to populate it. Status is
ready only for a current complete catalog in a valid session. Children-only
coverage stays partial. Old optional runtime files are not used or removed.
Disabling the catalog stops use; purge is a separate destructive action.
Retain existing private keys and storage protection when upgrading.

### Legacy manual setup (not required for Control UI enablement)

Volume encryption, protected swap and disabling core dumps are optional
host defenses, not prerequisites for the catalog. The
plugin does not configure them. Catalog encryption cannot protect against
an attacker who obtains both the database and its sibling key. Swap and
crash dumps can contain plaintext metadata or keys.

1. Obtain privacy review per account/root before storing names, relationships,
   versions, sync positions. Use private local
   storage. Keep state and keys out of workspaces, logs and diagnostics.
   Backup and sync exclusions are recommended, not required or configured.
   Include journals, sidecars and temporary files in any exclusions. Do not retain queries,
   tokens, bodies or provider responses in the catalog.
2. The trusted host can [provision storage after authorized opt-in](ARCHITECTURE.md#optional-registered-filename-search-220).
   Check reported protection: `system-bound` needs the original TPM;
   `private-key` uses a separate random key. In either case access to both
   the data and usable key can expose metadata. Never replace
   lost keys automatically. For legacy manual setup only, stop the Gateway
   and all consumers. As the service owner follow the
   [legacy installation script](ARCHITECTURE.md#optional-registered-filename-search-220)
   for each reviewed account, exact allowed root and agent. Provision legacy
   policy-only roots separately using the storage-only account key `@legacy`. It derives the
   directory from that tuple under the canonical runtime state directory
   (both 0700), creates a separate random 32-byte sibling key (0600) and
   calls `manageOneDriveCatalog` with `enable`. Never overwrite keys or supply
   them in plugin config or tool arguments. Check ownership, modes, no links
   and keyed `status` = `enabled` before restarting. This verifies storage,
   not authorization or freshness. No automatic migration or background sync.
3. **Optional installed subtree Delta:** while offline, follow the exact-item
   example in the installation guide after successful enable. Independently
   verify provider support and delegated feed permission for each exact
   physical folder (anchor and/or explicit shortcut pins), once per target
   regardless of aliases. Never infer support from children access, another
   target, a shortcut or drive-wide Delta. Never probe.

   Create `directory + ".subtree-v1"` beside the directory like the key
   (0600, service-owned, regular, single link, exclusive creation). Store only
   1–256 distinct LF-terminated lowercase HMAC-SHA256 hex records bound to
   the tuple, anchor and target using the catalog key. This file grants no
   access. Missing, unsafe, malformed, duplicate or unmatched records select
   children for the whole binding. With a valid file, only confirmed targets
   use item Delta; others walk children. Feed failure never broadens scope.
4. On standard installations use `mode: "filename_ranked"` without exhaustive
   collection to exercise the catalog. A runtime session ID and session key
   are required. Nonrecursive and unpinned dynamic drive roots are not catalog
   routes. Non-exhaustive logical exact, stem and substring searches can
   page through live-verified catalog hits. Keep filters and limit unchanged
   on continuation. Initial misses or failed verification on ordinary roots
   fall back to scoped live traversal. Use `findAll: true` for live collection.
   Managed catalog failures and misses never trigger a recursive fallback.
   For a named trusted root with explicit shortcut bindings or a policy-only
   trusted recursive subfolder without bindings (provisioned under `@legacy`),
   use the normal
   instruction discovery and acknowledgement flow for the root, every pin
   and each nested logical directory in the same session before searching.
   Unbound subfolders grant no shortcuts; unbound drive roots stay excluded.
   Even aliases of one folder need separate discovery. Missing or expired
   chains block the round; an empty partial `catalog_unavailable` or
   `catalog_changed` is not evidence of no matches. Refresh the chains and
   restart without a cursor. These roots always use children, not Delta. A trusted external host may instead
   [bind reviewed sessions](ARCHITECTURE.md#optional-registered-filename-search-220)
   before registration with independently authorized subtree Delta feeds for
   the anchor and pins. Never probe a broader feed to test support.

## Freshness and recovery

A new eligible search can advance a cold or stale round by up to four metadata
pages (4 MiB/page, 15 seconds/request, no automatic sync retries), plus live
checks. A continuation is not a refresh command. Serving requires a finished
round less than five minutes old **from round start**. A warm search still
checks access, resolves returned paths and verifies one lookahead when present;
it does not recheck every file. Session, policy, binding or delegated token
changes can invalidate reuse. Treat complete catalog coverage as relative to
the authorized snapshot and matching rule only.

| Observation | Meaning and action |
| --- | --- |
| `catalog_snapshot`, terminal `children_snapshot` | At least one installed target used children. Moves can race the walk, so even the final page is partial. |
| `catalog_snapshot`, terminal `filename_snapshot` | Last deterministic page from confirmed Delta targets. Partial, not proof of completeness. |
| `catalog_snapshot`, terminal `ranked_discovery` | Installed results remain partial even if every target used confirmed Delta. Discovery is also partial on embedded hosts. For deterministic live traversal on standard installs use `findAll: true`. |
| Cold, unavailable or unverifiable catalog; unsupported feed | New ordinary queries can fall back to live search. Explicit ranked fallback is partial literal containment with `ranking_available: false`. A ranked slash-separated path is comparison data only; `catalog_unavailable` means no live path traversal. Try a verified folder and filename instead. |
| `catalog_changed`, expired or rejected cursor | Discard the cursor and start a new result set. Do not splice generations or assume a live resume. |
| Denial, throttling or outage | Stop on denial. Respect retry delays; sync records a retry time on 429 and resets affected progress on 410. If verification or live access fails, report uncertainty, not a miss. Never serve stale hits to bypass an outage. |

## Disable, rebuild or purge

Managed purge retains a private per-scope marker containing only `disabled`.
Do not remove it: absence selects legacy behavior. Re-enable explicitly to
start managed search again.

Stop all consumers and serialize maintenance. Use the trusted local
[operator API](ARCHITECTURE.md#local-operator-runbook), never an agent tool.

- **Withdraw or change installed confirmations:** remove the `.subtree-v1`
  sibling, then run keyed `rebuild` with the original protected key. Verify
  `enabled` before optionally recreating the file and restarting. Leave it
  absent for children only. A changed effective feed set invalidates the
  session snapshot, checkpoints and cursors together on use; offline rebuild
  clears dormant sessions too.
- **Reset while retaining opt-in:** keyed `rebuild` discards snapshots,
  checkpoints in that store. Require `enabled`; a new authorized
  sync is needed. This is not a way to enable a disabled store.
- **Host-provisioned storage:** remove the host binding and use
  `manageOneDriveSearchStorage(scope, "purge")` for each tuple; verify
  `disabled`. This works without key access. Inspect failures offline;
  never convert a TPM store to a private key. Restart for live-only operation.
- **Legacy manual live only:** remove any host binding and **remove the `.subtree-v1` sibling
  if present before running either disable or purge**. Both operations are
  destructive: they remove the database and rollback journal without needing
  the key. Require `disabled` before disposing of the separate key and removing
  the empty dedicated directory. Repeat for every affected store before
  rotation, account/root removal or downgrade. File deletion is not secure
  erasure. On interruption inspect offline and retry remaining cleanup; on
  `unavailable` or `migration_required` stop and review, never loosen access.
  Restart and use a new location query without
  a cursor; expect `live_not_snapshot` for successful live filename traversal.

See [offline qualification](SEARCH_QUALIFICATION.md) and the
[synthetic oracle](SEARCH_ORACLE.md).
Fixture measurements are not live service guarantees.

## Offline evidence and recovery (#392)

For **every agent**, use onedrive_read (mode metadata) for a known exact path.
For discovery, check terms and up to four variants in the same scope. Resume
only with unchanged criteria and the latest cursor, respecting Retry-After
and budgets, even on empty pages. Without a cursor inspect the terminal
reason; do not loop. If ranking is unavailable follow search_recovery;
literal_fallback already performed a partial pass. List one verified relevant
folder with onedrive_list after required acknowledgement. Distinguish
catalog candidates from independently checked metadata. Even a finished
indexed scan cannot prove absence. If uncertain, report the gap and one
next step (clarify scope or check a known path); never widen a denial.

### Fixture report v1 — 2026-12-27, synthetic
Run `npm test -- src/onedrive-catalog-search.integration.test.ts -t 392`.
One fixed drive/root, eight entries, catalog-only ranked snapshot vs a
later three-page children listing (empty middle page). A replacement under
the same name yields 7 matched, 1 inventory-only and 1 catalog-only at
end-of-list. This measures identity drift, not a global recall rate.
Denied, throttled, interrupted or capped listings are inconclusive.

### On-demand operator summary
Use the existing operator.admin microsoft-graph.search.setup request with
action summary and the same authorized accountId, agentId and rootLabel.
Ordinary status is unchanged. No polling, history or new enumeration.
summary.lastAttempt records worker start, not the status read; lastSuccessfulSync
is the worker's lastSync snapshot timestamp, not proof of completeness.
Times are epoch milliseconds. Null is unknown. A complete traversal covers
only configured feeds; indexedFiles is not inventory. Pending: allow work
to finish. Stalled: check worker activity. Failed: inspect the safe stage.
Blocked: verify the existing grant; do not widen it. Missing summary is
not evidence of an empty index.

Optionally supply snapshot {version:1,source:"synthetic",sampledAt:...,
hits:7,eligible:8,regressions:1} for this scope only. Counts are caller
observations, never authenticated live telemetry, even if labeled live.
Regressions count previously found, still reachable misses. More than
five minutes old is stale. Absent/incompatible samples and zero eligibility
do not establish zero misses. Synthetic samples never qualify live health.

### One-time measurement #394 (2026-12-27; do not repeat)
[Aggregate report](search-394.json). 100 rounds at 61 simulated seconds
apart, 24 distinct identities per round, independent registered metadata
lookup before search, one observation per identity regardless of pagination.
93 clean rounds: 2,232/2,232. Overall 2,394/2,396; 4 metadata anomalies
(replaced identity at original path as moved proxy, 404, 403, 500) excluded,
not passes. Two previously reachable hits lost: interrupted transport at
60, delayed provider index at 70. Recovery on next round (including
explicit provider refresh at 71); re-registration at 51 models restart,
not process or storage durability. No absence inferred. No additional grants.
Unlike the inventory fixture, healthy filename_exact uses live enumeration,
not a stale catalog. Different populations: do not pool rates. Both show
why index-only misses are inconclusive. No live or global reliability claim.

Round 7 remains non-pass. The harness installed fake Date after the
module-level continuation store captured Date.now. It did not retain
cursor issuance or the rejection code separately; its generic reason
cannot prove a production defect. The independent single-cursor regression
in onedrive-search-oracle.test.ts initializes the module after fake Date,
asserts issuance, invalid_continuation at +366s with no provider calls,
then successful fresh discovery. This does not reclassify the original run.
