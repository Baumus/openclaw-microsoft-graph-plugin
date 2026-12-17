# OneDrive search operations

Start with live search. Neither a catalog nor a model is required. Both are
off by default. A shortcut is not a grant: keep the current caller, account,
delegated OneDrive read access, allowed root, shortcut policy and folder
instruction checks. Never widen access to recover a missing result.

## Search and verify

Use one location from capabilities and one query for the first page:

```json
{"location":"Example Workspace","query":"launch checklist"}
```

For deterministic filename matches within a known folder:

```json
{"location":"Example Workspace","relativePath":"Releases","query":"launch","fileExtension":"xlsx","findAll":true,"limit":5}
```

- Without an explicit mode, location search normally matches a filename-shaped
  query exactly and other text as a literal filename substring. Optional hybrid
  discovery can add approximate matches. When a filename-shaped query has an
  exact match in the filtered catalog, automatic discovery keeps all lexical
  matches but omits semantic-only suggestions across all pages. Filename misses
  and ordinary text queries still allow semantic suggestions. This does not
  make snapshot coverage complete. A `semantic_suggestion` is not proof
  of an exact match or document contents. Use `filename_exact` for a known
  name, `filename_stem` without the final extension, or `filename_contains`
  for a fragment. Use `findAll: true` for deterministic collection, not ranking.
- **Compatibility:** existing `rootLabel` and optional `accountId` calls still
  work; use them instead of `location`, not alongside it. Omitting both
  `location` and `findAll` preserves legacy automatic routing, which can use
  provider search. Keep existing explicit modes and filename `exhaustive`
  requests; if both flags are supplied, `findAll` and `exhaustive` must agree.
  Explicit `provider` and `full_text` bypass the catalog and model. Microsoft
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

On supported Linux x86-64 AVX2 hosts, use the Control UI with operator
administrator access. Under the named account's applied OneDrive folder
grant, choose **Check search index** for the agent, then **Enable search
index**. The grant must permit reading descendants. Do not expand a grant
just to use the index. No manual Python, model, key, backup or sync setup
is needed. Only explicit enablement downloads the pinned public runtime
and multilingual E5 model (~357 MiB of artifacts, ~491 MiB installed in
the offline test). Inference uses filenames and immediate parent folder
names locally, not file bodies. The
download does not send filenames. After a model change, explicitly provision
the new runtime before expecting semantic results. Old vectors are not
reused for a different encoder. Keep the old runtime for rollback.
A fresh search prepares at most 96 missing documents and can stop earlier.
Large scopes can require many searches. Until the selected projection is
complete, expect filename results only. Narrow the folder when possible.
A semantic suggestion can be unrelated even when its model score is high.

- **Preparing**: wait for the automatic check. If polling ends, check again.
- **Ready**: a synthetic semantic check passed and an authorized session
  has fresh complete catalog coverage and vectors. This is not a guarantee
  that a given search found everything.
- **Degraded**: try a normal location query from the authorized agent and
  check again. Searches populate the index in bounded batches. After a
  restart a new authorized search is needed to establish session context.
  Children-only coverage stays partial even when semantic hits work.
  Check `semantic_available` and individual match types; basic search alone
  does not prove semantic success.

The panel reports system binding or a private key. Copying a private key
with the catalog can expose the index. Keep keys out of shared backups and
sync locations where practical. Losing a key or system binding can require
a rebuild. Disable stops index use; confirm **Delete local index** to remove
that scope's local data and key, not OneDrive files or the shared runtime.
If busy, let active operations finish and check again before retrying.

### Legacy manual setup (not required for Control UI enablement)

Volume encryption, protected swap and disabling core dumps are optional
host defenses, not prerequisites for the catalog or semantic search. The
plugin does not configure them. Catalog encryption cannot protect against
an attacker who obtains both the database and its sibling key. Swap and
crash dumps can contain plaintext metadata or keys.

1. Obtain privacy review per account/root before storing names, relationships,
   versions, sync positions or derived vectors. Use private local
   storage. Keep state and keys out of workspaces, logs and diagnostics.
   Backup and sync exclusions are recommended, not required or configured.
   Include journals, sidecars and temporary files in any exclusions. Do not retain queries,
   tokens, bodies or provider responses in the catalog.
2. The trusted host can [provision storage after authorized opt-in](ARCHITECTURE.md#optional-registered-filename-search-220).
   Check reported protection: `system-bound` needs the original TPM;
   `private-key` uses a separate random key. In either case access to both
   the data and usable key can expose metadata and vectors. Never replace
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
   restart without a cursor. These roots always use children, not Delta. A trusted embedding host may instead
   [bind reviewed sessions](ARCHITECTURE.md#optional-registered-filename-search-220)
   before registration with independently authorized subtree Delta feeds for
   the anchor and pins. Never probe a broader feed to test support.
5. For optional suggestions, separately approve vector storage. With consumers
   stopped, follow the [pinned worker and artifact checks](ARCHITECTURE.md#offline-semantic-discovery)
   on a trusted Linux x86-64 AVX2 host. Set `MS_GRAPH_SEMANTIC_PYTHON` and
   `MS_GRAPH_SEMANTIC_MODEL` to the absolute interpreter and model directory
   paths, deny interpreter network access, set plugin option
   `oneDriveSemanticSearch: true` and restart. Use a location with no mode
   and neither exhaustive flag set true. No automatic model installation,
   external inference or additional Microsoft permissions.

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
| `semantic_available: false` on a discovery snapshot | Lexical ranking only. Check local provisioning or narrow the scope. A later new search can prepare more vectors. Hybrid discovery remains partial even when inference succeeds. |
| `catalog_changed`, expired or rejected cursor | Discard the cursor and start a new result set. Do not splice generations or assume a live resume. |
| Denial, throttling or outage | Stop on denial. Respect retry delays; sync records a retry time on 429 and resets affected progress on 410. If verification or live access fails, report uncertainty, not a miss. Never serve stale hits to bypass an outage. |

Semantic preparation covers at most 25,000 scoped physical files, up to
12 batches of up to 8 documents (96 total) per initial request within 12 seconds and the
operation deadline. Completed chunks can survive interruption; incomplete
sets do not score semantically. The encrypted cache is capped at 50,000 rows
per root database; pruning on access after 24 hours is not scheduled erasure.
These are implementation bounds, not production throughput guarantees.

## Disable, rebuild or purge

Managed purge retains a private per-scope marker containing only `disabled`.
Do not remove it: absence selects legacy behavior. Re-enable explicitly to
start managed search again.

Stop all consumers and serialize maintenance. Use the trusted local
[operator API](ARCHITECTURE.md#local-operator-runbook), never an agent tool.

- **Model off:** remove the option and both environment variables; retire
  dedicated artifacts if unused. This alone does not delete vectors.
- **Withdraw or change installed confirmations:** remove the `.subtree-v1`
  sibling, then run keyed `rebuild` with the original protected key. Verify
  `enabled` before optionally recreating the file and restarting. Leave it
  absent for children only. A changed effective feed set invalidates the
  session snapshot, checkpoints and cursors together on use; offline rebuild
  clears dormant sessions too.
- **Reset while retaining opt-in:** keyed `rebuild` discards snapshots,
  checkpoints and vectors in that store. Require `enabled`; a new authorized
  sync is needed. This is not a way to enable a disabled store.
- **Host-provisioned storage:** remove the host binding and use
  `manageOneDriveSearchStorage(scope, "purge")` for each tuple; verify
  `disabled`. This works without key access. Inspect failures offline;
  never convert a TPM store to a private key. Restart without semantic
  configuration for live-only operation.
- **Legacy manual live only:** remove any host binding and **remove the `.subtree-v1` sibling
  if present before running either disable or purge**. Both operations are
  destructive: they remove the database and rollback journal without needing
  the key. Require `disabled` before disposing of the separate key and removing
  the empty dedicated directory. Repeat for every affected store before
  rotation, account/root removal or downgrade. File deletion is not secure
  erasure. On interruption inspect offline and retry remaining cleanup; on
  `unavailable` or `migration_required` stop and review, never loosen access.
  Restart without semantic configuration and use a new location query without
  a cursor; expect `live_not_snapshot` for successful live filename traversal.

See [offline qualification](SEARCH_QUALIFICATION.md) and the
[synthetic oracle](SEARCH_ORACLE.md).
Fixture measurements are not live service guarantees.
