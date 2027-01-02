# Architecture

## Purpose and boundary

**Product contract.** The Microsoft Graph plugin provides safe, reliable,
policy-controlled Microsoft 365 capabilities for OpenClaw. It executes
authorized operations. It does not own business decisions, domain workflows
or user intent.

The plugin is one Gateway-owned boundary between optional OpenClaw tools and Microsoft Graph v1.0. It owns policy evaluation, credential retrieval, delegated token exchange, request construction, provider-response validation, bounded output, private-media transfer, and approval gates.

The plugin does not own user intent, business policy, data-retention decisions, Microsoft tenant administration, consent administration, or OpenClaw host security. It does not provide a generic Microsoft Graph proxy.

### Who decides?

- Agents interpret intent and compose replies; Graph can create a draft from
  supplied text. Skills explain how to combine operations, not grant access.
- Domain plugins (for example, Correspondence) track unresolved conversations
  and follow-ups. A planner chooses priorities; Graph can find free slots
  under supplied constraints and manage authorized events.
- Graph can search and transfer OneDrive files and process documents safely;
  a domain specialist judges their contents. OpenClaw Core owns general agent
  orchestration and the host approval mechanism.

### Admission rule

Accept a capability only if it solves a reusable Microsoft 365 integration
need, leaves domain choices to the caller and can enforce least privilege
with testable failure behavior. Prefer extending an existing operation over
duplicating it. A helper may span multiple API calls. An unsupported operation
is not necessarily a non-goal; a provider endpoint alone is not justification.

Changing this contract requires explicit repository owner approval. Explain
the ownership change, alternatives and security implications here before
relying on a wider boundary.

## Rule ownership

A rule is critical if it affects access, privacy, integrity, completeness
or irreversible effects. For each rule in a given context, identify one
authoritative function or module. Trace every entry point to it, including
fallbacks and retries. Extend that owner instead of copying its conditions.

- Keep tool registration thin: bind schemas and delegate to the operation.
  Operation code calls decision functions and coordinates effects. Keep
  decisions pure: pass in facts, current state and time when relevant.
  Decisions must not depend on registration, host APIs, storage or Graph
  clients. Keep I/O in adapters; adapters must not override decisions.
- Preview without mutation and apply through the same decision. Preview
  is not permission. At the write boundary, reload current state and
  recheck authority, approval binding and preconditions before the effect.
  Reject stale or missing proof. Use atomic conditions where supported;
  document residual provider races and reconcile uncertain outcomes.

Start with the [operation and rule map](#operation-and-rule-map) for entry points,
owners, effects and counterexamples. See [scoped search decisions](#scoped-search-decisions) for a worked path
and [pull requests](../CONTRIBUTING.md#pull-requests) for review evidence.

## Call flow

1. OpenClaw selects an optional plugin tool.
2. The `before_tool_call` hook classifies the action as read-only, warning-level, or critical.
3. The hook applies available fail-closed preflight checks. For OneDrive upload/update, it securely opens the protected artifact and verifies opened-file identity, exact lowercase SHA-256, and byte size before optional `AGENTS.md` discovery. Other OneDrive warning mutations retain exact root authorization and applicable discovery; discovery is a separate read and requires read authority.
4. Warning-level mutations require OpenClaw-native approval by default, including legacy shortcut updates and first uploads. Account `rules.warningApprovalsByService` overrides `warningApprovalsRequired`. Only known Graph critical actions can skip a prompt, and only for an explicit `false` in the account’s `rules.criticalApprovalsByService` for that service. Authorization, validation and snapshot binding run even without a prompt. The hook returns the exact inspected parameters with an approval and binds host tool-call identity to an execution-time snapshot; composed parameter drift fails closed before the tool implementation proceeds.
5. The runtime validates action-specific parameters and trusted `toolContext` identity.
6. Execution validates the default-deny policy supplied in resolved plugin config and authorizes the exact agent, service, operation, and resource.
7. After authorization, the plugin validates the one resolved vault key, acquires the shared credential lock, and securely reads and decrypts the selected connection’s vault record.
8. Under the credential lock, the plugin durably publishes and verifies an authenticated `in_flight` refresh marker before dispatching one operation-specific OAuth exchange. A provider-issued replacement refresh token is durably published and verified before the marker is cleared or the access token is cached or returned.
9. A fixed Graph v1.0 path is built from validated resource identifiers. Arbitrary Graph URLs are not accepted.
10. Responses are bounded, normalized, sanitized, and returned. Binary data is streamed to OpenClaw private media or reduced to a digest rather than emitted inline.

Every validation or authorization failure before step 7 avoids plugin-side key selection, vault access, OAuth, and provider calls.

## Trust boundaries

### OpenClaw host

The OpenClaw Gateway and plugin runtime are trusted to provide the real agent ID, session ID, authenticated requester context, private-media root, media-store API, approval mechanism, and plugin configuration. These identities are not accepted as model-controlled tool parameters. The plugin does not infer policy grants from local workspace content.

### Policy

Contacts grants are optional in version-2 policies and deny access when absent. The Contacts tools are fixed to the signed-in user’s default `/me/contacts` collection; contact folders, shared contacts, and organization directory access are not exposed.

The policy is an operator-controlled object at `plugins.entries["microsoft-graph"].config.policy`. OpenClaw may compose that host config with `$include`; the plugin receives only the resolved object, validates it for every tool call, and requires `rules.default: deny`. OneDrive roots bind a display label to immutable `drive_id` and `item_id` values; service grants bind agent IDs to closed operation sets and optional resource IDs.

### Selective draft attachment removal

Mail requires both explicit agent operations `read` and `remove_attachment` on the selected account. Neither draft editing nor message deletion grants removal. The critical native decision is single-use, independent of service-level approval switches. A bounded snapshot binds the reviewed version, draft fields and attachment inventory. Revalidation narrows but cannot eliminate the race between reading the draft and [deleting the attachment](https://learn.microsoft.com/graph/api/attachment-delete?view=graph-rest-1.0); Graph does not promise a transaction here. A successful response alone is insufficient. Verify the refreshed version, preserved fields and remaining files; reconcile an uncertain outcome rather than replaying the DELETE.

Replacement (`replace_attachment`) requires explicit read, update, remove_attachment and replace_attachment on the same mail account. Native critical allow-once covers the draft, version, original ID and staged upload fingerprint together. The same size and integrity limits as add_attachment apply. Recheck before writing; require exactly one addition, refreshed changeKey, unchanged message and survivors, and matching downloaded SHA-256 before guarded removal. Graph does not make these steps atomic: concurrent edits can race the last read. A timeout requires readback, not replay. If removal fails after upload, inspect both IDs and reconcile manually; never clean up automatically.


### Credentials

Policy version 2 is credential-free. One static SecretRef supplies the AES-256-GCM key for the OAuth credential records (one per connection) below `<state>/plugin-data/microsoft-graph/credentials`. The vault is reached only after policy authorization. Access tokens stay process-local; refresh tokens are never returned or intentionally logged. There is no provider-side read/write isolation: the shared credential carries the union of consented scopes, while policy and approval gates govern ordinary plugin operations.

Local credential commands cross into the active Gateway through plugin-owned, operator-scoped RPC methods so only the Gateway's materialized config reaches vault operations. The read-scoped status method and admin-scoped device sign-in, migration, restore, and recovery methods accept closed parameter objects and return closed sanitized envelopes. Raw errors and secret-bearing values never cross this boundary. Gateway startup registers these methods even while `config.enabled` is `false`; that flag continues to block all Microsoft Graph tools.

### Microsoft Graph

Graph responses, continuation URLs, upload-session URLs, attachment metadata, and downloaded bytes are untrusted provider input. The plugin validates origins, paths, identifiers, lengths, MIME values, paging shape, and response structure before use.

### OneDrive `AGENTS.md`

This optional plugin feature applies OpenClaw's standard `AGENTS.md` instruction format to a policy-pinned OneDrive root. It is separate from, and never imports, the host agent's local workspace instructions. Remote content remains untrusted unless an operator explicitly sets `agents_instructions: trusted` after verifying who can write to that root, and it cannot override higher-priority OpenClaw instructions, host policy, or approval requirements.

Discovered instruction content has a one-hour absolute freshness limit, independent of the 12-hour idle cache limit. Repeated reads do not extend content freshness. Once it expires, approval validation makes no Graph request and requires rediscovery; execution rediscovery reloads the chain, invalidates the old receipt, and requires acknowledgement of the fresh content. The receipt remains bound to agent, session, and policy-pinned root.

## State and data handling

- OAuth access-token, continuation, warning approval trust, and OneDrive instruction caches are process-local and bounded. Warning `allow-always` trust is capped at 1,024 scopes, keyed by authenticated agent ID, exact tool name, and normalized action; it is never persisted and resets on plugin reload or process restart. The token cache is a 128-entry expiry-aware LRU keyed to durable vault identity, capped at one hour of residency with a 60-second expiry skew.
- The plugin persists encrypted OAuth credential envelopes and an authenticated secret-free write-ahead refresh marker (`in_flight`, then `quarantined` after uncertainty). The vault does not store Graph content, access tokens or continuation URLs. For separate metadata persistence see the [automatic connection catalog](#approved-connection-catalog-boundary-446-solution-b) and the optional local API below.
- Private-media downloads use opaque `media://inbound/...` artifacts managed by OpenClaw. OneDrive download accepts any syntactically valid MIME type under existing root/per-agent read grants, independently of the narrower content-reading MIME eligibility list. Upload/update likewise accept arbitrary syntactically valid MIME types as opaque transfers, without loosening policy, approval, source, or integrity checks. It streams untrusted bytes without parsing, rendering, or executing content; missing MIME uses `application/octet-stream`. MIME normalization, filename safety, metadata/folder checks, bounded streaming, cancellation, byte equality, and SHA-256 remain enforced.
- Uploads accept only canonical private-media URIs and revalidate containment, file identity, size, and links.
- Continuations are opaque random handles bound to caller, service, action, policy resource, and normalized criteria.

### OneDrive metadata catalog (issue #218; disabled by default)

The #218 default applies only to this API, not to [connection acquisition](#approved-connection-catalog-boundary-446-solution-b). This is a local storage API, not a tool, grant, background worker, search mode
or automatic migration. Live authorized search never depends on it. Only a trusted
sync invocation can populate it from Graph, including the separately bound
on-demand search integration below.

**Require privacy review before enabling persistence**, separately for each
named account and allowed root. Treat names, path segments, relationships,
versions and opaque sync positions as confidential. Review the
purpose, scope, host isolation, key custody, expiry and disposal plan. Do not
put this state in an agent workspace, memory or diagnostics. Backup and sync
exclusions are recommended, not required. Do not persist bodies, extracted text, instructions, queries, tokens,
credential material or provider request/response objects. No remote inference.

#### Local operator runbook

Use the installed package's named export `manageOneDriveCatalog(storage, action)`
from a trusted local maintenance process with all catalog users stopped. No
Gateway RPC or agent surface. Supply canonical absolute `directory` (an existing
dedicated owner-only 0700 directory on a trusted local volume under
trusted ancestors), exact `account` ID, exact `root` label and `key` (independent
random 32-byte Buffer from an operator-managed key store outside the directory,
not a Graph/vault credential, command-line argument or config value). Restrict
access to the service owner; other processes with that UID are trusted.
For example, with an in-memory operator-supplied storage descriptor:

```js
import { manageOneDriveCatalog } from "@baumus/openclaw-microsoft-graph";
const state = manageOneDriveCatalog(storage, "status");
```

- `status` returns disabled, enabled, migration_required or unavailable. It
  checks the local store and key, not individual ciphertext, grants or freshness.
- Only `enable` initializes a missing database. Its authenticated marker is the
  persistent opt-in for that pair. Never derive enablement from a tool call.
- `rebuild` discards every agent's snapshot and checkpoints in that
  pair atomically, retaining opt-in. Repopulation requires a separate authorized
  sync. It cannot enable a disabled pair.
- `disable` and `purge` both remove the database and rollback journal, even
  without the key. Verify disabled and dispose of the separate key before
  rotation, account/root removal, downgrade or rollback. Stop on unavailable;
  inspect ownership, links and volume offline rather than relaxing protections.
  Retry purge after an interruption. File deletion is not forensic erasure.
  To roll back, purge all opted-in pairs and restore the prior package.

Each pair has a hashed filename (guessable for known labels). SQLite stores
keyed slot/revision digests, write times and AES-256-GCM sealed snapshots.
Sizes, timing and activity are not hidden. Each replacement uses a fresh nonce
and a key derived from the authorization context. The 0600 database and DELETE
journal contain no plaintext payloads; SQLite temporary tables stay in memory.
No standalone index, or cursor files. Host hardening is optional (see
[search operations](SEARCH_OPERATIONS.md#optional-setup)). GCM does not defend against replay of an old valid volume image.
Use fresh grant epochs after recovery and never restore stale snapshots.

#### Scoped synchronization (#219)

After privacy review and local enablement, a trusted caller can invoke the
package export `await syncOneDriveCatalog(scope, { token, pages: 4, signal })`
for on-demand refresh. This export does not start a worker. For a maintenance tick
use both `maintenance: true` and `allowMaintenance: true`; otherwise maintenance
is disabled. Each tick skips fresh snapshots, attempts 1–32 metadata pages
(default 4, 4 MiB/page, 15 s/request, no automatic retries), and returns.
Serialize writers and administration per account/root, including across host
processes. Resume rebuilding with the same grant and revision. Never supply
tool input as credentials, scopes, physical IDs or policy evidence.

Use the descriptor below with the same delegated token and these additional
trusted fields:

- `anchor: { drive, item }` is the independently verified physical folder.
- `grant({ target, source?, path })` must independently verify current access
  under the exact account, caller, session, root, delegated rights, shortcut
  and instruction policies. Check the source shortcut drive/item, full logical
  route and destination binding, including every ancestor. Deny unknown
  routes (undefined). Return `"root"` only for an actual drive root with a
  whole-drive grant, `"subtree"` only with affirmative provider support for
  Delta on **that exact item** and permission for its feed, otherwise
  `"children"` for an authorized subtree. Never infer support from a link,
  or test it with a broader feed. Change bindingRevision on capability changes.
- `contains(route, { drive, item }, relativePath)` must verify live physical folder containment
  before and after each children request, including resumed pages. It may be async. The synchronous
  `authorized` predicate must also cover sync units, staged metadata and
  routes, not just projected items. Refresh independent evidence outside
  transactions; fail closed if it cannot be obtained. Do not log callback data.

Each physical target has a separate encrypted cursor and parent map, shared
only by independently admitted aliases. Delta applies last occurrence by ID,
then rebuilds paths after the terminal page. Children starts empty each round;
it is partial even at the end because concurrent moves can race the walk.
Omitted remote files, ungranted shortcuts and cycles make the affected target partial even with a terminal Delta link. Freshness is not completeness. Only exact Graph v1.0 collection
links and recognized opaque token forms are accepted; unsupported forms,
malformed metadata, loops, exceeded bounds and authority failures require
live fallback. A 410 discards that unit's progress without following Location;
429 returns a persisted retryAt (epoch ms). A failed page is not published.
The transaction seals rows and cursor together; interrupted rounds hide hits.

`inspectOneDriveCatalog(scope)` is for the trusted host only: missing,
rebuilding, stale or fresh plus per-unit status when authorized. Five minutes
from round start is the maximum serving age, including time spent paging.
Use the same scope with `readOneDriveCatalog`; old, incomplete or unverifiable
sync rounds yield no snapshot. This is not a search endpoint: revalidate
candidate access and instructions live before any disclosure. No content,
inference, permission expansion or search-mode changes. To roll back, stop
invocations, disable/purge as above and retain live search.

#### Optional registered filename search (#220)

**Host provisioning (#246).** Disabled by default. After authorization and
explicit opt-in only, the trusted host calls the package export
`manageOneDriveSearchStorage({ stateDir, account, root, agent }, "enable")`.
Use the canonical private runtime state directory (0700, trusted ancestors),
exact account ID (storage-only `@legacy` for policy-only), root **label** and
agent ID. Serialize management per tuple; never take paths or keys from tools.
This API neither grants access nor changes policy, configuration.
Report the returned protection to the operator when status is `enabled`:

- `system-bound`: a random 32-byte key wrapped by the existing Linux
  /usr/bin/systemd-creds using TPM2 only (/dev/tpmrm0, no PCR policy),
  verified by noninteractive round trip. The sibling is `.tpm2`, with a
  protection pin in the catalog. No software installation or host-key setup.
  Copying both files alone does not provide the original TPM. This does not
  defend against a process with equivalent access on the original system.
- `private-key`: if that round trip is unavailable on first creation, a
  separate random 32-byte owner-only sibling `.key`. Existing private-key
  installs retain their original protection. Copying both data and usable key
  can expose metadata. Exclude the whole catalog (including
  journals, WAL/SHM and temporary files) and all siblings from backup and sync
  where possible. No exclusion is set, checked or guaranteed.

`"status"` checks without provisioning. Repeated enable verifies the existing
binding without rebuilding. Missing, mismatched, unsafe or inaccessible
material returns `unavailable`, never a replacement key or weaker binding.
Search retains its live fallback or safe partial response. Stop consumers
and use `"purge"` for destructive rollback even after key loss; verify
`disabled` before downgrade or a fresh authorized opt-in. Purge includes
the database, rollback journal, feed confirmation, key and pin. Inspect
unexpected files or unsafe paths offline; deletion cannot erase prior copies.
For synthetic restore checks run `npm run build` then
`node scripts/search-storage-probe.mjs` with GNU tar and rsync.

**Legacy manual private-key installation (compatibility only).** After
the privacy review above, stop the Gateway and all catalog consumers. As the
service owner, use an offline Node ESM script where the installed package is
resolvable (or import its absolute `dist/index.js`). Set the four values below
to the trusted canonical runtime state directory, named account ID (or the
storage-only value `@legacy` for a policy-only account), exact allowed root
label and agent ID. Never pass `@legacy` as a tool account ID. This enables discovery for that agent's
authorized sessions, not other agents. Use only a trusted local
volume with private ancestors; backup and sync exclusions are recommended.
Never put the key in config, workspace, arguments, tool input or logs.

```js
import { createHash, randomBytes } from "node:crypto";
import { lstatSync, realpathSync, mkdirSync, writeFileSync, unlinkSync, rmdirSync } from "node:fs";
import { join } from "node:path";
import { manageOneDriveCatalog } from "@baumus/openclaw-microsoft-graph";
const base = "/canonical/state", account = "work", root = "Documents", agent = "reader";
const action = "enable"; // alternatively "disable" or "purge"
const stat = lstatSync(base);
if (realpathSync(base) !== base || !stat.isDirectory() ||
    stat.uid !== process.getuid() || (stat.mode & 0o7777) !== 0o700) throw Error("unsafe state");
const id = createHash("sha256").update(JSON.stringify([account, root, agent])).digest("hex");
const directory = join(base, "onedrive-catalog-" + id);
const storage = { directory, account, root };
if (action === "enable") {
  mkdirSync(directory, { mode: 0o700 }); // intentionally refuses existing state
  const key = randomBytes(32);
  writeFileSync(directory + ".key", key, { flag: "wx", mode: 0o600 });
  if (manageOneDriveCatalog({ ...storage, key }, action) !== "enabled")
    throw Error("enable failed; inspect offline");
} else if (action === "disable" || action === "purge") {
  if (manageOneDriveCatalog(storage, action) !== "disabled") throw Error("stop and inspect");
  unlinkSync(directory + ".key");
  rmdirSync(directory); // only if empty
}
```

Verify owner and exact modes (0700 directories, 0600 single-link regular
key and database) before restarting. No symlinks. On partial setup failure,
inspect offline; never overwrite existing keys. Both disable and purge are
destructive; follow the disposal guidance above. Repeat for each reviewed
tuple. Missing, unsafe or mismatched state never enables the catalog.

With a runtime session ID and key, use `mode: "filename_ranked"` without
`findAll: true` or `exhaustive: true`. By default the plugin walks authorized children
only (four metadata pages per invocation, plus live folder and hit checks).
Until a round finishes, literal live fallback applies; a later fresh search
can advance the round. Completed children rounds still report partial
coverage (`children_snapshot` on the last page), never definitive absence.
For non-exhaustive logical searches (`location` or `findAll: false`),
exact, stem and substring lookup page through all filtered indexed files.
Each page and its lookahead are verified live. Even the last page is partial
(`children_snapshot` or, for Delta-only targets, `filename_snapshot`).
On ordinary roots a first-page miss or unverified hint falls back to scoped
live traversal. Exhaustive requests and plain legacy deterministic
`rootLabel` calls stay live on standard installs.
Pinned paths require exact segment case; failed strict lookup falls back
to existing live path semantics. The plugin isolates snapshots by session,
policy and keyed fingerprint of the current opaque delegated token. Even a
normal token refresh can force rebuilding and invalidate search cursors;
restart without the cursor. No token claims are decoded or tokens persisted.

**Optional installed exact-item Delta.** Only after independently verifying
provider support and delegated authorization for each exact folder subtree,
add the following inside the offline enable branch after successful enable.
Do not infer capability from children access, a shortcut, another target or
drive-wide Delta. Never probe. Use the reviewed physical anchor and only
verified physical targets (anchor and/or explicit shortcut pins). Multiple
aliases of one physical target need one confirmation.

```js
const { createHmac } = await import("node:crypto");
const anchor = ["A", "a"]; // allowed root drive_id, item_id
const confirmed = [["B", "b"]]; // only this pinned target supports item Delta
const records = confirmed.map(([drive, item]) =>
  createHmac("sha256", key).update(JSON.stringify([
    "subtree-v1", account, root, agent, ...anchor, drive, item,
  ])).digest("hex") + "\n");
writeFileSync(directory + ".subtree-v1", records.join(""), { flag: "wx", mode: 0o600 });
```

Protect this sibling like the key. It contains only 1–256 distinct lowercase
hex HMAC-SHA256 lines with LF endings, not identifiers, URLs or access grants.
Missing, unsafe, malformed, duplicate or unmatched records select children
for the entire binding. Otherwise each unconfirmed target still uses children.
Only current policy supplies routes; the plugin rechecks the local binding,
delegated access, pin resolution and returned hits. The same page budget and
installed partial-result rules apply. Feed failure never widens scope.

To withdraw or change confirmations, stop all consumers, remove the sibling
(also before disable/purge) and run `manageOneDriveCatalog({ ...storage, key }, "rebuild")`
with the original protected key; verify `"enabled"` before optionally recreating
the sibling and restarting. Leave it absent for children-only rollback.
A changed effective feed set invalidates the session snapshot, checkpoints
and cursors together on use; offline rebuild also clears dormant sessions
before any prior confirmation is restored.

**Optional embedding alternative.** After enabling the exact named account/root pair, a trusted external host
can call the package export before registering the plugin on the same API object:

```js
bindOneDriveCatalogSearch(api, [{
  ...storage, agent, sessionId, sessionGrant, principal, subtreeFeeds,
}]);
plugin.register(api);
```

Supply the authenticated principal, trusted agent and session ID, nonempty
grant epoch, and an array of physical `{ drive, item }` pairs with independently
confirmed subtree Delta capability and permission for that feed. Bind all
reviewed sessions in one call. Do not pass keys through plugin configuration
or tool parameters. Stop and re-register on changes of identity or capability;
purge revoked pairs. Both integrations require an authenticated enable marker. No new permission, worker or agent control.

The registered tool derives the anchor and permitted shortcut edges from
the current selected policy after routing, instruction preflight and credential
authorization. It verifies the root, requested folder and pins live, uses only
scoped children or explicitly confirmed item feeds, and re-resolves returned paths plus any continuation lookahead
against live Graph metadata. No broad root Delta probes. Nonrecursive grants remain outside the catalog.
For named trusted dynamic drive roots, automatic local snapshots stay local.
On a scoped lookup or recursive root search, a separate children partition handles
direct folder links. Inventory and revalidate the alias and target identities
without writing grants. Scoped requests include equivalent mounts only.
Linked results are partial; nested links and remote files are not followed.
Root searches skip unprepared alias groups before remote resolution. Rank
available local and linked projections together before pagination and bind
continuations to both generations. A local-only fallback excludes links.
Discover new linked directories across equivalent mounts in bounded batches
before listing children. Never acknowledge instructions during search.
Source checkpoints (#406) use optional fields inside the existing encrypted
scope. Each physical target keeps its own attempt order, timestamps and
throttling deadline alongside its page cursor. Older compatible rounds
honor any outstanding global deadline before adopting per-target scheduling.
During throttling, automatic searches can read a separate partial projection
of finished sources, never the running checkpoint. The original freshness
window and live verification still apply. Incompatible snapshots fail closed.
For rollback, stop consumers, restore the prior package and its matching
pre-upgrade catalog backup or rebuild under the original grants. Never
copy checkpoints between scopes or manually edit the encrypted payload.

Installed trusted catalogs support named roots with explicit bindings and
separately provisioned policy-only recursive subfolders without bindings.
The latter keep their original drive/item instruction pin and authorize no
shortcuts; legacy unnamed drive roots remain excluded. Both use children only:
Delta cannot preflight arbitrary descendants. Execution checks the requested
chain outside the drive slot. Inside it, require current session/agent/root-pin
cache readiness for every logical directory, including each alias of a shared
target, before accepting progress, indexing, returning hits or
resuming. Instruction sources remain local; no receipts enter storage.
Managed non-exhaustive catalog failures (including deterministic misses) end partial rather than
falling through to recursive live traversal. Legacy policy-only roots can use installed
catalogs with separate offline provisioning; external host bindings remain
named-account only. Cold or stale rounds attempt
the bounded sync above. Incomplete, unavailable or unverifiable data falls
back to live search; an invalidated catalog cursor ends partial instead of
mixing sources. Restart without that cursor. Complete catalog coverage means
only the authorized snapshot (at most five minutes old), not proof of present
absence. No content requests or body indexing.

Exact, final-extension stem and literal substring use NFC and en-US lowercase.
The transient index uses name/stem postings and verified substring candidates.
One decrypted index per host may remain in memory until the snapshot expires
(up to five minutes); the encrypted snapshot and grant are checked on each use.
Explicit `filename_ranked` and automatic catalog discovery additionally consider separator, accent,
limited Latin transliteration, token order and one edit in a token of four
or more characters. When specified, numeric runs including leading zeros must agree. Exact
names sort first, then match quality, logical path and physical identity.
Folder, direct-child, extension and time filters precede physical deduplication;
an exact eligible root-relative logical path wins before filename and stem,
otherwise the first eligible alias wins. Slash-separated ranked queries
are compared as data only, never resolved as requests. Without a usable
catalog such a query can use bounded page-local live ranking where permitted. Follow the opaque continuation with
unchanged criteria; there is no top-K cutoff. Without a usable catalog,
ranked search reports partial results, never a complete ranked miss.
Provider and full-text modes do not use this index. Roll back by stopping
the host, removing the binding, and disabling/purging as above.

#### Discovery criteria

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


#### Trusted integration contract

`replaceOneDriveCatalog` and `readOneDriveCatalog` are internal producer and
retrieval primitives. Pass the operator descriptor plus a trusted agent ID,
sessionGrant (non-secret grant epoch, not a session key), authenticated
principal, policyRevision and bindingRevision covering root physical IDs,
shortcut pins, session routing and instruction policy. Change these revisions
on every relevant change. A changed revision invalidates the slot; a new grant
uses a different slot. Purge on revocation rather than waiting for access.
The synchronous `authorized` predicate must affirm current authority both
without arguments and for **all** snapshot targets, parents and aliases, using
independent verified evidence. Deny unknown, revoked or incomplete evidence;
never send candidates, counts or diagnostics to an agent before fresh live
authorization and folder-instruction checks. Do not perform network I/O in
the transaction. Cached metadata and coverage are not proof of access,
freshness, relevance or absence.

One transaction replaces a bounded (16 MiB JSON) snapshot: drive/item keys,
physical parent edges, logical aliases, names, kinds, versions, timestamps,
per-target observation, coverage and opaque
checkpoint (only the token, never a provider URL). Snapshots expire 24 hours after
replacement; reads never extend expiry. Expired rows are removed on next
data access. Idle files remain until maintenance: arrange offline purge for
inactive grants and at the reviewed retention deadline. No automatic timer.
SQLite FULL commits recover interrupted writes on next writable open.
Migration v1 → v2 atomically discards undated rows and adds write time.
Unknown versions, wrong keys, unsafe paths, lock failures, malformed data or
corruption yield no usable result (undefined read / false replacement).
Use live authorized traversal, never assume an empty complete result.
For corruption, stop users, purge and only re-enable after review.

## Failure and retry behavior

- Reads may retry only narrowly classified throttling, selected 5xx, timeout, and transport failures within fixed budgets.
- OAuth and vault writes are not automatically retried. Marker publication and lock verification must complete before dispatch. Any uncertain outcome after dispatch retains authenticated blocking state and requires explicit operator recovery or reauthorization.
- Vault generation is authenticated but has no external monotonic anchor; replay of an older valid encrypted backup with its matching key remains an operator-managed residual risk.
- OneDrive creates use no-overwrite semantics; updates use ETag protection.
- Calendar multiwrite is capped at 100 operations, ordered, and non-atomic. It reports per-operation status and does not roll back or retry writes.
- A provider-confirmed write with a malformed verification response may be reported as applied but unverified; callers must not blindly repeat it.

## Build and packaging

`src/index.ts` is bundled to `dist/index.js` for Node 24 and newer supported host runtimes. Runtime dependencies remain external and are declared in `dependencies`, including the exact `@openclaw/fs-safe` pin in `package.json`. `openclaw plugins build --check` verifies generated manifest/package metadata without rewriting it. The npm `files` allowlist ships only runtime code, static metadata, consumer documentation, the icon, synthetic JSON5 policy objects, and the bounded JSON helper.

### Recoverable UI activation

The configuration UI uses a bounded server-side activation intent for include-split saves. Policy writes remain native `config.patch`; policy activation is proven by the generation-bound policy hash. Only then does an admin-scoped RPC atomically claim the exact reviewed tool additions against the current policy/source/tool baseline, before the UI issues the second native CAS write. This intent survives UI module/page and Gateway plugin-generation replacement without browser storage. Polling remains paced while a durable operation is pending, including after the initial one-minute fast observation window. No automatic duplicate plugin reload or interrupted admitted work is introduced.

The intent is not a generalized workflow queue or permission reconciler: one operation, one authenticated owner, a 24-hour lifetime, exact changed targets, and one tool dispatch. A lost claim/write response is reconciled from persisted config; it cannot replay a revoked grant. Explicit cancellation and fresh access review recover unresolved outcomes. See `OAUTH_ACCESS_MATRIX.md` for authority and storage boundaries.

Activation CAS revisions use the request-context Gateway config revision projector when available (2026.10.8+), with raw SDK revisions only on older hosts. The journal never returns a raw snapshot hash on hosts that project public revisions. Native `config.patch` independently checks the returned revision before writing.

If a fresh page opens while plugin RPCs are unavailable during native drain, intent discovery remains pending and is retried after generation recovery. Unavailability is never interpreted as an absent journal; saved-policy validation is refreshed before reconstructing the exact continuation. Dirty drafts, revoked administration and stale view epochs are never replaced by late discovery replies.

### Draft attachment reconciliation

For `outlook_mail_write`, start at `src/draft-sync.ts`: `isSyncPreview` classifies
unvalidated requests conservatively, `validateSyncRequest` checks request
preconditions and `syncPlan` requires each current ID exactly once. It binds
the classification and derives one upload-before-removal sequence for both
writes and recovery labels. `syncPreflight` orders checks, not writes.
See `src/draft-sync.test.ts` for omission, overlap and stale binding cases.
In `src/index.ts`, `inspectSync` reloads the snapshot for preview, approval
and execution; `reconcileDraft` checks the approved identity before writes,
verifies each effect and stops on uncertainty.

The sync_attachments operation requires explicit read, update, remove_attachment, replace_attachment and sync_attachments grants on the selected mail account. Preview uses read access and cannot mutate. A plan hash binds the account, draft ID, version, content, inventory, directives and staged fingerprints; it is not permission. Apply requires a fresh matching preview binding and native critical allow-once, even with general prompts disabled. Revalidate before execution and between writes. Verify all uploads by identity and downloaded digest before removing any originals. Graph does not provide atomicity across these requests; edits can race the last check. On drift or uncertainty stop, compare receipts against a fresh inventory and never roll back destructively.

Native draft attachment prompts fit the 512-character host limit. Long or unsafe labels show a sanitized prefix and suffix with # and the first 16 hex digits of SHA-256 over the original UTF-8 value. Compare sync counts and the complete binding with the read-only preview before approving; deny if the target or plan cannot be identified. Display references never replace full execution inputs.

## Approved connection catalog boundary (#446, Solution B)

Owner decision (2026-12-29): session-independent acquisition of required
metadata beyond individual agent grants is approved within existing Microsoft
permissions only. Disclosure remains agent-scoped. Update (2026-12-30):
on upgrade and new installs, start automatically per enabled connection with
at least one pinned OneDrive root readable by both root policy and an agent.
Stop on last-reader withdrawal; fence pending results. No separate switch.
Legacy connectionCatalog values are accepted for migration only and ignored.
Verified identity remains mandatory for acquisition. The reason
for separating acquisition from disclosure is to keep shortcut discovery current
without crawling at query time or borrowing a caller session.

The existing bounded host worker may use only enabled connection sources and
reachable links, current Microsoft identity and existing scopes. No document
bodies, instruction processing, arbitrary routes or external writes. Partition
encrypted SQLite metadata by connection, tenant/principal and authority epoch.
Use one feed per physical drive within that partition; retain logical routes
separately. Fence publication on current authority. Never expose raw storage,
WAL, backups or diagnostic exports through plugin interfaces.

### Operator trust boundary (variant C, 2026-12-29)

The shared index runs inside the existing trusted Gateway. As in the
[OpenClaw trust model](https://docs.openclaw.ai/gateway/security/trust-model),
agent tool permissions are not OS isolation. A shell with Gateway-equivalent
rights may read or alter local state, including keys and metadata outside
that agent’s tool grants. Encryption at rest does not prevent this. Operators
decide who receives those rights; do not enable shared acquisition if those
principals cannot be trusted with the connection-wide metadata. No sandbox,
separate service, Core modification or shell policy change is required.

This replaces only the requirement to attest separation from privileged
shells. Keep private storage out of workspaces, restrict file permissions,
protect backups and keys, and refuse acquisition on uncertain identity,
consent or storage integrity. Shell access never authorizes a plugin call.

Before any agent-visible selection, ranking, counts, hints or cursor formation,
derive the caller view using current account, root, actions, exclusions, shortcut
policy, equivalent paths, containment and instruction preflight. Revalidate live
identity, ancestry, target and access before disclosure (including direct reads,
downloads and downstream handles); fence async results and continuations against
drift. Revoking a caller removes that view immediately, not other valid views.
Provider loss or account replacement quarantines affected generations and late
results; purge under the existing retention policy.

Migration: start a new logically partitioned generation, never promote legacy snapshots or
session acknowledgements. Rollback: disable connection acquisition, fence in-flight
work, quarantine the partition and resume legacy mode from its own valid evidence
only. Never grant an agent access to the connection catalog as a fallback.

### OneDrive catalog identity fallback

Only when Microsoft omits client_info and confirms the requested scopes,
the connection catalog can use GET /me/drive?$select=id,driveType with the
same delegated token. Microsoft [may provision a licensed user's drive](https://learn.microsoft.com/graph/api/drive-get)
on first access. No extra scopes are requested. The default OneDrive ID and type (personal or business),
app, tenant and grants form a distinct partition fingerprint, not
an access grant. Missing or invalid proof cannot unlock an existing
connection partition. A change of proof requires a separate generation.

## Scoped search decisions

Read with [scoped search](scoped-search.md). Follow symbols, not line numbers.
Tests below are under src/. Start with:

```sh
npm test -- src/connection-{route,hits,view,queue,diagnostic}.test.ts src/onedrive-catalog-search.integration.test.ts -t '446: registered|446: nine ranked|453: fast linked|withholds unverified|preflight|projection|route|alias|isolates maintenance|requires a scoped hint'
```

1. Registered onedrive_search (index.ts) resolves policy, scope, session,
   instructions and credential proof. connectionRoute selects a candidate
   source from eligibility, hint and fallback availability, strategy and lock;
   never authorization. See connection-route.test.ts. If no connection answer
   is usable, trace the existing catalogSearch / onedrive-catalog-search.ts
   path and strategy limits; fast does not authorize an exhaustive crawl.
2. The worker publishes confirmed feeds in connection-queue.ts. candidates
   pins candidateRevision and requires a current, confirmed root. A missing
   linked snapshot is not an empty folder. See connection-queue.test.ts.
3. exactConnectionHits (connection-hits.ts) uses folded basename equality
   or routeRanker within directory/directOnly constraints. Duplicate logical
   paths invalidate the view. logicalFiles (connection-paths.ts) walks
   permitted rows; scopedCandidates (connection-view.ts) bounds
   matching paths and identities. For positive connection hints only, a
   missing alternative feed does not veto an independently proven route.
   Exhaustion, ambiguous paths and revision drift still fail closed.
4. Verify each matching in-scope route independently: prepare its instruction
   chain and check live ancestry, shortcut bindings, provider access and
   file identity. Recheck reader, grants and acknowledgements across awaits.
   Deduplicate only verified routes by physical identity. Never disclose a
   failed route, substitute another scope or infer absence from a discarded
   candidate. See connection-hits.test.ts and connection-view.test.ts.
5. For eligible deterministic misses only, index.ts checkMiss relies on queue
   proveMiss and connectionCoverage: one reached scope, complete current
   checkpoints, no match and fresh evidence. Return the oldest proof time,
   not live absence. After candidate projection, recheck authority and
   reader identity. Use current evidence without waiting for background work:
   a refreshing contributing feed cannot prove absence. Ranked results
   cannot prove absence either.

Registered regression anchors in onedrive-catalog-search.integration.test.ts:
"446: registered default" (hit and dated miss), "446: nine ranked" (identity),
"453: fast linked" (unproven route), "446: registered nonblocking" (replacement,
revocation and publication). These synthetic checks do not qualify live coverage.

Host-only diagnosis: follow onFailure from scopedCandidates to
logInconclusive (connection-diagnostic.ts). At projection, an incomplete
walk maps to incomplete_projection; a repeated logical path in
exactConnectionHits maps to ambiguous_alias. Traversal or candidate limits
map to budget_exhausted. Queue candidateRevision drift takes precedence
(stale_revision). Other denials remain unknown; never infer a specific
underlying provider failure. Later prepare/verify phases retain their own
labels. The optional host-only gap describes the first unresolved queue
source (root or link): unconfirmed, missing (folder probe 404), probe,
scan, failed or other. Positive hits do not probe unrelated edges.
This is queue state, not evidence of live absence.
Only an incomplete projection with link_unconfirmed may add host-only
progress for that same first link. The queue samples it at traversal:
unscheduled (outside current targets), backoff (queue throttle or future
due time), paging (unfinished continuation), loading (first request in
flight), restored (queued with a checkpoint awaiting confirmation) or
queued (no such checkpoint). A reset without a checkpoint looks like new
work. For paging, the feed may report accepted pages in this pass
(pass_pages: few 1–9, several 10–99, many 100+) and time since its first
observation (pass_age: recent under one minute, extended one to under
five minutes, long five minutes or more). Failed retries do not count.
Both labels are omitted before the first accepted page or when the pass
is both few and recent. These bands do not identify restarts, account-level
delays or exact elapsed time.
For the latest accepted nonempty page (omitted if the latest page is empty),
page_age uses the same bands since acceptance; page_activity describes
first-seen file or folder IDs, replay of identical metadata, changed metadata
(including reappearance after deletion), or deleted markers. Mixed pages
distinguish mixed_new (includes a first-seen live ID) from mixed_known
(other mixtures, possibly unknown tombstones). Compare in arrival order
against this pass and the retained snapshot only. This is not net growth,
a durable inventory, or proof of a completed pass.
The terminal logger allowlists labels only; no per-tick events. None of
these diagnostics participates in disclosure or miss proof. See the 530
queue and diagnostic tests, the 450 paging diagnostic tests and the 528
registered paging case.

The independent host-only proof field records a staged root blocking
the miss walk (root_pending) or a failed reader rebind check
(reader_replaced or generation_changed). Projection progress alone
does not identify the proof blocker. An omitted field is inconclusive.

Separately, the queue reports an actual root snapshot removal after
reconciliation and successful persistence to the host (`microsoft_graph_catalog_reset`):
`root_version_reset` for conflicting alias versions or `root_checkpoint_reset`
for HTTP 410 with a prior checkpoint. `linked_continuation_discarded` means
that same transition removed at least one pending linked Delta pass. Roots
are always reachable; a link retained through another root is not dropped.
Each label is independently limited to once per five minutes per registration.
No identifiers, counts, exception data or tool fields. These signals cannot
attribute a reset to a search or establish a loop; silence does not exclude
a reset. See the 450 queue and diagnostic tests.

## Operation and rule map

Start at `src/index.ts` (`accountTool` definitions). Read the relevant shared
gates below **and** the operation row. This is a navigation aid, not another
grant list. The [capability matrix](capability-matrix.md) owns route expectations
and explicit exclusions; use `npm test -- src/capability-matrix.test.ts` for
registration, grants and dispatch. At #515: 21 tools, 83 distinct routes
(25 mail, 14 calendar, 6 contacts, 24 To Do, 10 OneDrive, 4 host);
109 matrix rows including 26 exclusions. Count one route per top-level
action or actionless tool, not nested modes, batch members, RPCs or workers.

Paths below are relative to `src/`; unqualified symbols live in `index.ts`.
For each test stem run `npm test -- src/<stem>.test.ts`, e.g.
`npm test -- src/mail-sync.integration.test.ts`. Check the relevant assertions:
the last column names a failure to guard against, not a claim that each
variant has a dedicated regression. Add missing cases before changing behavior.
The shared controls are not all pure or centralized: trace inline branches
and rechecks too. No new permission follows from a route or a passing test.

### Shared gates and non-tool entry points

| Entry | Decision owner | Effect boundary | Test stem | Unsafe counterexample |
| --- | --- | --- | --- | --- |
| Tool selection and discovery | `accounts.ts::routedAccountId`, `routeToolAccount`, `callerCapabilities` | Select policy before exposing grants or opening a vault | `capability-matrix` | Borrow another account's grants |
| Service and root calls | `policy.ts::validatePolicy`, `authorizeOperation` and `authorizeRoot` in that module | `withService` / `withDrive` before credentials | `vault-authorization.integration`, `policy` | Denied request triggers OAuth |
| Hook → execution | `beforeMicrosoftGraphToolCall`, `beforeAccountToolCall`, `classifyApproval` | `concrete` checks bound input and session before dispatch | `session-key-approval.integration`, `hook-composition.integration` | Alter approved arguments or reuse after session replacement |
| Workspace and media inputs | `stage-workspace-file.ts::stageWorkspaceFile`, `openVerifiedProtectedMediaUploadSource` | Snapshot, reopen and check identity before upload | `one-call-staging.integration`, `content-identity-confirmation.integration` | Swap bytes under an approved path |
| Paging and transport | `continuationBinding`, `continuation.ts::ContinuationStore`, `graph.ts::canonicalGraphContinuation` | Resume only bound criteria; `graph.ts::graphRequest` handles provider requests | `continuation.integration`, `reliability-transport` | Follow a foreign URL or replay an uncertain write |
| Token acquisition | `credential.ts::tokenForAuthorizedOperation`, `credential-vault.ts::refreshVaultCredential` | Lock and durable marker before exchange; publish rotation before reuse | `credential-vault`, `credential` | Retry after ambiguous refresh |
| Operator CLI → Gateway | `credential-cli.ts::registerCredentialGatewayMethods` | Scoped status versus administrative sign-in and recovery at the vault | `credential-cli`, `device-code` | Read-only caller starts renewal |
| UI access edit → RPC | `control-ui.ts::save`, `config-ui-rpc.ts::registerConfigurationUiMethods` | Resolve trusted resources and patch policy with native revision checks | `control-ui-save`, `config-ui-rpc` | Overwrite concurrent edits or cross include owners |
| UI repair and resume | `control-ui-tool-exposure.ts::planPolicyToolReconciliation`, `config-activation.ts::ActivationJournal.claim` | Claim exact additions after activation, then native config patch | `config-activation`, `control-ui-tool-exposure` | Replay a lost dispatch or override explicit deny |
| Background acquisition → search | `catalogAuthority`, `retentionAuthority`, `connection-queue.ts::candidates` | Fence publication and separately authorize disclosure per [connection boundary](#approved-connection-catalog-boundary-446-solution-b) | `graph446-readers.integration`, `connection-queue` | Late result survives last-reader withdrawal |

### MIME export key

For a key-limit change, edit `src/message-export-key.ts` and its adjacent
test. Previously the schema and two runtime guards in two files had to agree;
the schema now shares the limit and both guards call the same pure rule.
Run `npm test -- src/message-export-key.test.ts` without provider fixtures.
Keep the registered and stream tests for ordering, identity and private output.
Reuse this split when independent entry points must enforce the same input
rule, not for a single local comparison or similar-looking write policies.

### Registered routes

Read each action with its tool name. For standalone tools the action column
is a dash. The handler in the owner column is the entry into that operation;
follow the named planner or adapter for the narrower decision.

| Tool | Actions | Decision owner | Effect boundary | Test stem | Unsafe counterexample |
| --- | --- | --- | --- | --- | --- |
| `outlook_mail_read` | `list_folders`, `list_messages`, `search_messages`, `get_message` | `mailRead`, `mailListQuery` | Folder and message GETs, bounded output | `continuation.integration` | Change mailbox criteria on resume |
| `outlook_mail_read` | `delta_messages` | `mailRead`, `policy.ts::mailDeltaScope`, `mail-delta.ts::prepareMailDelta` | Recheck folder before next page | `mail-delta.integration` | Resume after pin withdrawal |
| `outlook_mail_read` | `export_message` | `mailRead` → `message-export-key.ts::assertExportChangeKey` → `attachment-download.ts::exportMessageMime` | Verify ID and version before and after MIME streaming to private media | `message-export-key`, `outlook-attachment.integration`, `message-export` | Fetch content on stale metadata or publish after drift |
| `outlook_mail_read` | `list_attachments`, `download_attachment` | `mailRead` | Metadata or bounded private transfer | `outlook-attachment.integration` | Trust an oversized attachment |
| `outlook_mail_write` | `create_draft`, `update_draft` | `planMailWrite`, `mailWrite` | Create or patch intended draft | `execution-contracts.integration` | Revise the wrong message |
| `outlook_mail_write` | `reply_draft`, `reply_all_draft`, `forward_draft`, `prepend_reply_draft` | `mailReplyForwardPlan`, `prependNativeReply` | Native draft creation or in-place edit | `index`, `execution-contracts.integration` | Create before validating the patch |
| `outlook_mail_write` | `update_properties`, `copy`, `move`, `mark_read`, `delete` | `planMailWrite`, `mailWrite` | Exact message PATCH, action POST or DELETE | `policy`, `capability-matrix` | Treat update as delete authority |
| `outlook_mail_write` | `send_draft` | `planMailWrite`, `mailWrite` | Send existing draft only | `capability-matrix`, `reliability-transport` | Treat draft permission as send |
| `outlook_mail_write` | `add_attachment` | `prepareAttachmentWritePlan`, `mailWrite` | Bounded upload to draft | `mail-workspace-attachment.integration` | Swap staged source |
| `outlook_mail_write` | `add_message_attachment` | `planMailWrite`, `mailWrite` | Read MIME and recheck target before POST | `mail-message-attachment.integration` | Target sent during read |
| `outlook_mail_write` | `remove_attachment` | `inspectRemoval`, `removeDraftFile` | Guarded attachment DELETE and readback | `draft-inventory`, `mail-workspace-attachment.integration` | Remove an unreviewed ID |
| `outlook_mail_write` | `replace_attachment` | `checkReplacementGrants`, `replaceDraftFile` | Verify upload before removing original | `mail-replacement.integration` | Delete on digest mismatch |
| `outlook_mail_write` | `sync_attachments` | `draft-sync.ts::syncPlan` and `syncPreflight`; `inspectSync` → `reconcileDraft` | [Preview and apply](#draft-attachment-reconciliation); verify uploads before deletes | `mail-sync.integration`, `draft-sync` | Replay lost DELETE without readback |
| `outlook_calendar_read` | `list_calendars`, `list_events`, `search_events`, `get_event` | `calendarRead`, `eventMatchesSearch` | Scoped calendar and view GETs | `execution-contracts.integration`, `policy` | Leak another calendar |
| `outlook_calendar_read` | `get_schedule`, `find_slots` | `calendarRead`, `authorizeAvailability`, `outlook-availability.ts::rankSlots` | Schedule requests and coverage projection | `outlook-availability` | Treat missing coverage as free |
| `outlook_calendar_read` | `list_attachments`, `download_attachment` | `calendarRead` | Event metadata or private media | `outlook-attachment.integration` | Bypass event scope |
| `outlook_calendar_write` | `create`, `update`, `respond`, `delete` | `planCalendarWrite`, `calendarWrite` | Event writes and meeting responses | `index`, `capability-matrix` | Respond with update grant only |
| `outlook_calendar_write` | `attach` | `planCalendarWrite`, `prepareAttachmentWritePlan` | Event attachment upload | `capability-matrix`, `index` | Accept invalid size |
| `outlook_calendar_write` | `multiwrite` | `planCalendarMultiwrite`, `executeCalendarMultiwrite` | Ordered non-atomic writes | `calendar-multiwrite.integration` | Write before checking all required grants |
| `outlook_contacts_read` | `list_contacts`, `search_contacts`, `get_contact` | `contactsRead`, `sanitizeContact` | Default personal contacts only | `execution-contracts.integration` | Return absence after truncated search |
| `outlook_contacts_write` | `create`, `update`, `delete` | `planContactWrite`, `contactsWrite` | Default collection POST or ID PATCH/DELETE | `contact-fields.integration`, `contact-address-fax.integration` | Clear omitted fields on update |
| `microsoft_todo_read` | `list_lists`, `search_lists` | `todoRead`, `todoSearchCollection` | Bounded list enumeration | `capability-matrix` | Read with create alone |
| `microsoft_todo_read` | `list_tasks`, `search_tasks`, `get_task` | `todoRead`, `todoTaskSummaryPage` | Task lookup and bounded projection | `todo-output-budget.integration` | Clip a result into false absence |
| `microsoft_todo_read` | `aggregate_open_tasks` | `todo-aggregate.ts::readTodoAggregate` | Cross-list reads and coverage | `execution-contracts.integration` | Call partial results complete |
| `microsoft_todo_read` | `list_checklist`, `list_linked_resources`, `list_attachments`, `get_attachment` | `todoRead`, `todoTaskChildPath` | Read children of exact list and task | `capability-matrix` | Resolve child under wrong task |
| `microsoft_todo_write` | `create_list`, `update_list`, `delete_list` | `planTodoWrite`, `todoWrite` | List collection or ID mutation | `capability-matrix` | Delete under update grant |
| `microsoft_todo_write` | `create_task`, `update_task`, `delete_task` | `planTodoWrite`, `resolveDefaultTodoList`, `todoWrite` | Resolve default when applicable, then task write | `todo-default-list.integration` | Guess a default on ambiguity |
| `microsoft_todo_write` | `add_checklist`, `update_checklist`, `delete_checklist`, `add_linked_resource`, `update_linked_resource`, `delete_linked_resource` | `planTodoWrite`, `todoTaskChildPath`, `todoWrite` | Task-scoped child writes | `capability-matrix` | Substitute sibling resource path |
| `microsoft_todo_write` | `add_attachment`, `delete_attachment` | `planTodoWrite`, `todoWrite` | Bounded upload or exact attachment deletion | `capability-matrix`, `index` | Delete using create authority |
| `onedrive_agents_instructions` | - | `oneDriveAgentsInstructions`, `onedrive-agents-instructions.ts::OneDriveAgentsSessionCache` | Discovery and session acknowledgement | `onedrive-agents-instructions` | Reuse stale receipt |
| `onedrive_list` | - | `preflightLogicalRead`, `onedrive-shortcuts.ts::listOneDriveShortcuts`, `graph.ts::driveList` | Authorized children listing | `onedrive-pinned-shortcuts.integration` | Traverse unbound shortcut |
| `onedrive_search` | - | `connection-route.ts::connectionRoute` | Follow [#511 decisions and selectors](#scoped-search-decisions) through live verification | `onedrive-catalog-search.integration` | Report unproven miss |
| `onedrive_read` | - | `graph.ts::contentTypeAllowed`, `graph.ts::driveRead` | Limited content read | `graph` | Parse opaque transfer as allowed text |
| `onedrive_download` | - | `withDrive`, `sandbox-download.ts::stageDownloadedCopy` | Private download and optional sandbox copy | `onedrive-download.integration`, `sandbox-transfer` | Write to host on missing sandbox |
| `onedrive_upload`, `onedrive_update` | - | `oneDriveWriteApprovalCriteria`, `graph.ts::driveWriteSource` | No-overwrite create or versioned update | `media-write.integration`, `one-call-staging.integration` | Replace changed target |
| `onedrive_metadata_update` | - | `onedrive-mutation.ts::planMutation`, `onedrive-mutation.ts::moveVerified` | Metadata patch or verified move | `mutation-routing`, `move-verification` | Accept wrong destination |
| `onedrive_create_folder` | - | `onedrive-mutation.ts::createVerifiedFolder` | Create under verified parent and read back | `folder-readback` | Reuse mismatched folder |
| `onedrive_delete` | - | `onedrive-shortcuts.ts::inspectDelete`, `graph.ts::driveDelete` | Reinspect target before DELETE | `mutation-validation.integration` | Delete changed target |
| `microsoft_graph_capabilities` | - | `callerCapabilities` | Local policy projection | `capability-matrix` | Expose sibling account |
| `microsoft_graph_stage_sandbox_upload` | - | `sandbox-transfer.ts::openSandboxSnapshot` | Session-bound staging, no Microsoft write | `sandbox-transfer` | Escape transfer directory |
| `microsoft_graph_document_process` | `prepare`, `collect` | `documents.ts::processDocument`, `recheckDocument` | Admit pinned inputs, isolate job and collect private results | `documents`, `document-boundaries.integration` | Collect another session's job |

For fixed document routines inside these actions, trace
`routine-schema.ts::checkRoutine` → `routine-dispatch.ts::dispatch` →
`routine-drive.ts::replaceOriginal` or `createCopy` in that module for
applicable writes. Never resend an uncertain append; check
`npm test -- src/routine-dispatch.test.ts src/routine.append-store.integration.test.ts`.
