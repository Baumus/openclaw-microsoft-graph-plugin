# Architecture

## Purpose and boundary

The plugin is one Gateway-owned boundary between optional OpenClaw tools and Microsoft Graph v1.0. It owns policy evaluation, credential retrieval, delegated token exchange, request construction, provider-response validation, bounded output, private-media transfer, and approval gates.

The plugin does not own user intent, business policy, data-retention decisions, Microsoft tenant administration, consent administration, or OpenClaw host security. It does not provide a generic Microsoft Graph proxy.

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
- The plugin persists encrypted OAuth credential envelopes and an authenticated secret-free write-ahead refresh marker (`in_flight`, then `quarantined` after uncertainty). It does not persist Graph content, access tokens, or continuation URLs.
- Private-media downloads use opaque `media://inbound/...` artifacts managed by OpenClaw. OneDrive download accepts any syntactically valid MIME type under existing root/per-agent read grants, independently of the narrower content-reading MIME eligibility list. Upload/update likewise accept arbitrary syntactically valid MIME types as opaque transfers, without loosening policy, approval, source, or integrity checks. It streams untrusted bytes without parsing, rendering, or executing content; missing MIME uses `application/octet-stream`. MIME normalization, filename safety, metadata/folder checks, bounded streaming, cancellation, byte equality, and SHA-256 remain enforced.
- Uploads accept only canonical private-media URIs and revalidate containment, file identity, size, and links.
- Continuations are opaque random handles bound to caller, service, action, policy resource, and normalized criteria.

### OneDrive metadata catalog (issue #218; disabled by default)

This is a local storage API, not a tool, grant, background worker, search mode
or automatic migration. Live authorized search never depends on it. Only a separate trusted
sync invocation can populate it from Graph. Search results are unchanged.

**Require privacy review before enabling persistence**, separately for each
named account and allowed root. Treat names, path segments, relationships,
versions, vectors and opaque sync positions as confidential. Review the
purpose, scope, host isolation, key custody, expiry and disposal plan. Do not
put this state in an agent workspace, memory, synced directory, diagnostics or
backups. Do not persist bodies, extracted text, instructions, queries, tokens,
credential material or provider request/response objects. No remote inference.

#### Local operator runbook

Use the installed package's named export `manageOneDriveCatalog(storage, action)`
from a trusted local maintenance process with all catalog users stopped. No
Gateway RPC or agent surface. Supply canonical absolute `directory` (an existing
dedicated owner-only 0700 directory on a trusted local encrypted volume under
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
- `rebuild` discards every agent's snapshot, vectors and checkpoints in that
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
No standalone index, vector or cursor files. Use encrypted swap and disable
core dumps. GCM does not defend against replay of an old valid volume image.
Use fresh grant epochs after recovery and never restore stale snapshots.

#### Scoped synchronization (#219)

After privacy review and local enablement, a trusted caller can invoke the
package export `await syncOneDriveCatalog(scope, { token, pages: 4, signal })`
for on-demand refresh. No worker starts automatically. For a maintenance tick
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
- `contains(route, { drive, item })` must verify live physical folder containment
  before each children request, including resumed pages. The synchronous
  `authorized` predicate must also cover sync units, staged metadata and
  routes, not just projected items. Refresh independent evidence outside
  transactions; fail closed if it cannot be obtained. Do not log callback data.

Each physical target has a separate encrypted cursor and parent map, shared
only by independently admitted aliases. Delta applies last occurrence by ID,
then rebuilds paths after the terminal page. Children starts empty each round;
it is partial even at the end because concurrent moves can race the walk.
No status establishes global completeness. Only exact Graph v1.0 collection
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
optional local vectors and per-target observation, coverage and opaque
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

`src/index.ts` is bundled to `dist/index.js` for Node 24 and newer supported host runtimes. Runtime dependencies remain external and are declared in `dependencies`, including exact-pinned `@openclaw/fs-safe` 0.21.1. `openclaw plugins build --check` verifies generated manifest/package metadata without rewriting it. The npm `files` allowlist ships only runtime code, static metadata, consumer documentation, the icon, synthetic JSON5 policy objects, and the bounded JSON helper.

### Recoverable UI activation

The configuration UI uses a bounded server-side activation intent for include-split saves. Policy writes remain native `config.patch`; policy activation is proven by the generation-bound policy hash. Only then does an admin-scoped RPC atomically claim the exact reviewed tool additions against the current policy/source/tool baseline, before the UI issues the second native CAS write. This intent survives UI module/page and Gateway plugin-generation replacement without browser storage. Polling remains paced while a durable operation is pending, including after the initial one-minute fast observation window. No automatic duplicate plugin reload or interrupted admitted work is introduced.

The intent is not a generalized workflow queue or permission reconciler: one operation, one authenticated owner, a 24-hour lifetime, exact changed targets, and one tool dispatch. A lost claim/write response is reconciled from persisted config; it cannot replay a revoked grant. Explicit cancellation and fresh access review recover unresolved outcomes. See `OAUTH_ACCESS_MATRIX.md` for authority and storage boundaries.

Activation CAS revisions use the request-context Gateway config revision projector when available (2026.10.8+), with raw SDK revisions only on older hosts. The journal never returns a raw snapshot hash on hosts that project public revisions. Native `config.patch` independently checks the returned revision before writing.

If a fresh page opens while plugin RPCs are unavailable during native drain, intent discovery remains pending and is retried after generation recovery. Unavailability is never interpreted as an absent journal; saved-policy validation is refreshed before reconstructing the exact continuation. Dirty drafts, revoked administration and stale view epochs are never replaced by late discovery replies.
