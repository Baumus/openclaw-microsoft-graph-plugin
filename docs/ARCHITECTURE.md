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
or automatic migration. Live authorized search never depends on it. Only a trusted
sync invocation can populate it from Graph, including the separately bound
on-demand search integration below.

**Require privacy review before enabling persistence**, separately for each
named account and allowed root. Treat names, path segments, relationships,
versions, vectors and opaque sync positions as confidential. Review the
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
No standalone index, vector or cursor files. Host hardening is optional (see
[search operations](SEARCH_OPERATIONS.md#optional-setup)). GCM does not defend against replay of an old valid volume image.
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
This API neither grants access nor changes policy, configuration or model setup.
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
  can expose metadata and vectors. Exclude the whole catalog (including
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

**Optional embedding alternative.** After enabling the exact named account/root pair, a trusted embedding host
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
against live Graph metadata. No broad root Delta probes. Dynamic unpinned
drive-root shortcuts and nonrecursive grants remain outside the catalog.
Installed trusted catalogs support named roots with explicit bindings and
separately provisioned policy-only recursive subfolders without bindings.
The latter keep their original drive/item instruction pin and authorize no
shortcuts; unbound drive roots remain excluded. Both use children only:
Delta cannot preflight arbitrary descendants. Execution checks the requested
chain outside the drive slot. Inside it, require current session/agent/root-pin
cache readiness for every logical directory, including each alias of a shared
target, before accepting progress, indexing, embedding, returning hits or
resuming. Instruction sources remain local; no receipts enter storage.
Managed non-exhaustive catalog failures (including deterministic misses) end partial rather than
falling through to recursive live traversal. Legacy policy-only roots can use installed
catalogs with separate offline provisioning; embedding host bindings remain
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
Explicit `filename_ranked` and optional hybrid discovery additionally consider separator, accent,
limited Latin transliteration, token order and one edit in a token of four
or more characters. Numeric runs including leading zeros must agree. Exact
names sort first, then match quality, logical path and physical identity.
Folder, direct-child, extension and time filters precede physical deduplication;
an exact eligible root-relative logical path wins before filename and stem,
otherwise the first eligible alias wins. Slash-separated ranked queries
are compared as data only, never resolved as requests. Without a usable
catalog such a query returns partial coverage rather than live traversal. Follow the opaque continuation with
unchanged criteria; there is no top-K cutoff. Without a usable catalog,
ranked search reports partial literal results, never a complete ranked miss.
Provider and full-text modes do not use this index. Roll back by stopping
the host, removing the binding, and disabling/purging as above.

#### Offline semantic discovery

**Managed runtime API (#245, setup wiring separate).** After authorization and
explicit operator opt-in only, call `provisionSemanticRuntime(root, true, signal?)`
from the plugin bundle. Supply an existing dedicated service-owned 0700
absolute directory outside the catalog with trusted non-writable ancestors.
Never accept paths from agents. Only a `ready: true` result passes the
synthetic inference probe. Use `managedSemanticEmbed(root)` as the Embed
argument for hybridRank, including after restart. It never downloads or
uses environment-selected Python. Gate both APIs on the operator setting;
the API alone does not change policy, configure storage or register an action.
On failure retain basic search; expose only the returned reason. Do not retry
downloads on startup or search.

The release manifest in src/onedrive-semantic-release.ts fixes HTTPS URLs,
size ceilings and whole-file SHA-256 for Astral standalone CPython 3.12.16
(PSF and bundled components), PyPI NumPy (BSD and bundled notices),
tokenizers (Apache-2.0), the static model below and Ubuntu's trans-de-en
1.9-7 dictionary. Setup extracts dictionary data from the pinned archive
without installing the package or executing its scripts. The derived
terms.txt contains public vocabulary only. No pip, Hub SDK, dependency resolution or
user metadata in requests. Distribution hosts see normal HTTPS transport
metadata. Budget ~200 MiB transfer and at least 600 MiB free per setup.
Requires a trusted Linux x86-64 AVX2 host, glibc >=2.28, GNU tar/gzip,
system libraries including libseccomp.so.2 and kernel filter support.
Before inference imports the worker installs an inherited seccomp filter
denying socket creation, connect and io_uring setup, and requires an EPERM
socket probe. This is network isolation, not a filesystem sandbox. Root,
the service uid, system tools and OS libraries must be trusted; do not
grant agents filesystem writes as that uid.

Setup stages privately, verifies interpreter bytes before extracting wheels,
then checks the complete sorted path/content digest before every inference.
Only successful setup renames into a digest-specific directory. Interruptions
can leave ignored .install-* directories; remove offline. Upgrades leave old
directories intact; revert the plugin to select its old pin. On verification
failure disable managed inference, remove the affected semantic-<digest>
directory offline and explicitly provision again. No automatic repair.
For an offline check on the supported Linux host, place all seven public
manifest files under their exact listed names (including ding.deb and
tokenizer-LICENSE) in .build245. Use Node with native TypeScript stripping
and a private temporary directory under a trusted, non-group-writable home.
From the repository root with dependencies installed:

```sh
npm run build
(
  set -eu
  export TMPDIR="$(mktemp -d "$HOME/graph245-probe.XXXXXXXX")"
  test -n "$TMPDIR"
  trap 'rmdir "$TMPDIR"' EXIT
  node scripts/semantic-eval/provision.mjs .build245
)
```

The probe replays local files instead of fetching, verifies restart and
tamper rejection, and captures the built worker's managed invocation.
A separate test harness replays that worker with synthetic input, verifies
EPERM for socket, socketpair, connect and io_uring_setup without a network
destination, and simulates missing libseccomp and filter load failure before
inference imports. It does not validate network delivery, catalog storage
or the setup UI.

**Legacy operator-managed path (existing configuration):**

Disabled by default. Enable only on a trusted Linux x86-64 AVX2 host with
the protected catalog above. No Microsoft permission changes. For managed opt-in see
[OneDrive search operations](SEARCH_OPERATIONS.md#optional-setup).
The following manual steps apply only to legacy provisioning while the
host is stopped; neither package installation nor search
downloads models or dependencies.

1. Prepare a dedicated operator-controlled Python virtual environment with
   NumPy 2.5.5 and tokenizers 0.23.3 from reviewed
   wheels. Set the host environment variable `MS_GRAPH_SEMANTIC_PYTHON` to
   its absolute Python executable path. The interpreter, packages, environment
   and their parent directories must not be writable by agents or other
   untrusted users. Deny network egress for the interpreter.
2. From [static-similarity-mrl-multilingual-v1](https://huggingface.co/sentence-transformers/static-similarity-mrl-multilingual-v1/tree/b68f4122911bcffcd6e1f695f2d99cd6788972d8)
   stage two regular files in a private read-only directory. Set
   `MS_GRAPH_SEMANTIC_MODEL` to its absolute path. Verify SHA-256:
   - `onnx/model_int8.onnx`: `9eaf678438a0c2669e7388e90fd8ef25c3138dd3155cb0d62fd8114760405a3a`
   - `0_StaticEmbedding/tokenizer.json` as `static.json`: `11aaf894a4ccf3d95e8830e27c0f8152791fbbff2b988e29a265580b86edd216`

   Use the basenames model_int8.onnx and static.json directly under
   the model directory. Earlier MiniLM files are incompatible; retain
   them separately for rollback. Legacy provisioning does not load the
   managed dictionary.
3. Set plugin option `oneDriveSemanticSearch: true` and restart. Use a
   location and query without an explicit mode or exhaustive flag. Explicit
   modes and deterministic `findAll: true` never use the worker.

Discovery uses the current authorized snapshot (under five minutes old),
not instantaneous remote revocation knowledge. Check the root, pins and
requested folder live. Filter aliases before physical deduplication and
scoring. Re-resolve every returned path and one lookahead live; discard
the page on any discrepancy. Recheck the grant and snapshot generation
before disclosure. No full-corpus Graph verification on warm searches.

Enabling this feature authorizes local derived-vector persistence within
the reviewed catalog boundary. The first scoped search prepares missing
document vectors on demand, after sync has committed a usable projection.
An additive SQLite table in the same v2 database stores AES-256-GCM sealed
1,024-dimensional signed int8 vectors under separate revision-derived keys.
Only the validated projection defines membership. Reuse requires the same
grant, credentials, policy, binding, encoder revision, drive/item, parent,
version, modification time, name and logical alias. Deleting a snapshot
deletes its derived rows. Old fingerprints cannot score changed documents;
expired or future rows are pruned on cache access (24-hour retention).
No incompatible schema migration. No stored query text, query vectors,
scores or provider responses. A private in-memory cursor binds a criteria
digest and ordered positions to the generation; no model work on resume.

Limits: 25,000 scoped physical files, 50,000 cached rows per root database
across grants (about 51 MiB encrypted payload for new rows plus SQLite/index/journal
overhead). Each initial request prepares at most 12 chunks of 96 documents
within a 12-second inference budget and the operation deadline. Completed
chunks survive interruption. Unfinished coverage, over-budget scopes or
unavailable workers give lexical ranking only; a later fresh search can
resume preparation. No semantic ranking of a partially prepared set.
Narrow the scope to reduce cold-start cost.

One concurrent child per module, minimal environment, no shell, 5 s wall
time, 4 CPU seconds, 1536 MiB address space and single-thread CPU execution
per child. Keep host and child inside the same private boundary; keep
sensitive data out of application diagnostics. Verify artifacts in memory. Pass only logical titles
(filename stem then nearest folders first) or a separate query via stdin.
At most 512 UTF-16 units and 64 tokens per text. Only the stem is embedded;
folder context is passed in the title frame but ignored by the encoder.
The worker reads a fixed quantized table from the hash-verified model
without running an ONNX graph. It averages token vectors and normalizes
the result. Documents are compacted to signed bytes; queries are not.
No bodies, tokens, Graph identifiers or service configuration go to the model.

Exact logical path, filename and stem take precedence. Below those tiers,
add lexical evidence (2 divided by 2 plus the lexical penalty, i.e.
`2 / (2 + penalty)`) and cosine similarity. When loaded, the public dictionary
adds 0.10 per matching query group (maximum 0.20). For semantic-only
suggestions subtract 0.15 if ordered decimal digit runs in the stem
differ from the query (including leading zeros and empty sequences).
Require a final score of at least 0.20 if either side contains digits and 0.10
otherwise. Ignore folders and extensions for this comparison. The adjustment
depends only on this hit and query, never on sibling counts. Keep every
lexical match and every qualifying suggestion, without a relative rank or
top-K cutoff. Break ties by lexical quality, path and physical identity.
Label semantic-only hits `match_type: semantic_suggestion`. Scores are not
probabilities. Coverage is always partial. Unavailable inference reports
`semantic_available: false`; an invalidated cursor ends partial.

**Rollback:** stop all consumers, remove the option and both environment
variables, and remove dedicated artifacts if no longer used. Rebuild the
catalog to discard vectors and metadata, or disable/purge for live-only
search, before restarting. Disabling inference alone does not erase data.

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
