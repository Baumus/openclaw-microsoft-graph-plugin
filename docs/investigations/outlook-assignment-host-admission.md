# Outlook assignment host admission (#155)

## Operator setup (experimental, not production-qualified)

The [user walkthrough](../../README.md#outlook-folder-assignments-optional-experimental)
covers tool inputs and controls. Use the following checklist before attempting
activation. No assignment listener is enabled by default.

1. Enable the plugin entry and its connector (`config.enabled: true`).
   Under `plugins.entries["microsoft-graph"].config`, set the optional
   integer `outlookAssignmentMcpPort` (1024–65535). Use the same free port
   below. The Gateway must perform full startup registration with state
   resolution, service API v3, `sessionWork` v1 with `withCurrent` for live
   calls, tool-free `runtime.subagent.complete`, native tool approvals,
   current config, agent routing, default model resolution and a Telegram
   outbound text adapter. UI management and repair also need personal Gateway request
   authority. Tool discovery alone does not establish these capabilities.
2. Under the Gateway's resolved state directory, provision
   `plugin-data/microsoft-graph/assignments/` **before startup**. Use a
   private directory (0700) and regular, single-link files (0600) accessible
   to the Gateway service user. No symlinks or group/other access. The four
   text inputs are each limited to 64,000 bytes.

   | Required file | Purpose |
   | --- | --- |
   | `server.pem`, `server.key` | PEM server certificate chain valid for IP `127.0.0.1` and matching private key |
   | `client-ca.pem` | CA trust for the dedicated Core client certificate |
   | `client-pins.txt` | 1–8 whitespace-separated SHA-256 client certificate fingerprints, each 32 colon-separated hex bytes |
   | `assignments.sqlite` | Pre-existing writable database; an empty file is sufficient only for a new installation. The service initializes tables. |

   Do not truncate existing state. The plugin creates a separate private
   `cron.sqlite` for the one-shot reservation and verified job identity
   during provisioning. Protect both databases, sidecars and backups.
3. Enable Core Cron with service `getCron()`, `isEnabled`, list including
   disabled jobs, add and isolated script/MCP execution. Merge this example
   into the **Gateway** config, not the plugin policy. Replace the example
   port and client paths; the operator supplies the dedicated client pair
   and configures Gateway trust for the server issuer. Keep verification on.

   ```json5
   {
     cron: { enabled: true },
     mcp: { servers: { msgraphassignments: {
       url: "https://127.0.0.1:18443/mcp", transport: "streamable-http",
       sslVerify: true, clientCert: "/path/to/client.crt", clientKey: "/path/to/client.key",
     } } },
   }
   ```

   The loopback listener requires TLS 1.2 or newer, a trusted client chain
   **and** a pinned leaf. The static server name is fixed. The silent job
   allows only `msgraphassignments__tick` with no arguments, budget one and
   delivery `none`. This authorizes a wake, not mailbox access, assignment
   selection or a recipient. Never substitute a Gateway administrator token.
4. Verify the selected connection's delegated `Mail.Read`, agent `read` on
   `me` and effective `delta_messages` access to the exact folder. Read
   normally includes Delta, but explicit folder pins still restrict it.
   Delta alone is insufficient. Check the optional tools in the agent's
   effective allowlist; do not assume a mail toggle enables assignment tools.

## Standing service grant

The operator authorizes service work once at deployment. The owner
authorizes each assignment separately. Neither starts monitoring alone.
Choose one mode under `plugins.entries["microsoft-graph"].config`:

- **Owner setup** (off by default): set `"outlookAssignmentOwnerSetup": true`
  **instead of** the entire `outlookAssignmentServiceGrants` property in the
  example below. Do not combine them, even with an empty list. This delegates
  selection to **all eligible owners** for connections and folders their
  routed agents are already permitted to monitor. Use only if this is
  intended. No per-folder operator edit is needed. The plugin binds one
  exact scope to the approved assignment, not a reusable grant, and does
  not edit the Gateway configuration.
- **Exact grants** (example below): keep owner setup off if the operator
  must explicitly approve each combination of owner, bot, agent, mailbox
  connection, folder and model. An owner cannot widen that scope.

Switching modes does not migrate existing consent. Revoke old assignments
and review replacements in the intended mode.

Merge the relevant fields into the Gateway config; preserve
existing entries and restrictions. This example assumes a configured bot,
agent route, provider and Graph connection. Replace the illustrative IDs,
folder (from `list_folders`) and model with their exact values.

```json
{
  "commands": { "ownerAllowFrom": ["telegram:123"] },
  "channels": { "telegram": { "accounts": {
    "work": { "dmPolicy": "allowlist", "allowFrom": ["123"] }
  } } },
  "agents": { "entries": { "main": { "model": "fixture/test" } } },
  "plugins": { "entries": { "microsoft-graph": {
    "enabled": true,
    "subagent": {
      "allowModelOverride": true,
      "allowedModels": ["fixture/test"]
    },
    "config": {
      "enabled": true,
      "outlookAssignmentMcpPort": 18443,
      "outlookAssignmentServiceGrants": [{
        "telegramAccountId": "work",
        "telegramSenderId": "123",
        "agentId": "main",
        "connectionKey": "default",
        "folderId": "AAMkExampleFolderId",
        "model": "fixture/test"
      }]
    }
  } } }
}
```

- For exact grants only: up to 128 grants; **exactly one** must match. Duplicate matches block
  work. Use a numeric sender **string**, the exact configured bot account,
  and `default` or `named:<id>` for the connection.
- In **both modes**, require an explicit
  `commands.ownerAllowFrom` entry for the owner (here `telegram:123`).
  For an account-scoped owner, the plugin accepts
  `account:telegram:work:123` on Core 2026.12.10 and later. Do not broaden
  owner access for compatibility. Any applicable `commands.allowFrom`
  restriction must permit that sender.
- The example is for a DM without a linked profile. If Core supplies a
  profile and you use exact grants, include its exact `"profileId": "person-example"` in the grant
  alongside `telegramSenderId`. Use a personal ID (1–128 characters),
  not `gateway-owner`. Omission is not a wildcard. The Control UI
  handoff needs that same profile in the owner DM. A profile ID is an
  additional match, not a source of background authority. Do not rely on
  Core propagating a profile unlink to the service: revoke the assignment
  and withdraw its service permission when removing access.
- Telegram and the selected account must be enabled. Only `default` may
  use channel settings without an account entry, and only if there are no
  configured accounts. Use `allowlist` or `pairing` with an **explicit**
  sender ID or `telegram:<id>` in the effective `allowFrom` list and any
  nonempty channel-wide list. Pairing alone or a wildcard is insufficient.
  A disabled channel DM policy blocks use. Applicable channel and account
  `direct` rules must permit the sender and not disable the DM, require a
  topic, or define `tools` or `toolsBySender`.
- The DM must resolve to the one matching entry in `agents.entries`. The
  resolved default `provider/model` must match any required grant and appear in any
  nonempty `agents.defaults.models` catalog. Set `subagent.allowModelOverride`
  to `true` and explicitly list the exact model in `subagent.allowedModels`
  on the **plugin entry**, alongside `config`. A wildcard in this list
  blocks use. Both sample and scheduled analysis pin the reviewed model.
  The plugin must also pass global plugin allow/deny rules. Do not weaken
  existing access controls to enable assignments.

## Review and activation

For a request to start monitoring in the private chat, resolve the exact
source using folder metadata, clarify ambiguous choices and prepare the
review. Call activation with that review to show a **single** decision
covering setup and future work. Do not ask for a second chat confirmation
or run samples or test notifications by default. If asked only to prepare
a draft, stop at review. Denial does not activate the assignment.

Core must identify the sender as owner in an unthreaded Telegram DM, supply
an explicit bot account, and match the positive numeric sender ID to both
the native chat ID and delivery target (optionally prefixed `telegram:`).
The profile must match for UI handoff. A group, thread, last-used route or
typed address cannot substitute. Reviews stay in memory, bound to agent,
session key and session ID. After expiry, reset or reload, request a fresh
review. Each sample, notification and activation needs its own native
`allow-once` decision within 120 seconds; chat confirmation is not approval.

From an original owner Telegram DM, `outlook_assignment_review` takes
an explicit connection key (`default` or `named:<id>`), exact folder ID,
optional sender and subject filters, assignment, expectedOutput and delivery
(`prompt` or `digest`). It uses the invoking agent. With Mail.Read the
plugin verifies the mailbox root, walks the exact parent chain to that root
(maximum 32 levels), and displays the connection key, a fingerprint of that
Microsoft mailbox, the full folder path and Telegram bot account/chat.
The fingerprint is not a verified email address: no User.Read grant is assumed.
The full root hash is pinned and checked on subsequent token acquisition.
A new mailbox behind an unchanged connection key is not a substitute.

In Control UI → Agent access, use **Show request for private chat** to
generate a local review request. Inspect and paste it only in the selected
agent's private owner DM. It contains the folder ID, connection, filters,
task and delivery mode, not a destination or approval. Pasting shares these
settings with the channel and chat model. This works without a browser
profile in Telegram (the expected case on Core 2026.12.10); omit profileId
from any exact grant and manage the assignment in the original DM.

On hosts that stamp the same personal profile in both contexts, use
**Prepare private review** instead to avoid pasting the settings. A personal
operator.admin can prepare a five-minute draft for a specified agent.
Only the matching profile's owner DM and agent can take that single-use
draftId with `outlook_assignment_review`. Browser-supplied recipient and
path notes never supply authority. Alternatively prepare the same review
directly in the DM. Both review handles and UI drafts expire in five minutes.
With an explicit messageId selected from `outlook_mail_read` list_messages,
use `outlook_assignment_sample` with that reviewId. This separately approved
read uses listing IDs (not background Delta's ImmutableId preference), verifies
the same folder and checks selection before inference; no notification.
`outlook_assignment_notify` takes reviewId only, asks for separate approval,
and sends fixed synthetic text only. Neither operation creates an assignment.
A missing receipt is not success; do not retry an uncertain notification.
`outlook_assignment_activate` takes only the reviewId. Its one-shot native
approval binds the saved review and call. Check the displayed model,
duration, selection, instructions and private destination. Activation
checks the current invocation, matching service policy, route, Graph
permissions, mailbox fingerprint, folder path, adapter and scheduler. Only
then does the plugin persist the approved settings and standing consent
**until revoked**, subject to current permissions. No per-message or periodic
approval is required.

Activation reports `initializing` until the first complete baseline. Existing
contents are not processed. Direct deliveries, rules and moves detected later
qualify even for old messages; read state is irrelevant. Brief moves can be
missed.

Use `outlook_assignment_status`, `outlook_assignment_pause` and
`outlook_assignment_revoke` with the returned assignmentId in the original DM.
Status with `{}` lists owned IDs. For standing assignments, status, pause
and revoke can survive a session ID change if Core verifies the same
owner DM, agent and session key. Pausing discards pending
results, suppresses queued processing and resets the checkpoint. To resume,
use `outlook_assignment_revise` with assignmentId and only the desired
instruction, output, filter or delivery changes (or none). The user must
approve the entire replacement via `outlook_assignment_activate`. It checks
the pause epoch, original owner, source, route, current policy and
Cron; it replaces the consent without resetting replay history. Paused mail
is skipped by a fresh baseline. Use a separate assignment for another source,
agent or destination. Personal Control UI lists only profile-bound operational
status and supports pause, revised/unchanged DM handoff and confirmed disable.
It cannot activate, read mail or publish a private result on its own.

## Current permissions and revocation

The saved conversation identifies the management context. Background
work does **not** borrow the old session, renew a Core grant or impersonate
the owner. The service checks the saved binding and approved draft against
current policy during Graph reads, before tool-free inference and before
publication. It requires the approved service mode (owner setup or a matching exact
grant), configured Telegram owner,
allowlisted DM and agent route, approved model, enabled connector, current
Graph permissions and pinned mailbox. Changes to the recorded tool,
sandbox, model or plugin subagent settings can block work even if the
service mode still matches. Neither a Cron tick nor a policy fingerprint grants
access. Delivery needs the original bot/chat and a working adapter; there
is no fallback destination.

Disable `outlookAssignmentOwnerSetup` to block owner-setup work, or
remove matching exact grants to block their scope in operator-managed mode.
Detected access loss can discard pending results. Restoring access can let
an unrevoked assignment run again. For a permanent stop, explicitly revoke
the ID; a restart, session reset or missing grant is not revocation. A stop
cannot recall a message already sent or guarantee cancellation in transit.

**Legacy records:** The earlier Core session admission on 2026.12.10
expired after seven days. That limit does not apply to standing consent.
Records without standing consent cannot run in the current service, resume
as standing assignments or authorize Cron repair. They are not upgraded
by adding a grant. Legacy DM controls require the original session ID and
lifecycle revision. Revoke through available original controls, then review
and approve a new assignment if wanted. Inspect gaps manually: the new
baseline skips existing messages and has independent replay history.

## Shared Cron

First approved activation provisions one shared enabled Core script job
(five-minute target, no delivery) with independent exact readback.
Do not use `microsoft-graph.assignments.stageCron` for setup: it stages a
disabled job, which activation will not re-enable. The MCP client,
certificate trust and private database are deployment prerequisites. Existing
jobs are inspected at startup, status and work boundaries, never patched.
For an independently verified missing job only, a personal operator.admin
may explicitly call `microsoft-graph.assignments.repairCron` with
`{agentId, intervalMs:300000, previousId, confirm:"replace-missing-only"}`
using the original job identity. A matching saved job receipt and an
unpaused standing assignment with matching interval, valid consent and
current service and Graph policies are required. Disabled, edited,
ambiguous and pending jobs
remain interrupted. Do not retry an uncertain create or remove its reservation.
No automatic drift overwrite: the service handle lacks conditional updates.

## Data lifecycle

The local database holds the approved settings (including filters and
instructions), consent, conversation and recipient binding, due times,
Delta checkpoint, processing history and pending results. Treat this as
private data. A tick considers at most eight due assignments. A Delta
round must complete within 100 pages. Each successful non-baseline check
processes at most one queued candidate per assignment, so a backlog can
delay results. The plugin fetches sender,
subject and plain-text body together before checking the exact sender and
subject substring (both case-insensitive). Subjects over 512 characters or
bodies over 24,000 are not analyzed. Only selected, in-limit subjects and
bodies go to tool-free completion with the instructions and expected output.
Derived results may include a short evidence quote and suggested reply.
Hourly UTC digest boundaries group up to five due results per delivery.
Confirmation requires a Telegram message ID and matching chat target with
no outcome flag. It removes the pending result, not the Telegram message.
An uncertain send is not automatically retried. Results expire after 24 hours (sweep at
startup, every minute while running and before publication), or are discarded
on retirement or a detected authorization loss. Processing IDs, checkpoints
and receipt counts remain independent of results for replay protection.
The plugin adds the connection key and immutable message ID to the private
result, never relying on a model-generated reference. No lookup is implied:
a later read still requires the appropriate current grants. Completed IDs
become assignment-scoped hashes on skip, delivery or discard. Stranded raw
IDs without a pending result age out after 24 hours as indeterminate, with
a possible gap; pending results use their own 24-hour limit. Disable removes
the draft, route and checkpoint immediately and expires tracking history
after one day, retaining an opaque revoked ID tombstone to prevent reuse.
Model and Telegram retention are separate; neither is controlled here.
No plugin memory/index write is part of the processing path.

## Status, recovery and rollback

- Check `outlook_assignment_status` with the ID or **Refresh my assignments**
  in the profile-bound UI. Compare the last successful check, baseline,
  possible gap, processed, delivered, unconfirmed and expired counts.
  `tracking_last_observed` is historical, not a guarantee of current access.
  An invalid Delta checkpoint requires a new baseline on a later check;
  inspect the affected interval separately under current authorization.
- For `interrupted` or stale checks, inspect scheduler availability, exact
  job identity and settings, listener startup, client trust/pins, then
  standing consent, service mode, Graph grants, model and original
  channel policy. A successful Cron run is not proof of a successful
  poll or delivery. Restore only the intended prerequisites, then verify
  the next check. Never copy a grant, retarget delivery or replay a send
  to resolve uncertainty.
- To roll back, revoke affected assignments while controls are available.
  If retiring the entire feature, first account for all users of the shared
  trigger. Have the operator stop that verified job, remove owner setup or service grants,
  the port opt-in and dedicated MCP entry and reload through normal change
  control. Removing the port alone neither revokes saved assignments nor
  erases data; offline cleanup waits until the service runs again.
  Do not delete the job receipt or restore an older database as a
  substitute for revocation.

## Isolated restart verification

Use synthetic data only: no personal config, provider credentials, real
mail or external sends. From a development checkout with repository
dependencies, Node with `node:sqlite`, OpenSSL and an installed OpenClaw
distribution, run `node scripts/check-outlook-assignment-restart.mjs`
(optionally pass the OpenClaw package directory). The script creates
disposable state, certificates and a fixture plugin, not the production
connector environment. Repeat with `--owner-setup` after the package
directory to exercise the combined approval without per-folder grants.

The fixture advances the plugin clock across the former seven-day boundary;
no wall-clock wait is needed. The first four phases start distinct Gateway
processes and manually run the same enabled five-minute Core script job
once per process. The script checks for one job after repeated provisioning,
one parameterless mTLS MCP tick per run and no Core delivery. Two
assignments establish baselines, then advance
saved cursors and produce simulated receipts for distinct chats. Replaying
the same IDs causes no duplicate processing or send. After retiring one
assignment on shutdown only the other runs. Ledger checks require hashed
completed IDs and no retained result rows. A fifth process verifies that
the controller preserves an operator pause and schedule edit, then permits
one replacement after removal with an explicit synthetic repair grant.
It checks the replacement by ID and keeps an unrelated disabled job intact.

This exercises real Core Cron and MCP with repository modules, **not** the
complete plugin entry or wall-clock scheduling. Owner approval, Graph,
model and Telegram are simulated. It does not establish native approval
routing, profile propagation, unlink visibility, transport
receipts, cancellation before a physical send, or provider quality.

---

## Historical evidence only — OpenClaw 2026.12.5–6

The following probes predate the standing service implementation. They
are not current setup instructions or requirements for session renewal.

### Observed in OpenClaw 2026.12.5 (b7d7094)

The Gateway implementation of PluginServiceSessionWorkV1 registers each
admission with a 604,800,000 ms (seven day) TTL. Both a repeated admit for
an existing matching ID and a scheduled run read the saved admission;
neither refreshes its TTL. Once the saved entry is not available, run
returns unavailable without invoking the job. Admission requires the
original authenticated invocation and cannot be refreshed by a background
job or by copying the admission into plugin-managed state.

This is source evidence for this exact host version, not a timed runtime
test. The restart harness above substitutes host admission; it does not
verify persistence of a genuine Core admission.

### Early conclusion on activation

A one-time, ongoing assignment cannot rely solely on this capability.
Even proving recovery after one restart would not prove operation past
the TTL. Do not silently renew via privileged CLI, use a generic agent
turn, or reuse a saved recipient address as permission. The initial
investigation recommended deferring activation pending standing authority
and a verified private publication route.

### Scheduler alternatives checked

- Requester-bound scheduled plugin commands restore and recheck the original
  requester, but have a maximum seven-day deadline and 100 attempts. Plugin
  reload or changed code can also retire the schedule. They do not replace
  a standing grant.
- Headless recurring scripts avoid an ordinary agent turn and have native
  delivery, but their documented tool bridge exposes explicitly allowed MCP
  servers, not an arbitrary native plugin tool. At that point the Microsoft Graph
  plugin did not expose an MCP endpoint for assignments. A new endpoint
  would need its own qualified authentication and revocation boundary; do not
  add a loopback or shared-token bridge to work around that boundary.
- A scheduler callback supplies timing, not authority. An ordinary recurring
  agent turn is outside the agreed execution model.

The host prerequisite is a standing grant bound to the authenticated
operator, exact assignment and private destination, checked before each
read, inference and publication. The grant must survive routine restart
without inheriting broader tool privileges and stop upon revocation or a
changed destination. Validate both paths with synthetic data before
connecting production effects.

### Upstream precedent

- [OpenClaw #168323](https://github.com/openclaw/openclaw/issues/168323)
  asked about recoverable isolated inference and acknowledged delivery.
  It was administratively closed; that closure is not evidence of a fix.
- [OpenClaw #201516](https://github.com/openclaw/openclaw/issues/201516)
  was withdrawn in favor of a prototype using a cron agent turn. That
  alternative does not meet Outlook #155's no-ordinary-agent-turn requirement.

A narrow upstream request should focus on what is still missing on 2026.12.5:
an explicitly confirmed standing grant (not a longer generic operator session)
and publication to one verified private destination with an inspectable
acknowledgment. Ask for the supported API or a host-owned implementation;
do not request arbitrary session mutation, broader scopes, or raw credentials.

### Core Cron provisioning path

The installed Gateway SDK documents the plugin service's `ctx.getCron()`
handle for listing, creating and updating Core jobs; this avoids a separate
scheduler or a privileged CLI bridge. It is scoped to the service lifetime.
Use a fresh handle after scheduler replacement. `isEnabled()`, when available,
reports whether automatic scheduling is on; job existence does not imply it.

Do not equate this handle with the Gateway RPC: the RPC schema supports
`expectedConfigRevision` for updates, but the inspected service wrapper
forwards its service-lifetime commit guard, not that RPC precondition.
Before enabling repair, verify a supported conditional write or a narrower
operation that cannot overwrite a concurrent operator change. A declaration
key can deduplicate job declarations but cannot prove ownership, permission,
or why a prior job disappeared. If those facts cannot be established, leave
the job unchanged and report interruption.

This is evidence for job management, not for authority to process email or
deliver results. Verify the parameterless MCP tick and recipient separately.

### Isolated service probe (OpenClaw 2026.12.6)

An external synthetic plugin configured with manifest `activation.onStartup: true`
loaded and entered its registered service on Gateway startup. Without that
manifest field the enabled, operator-managed fixture was discovered but not
loaded at startup. The probe used `ctx.getCron()` to list jobs including
disabled entries and to add only a disabled, isolated script job with no
delivery when absent. On two subsequent service starts the fixture observed
exactly one matching job, with the same ID, disabled state, script kind, and
delivery mode `none`. The initial add did not have a captured fixture receipt;
the first captured receipt showed the job already present. The fixture used a
unique test name in private state, not a production ownership predicate.

This verifies service activation and restart readback on the tested host.
It does not verify Outlook plugin registration, authenticated MCP ingress,
compare-and-swap repair, or assignment-level authorization.

A follow-up from fresh private state captured both operations directly: zero
matching jobs at first service start, one disabled script job after `cron.add`,
then one job with the identical ID after restart. Delivery remained `none`.
Both assertions passed. This closes the missing first-create receipt for
the synthetic service only; it does not qualify repair or the Outlook ingress.

The repository's singleton Cron controller and SQLite binding store were
subsequently bundled into the isolated external service fixture. With a
synthetic staging grant and empty state, the controller returned
`staged_disabled` using real Core add and exact readback. On restart, with no
staging grant, it returned `disabled` and Core listed exactly one matching
declaration with the original ID, disabled and with delivery mode `none`.
This qualifies the controller on 2026.12.6, not Outlook's runtime registration,
real consent, active Cron-to-Outlook MCP ingress, or automatic drift repair.

The built Outlook plugin itself was then loaded on the isolated 2026.12.6
Gateway with the fixture's previously verified job and binding database.
Its registered startup service reported `Outlook assignment Cron inspection:
disabled`. This is a real plugin-entry and readback check with seeded
synthetic state, not proof that the Outlook plugin creates or executes the job.

The actual Outlook staging service module (including private file creation and
the SQLite reservation) was also exercised inside a fresh isolated external
service fixture. Two calls with synthetic authority returned
`staged_disabled` then `disabled`. This confirms the public Core service API
accepts the current every-job payload. The fixture supplied synthetic authority;
it does not qualify a real operator approval or MCP transport.

### Cron MCP identity boundary

The current [script payload documentation](https://docs.openclaw.ai/automation/cron-jobs/payloads#script-payloads)
permits static MCP tool selection using an exact toolsAllow entry. The
[requester-scoped MCP documentation](https://docs.openclaw.ai/plugins/sdk-overview/infrastructure#requester-scoped-mcp-connections)
explicitly excludes Cron runs from requester-scoped resolution; Core's
Cron MCP acquisition also supplies no verified sender to that resolver.
A saved job's creator check and the tool allow-list therefore do not pass
a personal identity to the MCP endpoint. Do not equate transport authentication
with authority to read a mailbox or choose an assignment.

A static MCP connection is a candidate only if its independently authenticated
identity grants the parameterless wake and nothing else. Each assignment must
instead borrow its own current persisted authority, including after a restart.
Do not use a shared Gateway administrator token, reachability, or MCP input
fields in place of that separation. Neither static OAuth configuration nor
the isolated transport fixture proves that the repository has such an
end-to-end production binding.

The [MCP configuration reference](https://docs.openclaw.ai/gateway/config-extensions)
documents client certificates and keys for HTTP MCP. Core's MCP transport
passes those fields to its HTTP fetch implementation. A dedicated client
certificate is therefore a candidate for authenticating a wake-only service
principal without using a shared Gateway administrator token. It is not a
personal identity or an assignment grant. Keep normal server certificate
verification enabled. An isolated acceptance test would need to prove that
the effective Cron MCP client presents the certificate, the endpoint rejects
missing or wrong peers, and a valid peer can call only the parameterless
tick. No plugin endpoint or production certificate is provisioned by this
finding.

The isolated 2026.12.6 transport probe confirmed this option with disposable
certificates and server verification enabled. The endpoint refused a client
without a certificate and returned HTTP 403 to a different certificate signed
by the same test CA. Core Cron, configured with the dedicated certificate and
an exact tool cap, called the parameterless fixture tick once and reported
success with delivery not requested. This verifies transport capability, not
assignment authority or production endpoint registration.

The actual repository HTTP handler, peer verifier, MCP handler, and silent
Cron script subsequently passed the isolated 2026.12.6 transport probe.
The listener refused a missing certificate, returned 403 for a different
CA-valid certificate, and admitted exactly one tick from Core Cron with
delivery not requested. This fixture supplied an empty due set; it did
not register the listener in the Outlook runtime or load real grants.

The repository MCP service, mTLS listener, due store and assignment ledger
were exercised together with the same saved Core job. Two manual executions
were successful with delivery not requested. Before synthetic revocation,
both fixture folders were queried once; after revocation, only the remaining
authorized folder was queried. The fixture used in-memory assignment state
and replaced Graph and host assignment admission, so it does not qualify
production registration or recovery of assignment grants after restart.

The built Outlook plugin's opt-in runtime was loaded directly in the isolated
2026.12.6 Gateway, without the separate HTTPS fixture process. Its configured
mTLS port accepted the existing Core job's manual script invocation; the
run finished successfully with delivery not requested. The private assignment
database was initialized and contained zero due rows. This verifies plugin
registration and the empty live runtime path, not admission, Graph access,
private result delivery, or assignment-level recovery after restart.

### Private result destination versus the silent Cron trigger

In the installed 2026.12.6 SDK, `PluginServiceSessionWorkContextV1` supplies
the exact session incarnation, an abort signal and a currentness assertion.
It does not supply a private audience verdict or a publication method.
The tool context's `delivery.send` is tied to the original live tool turn and
cannot be retained for use after that turn. The documented
`sendToResolvedSession` helper reports admission to start work in the
destination, not a confirmed delivery of the assignment result. None is a
drop-in durable private delivery adapter.

Keep the Cron job silent. Verify the review destination independently and
leave result publication disabled until a documented host path establishes
the private audience and an acknowledgment for the exact result. Internal
SQLite result storage is not delivery.

For activation review, do not infer a private audience from a direct-chat
classification, a session key, an owner bit, or the memory partition. The
installed tool context supplies ambient delivery routing and a separate
memory audience; neither is an audience verdict for publishing a new
assignment result. Session visibility is mutable independently of the session
key and can include sharing. That proposed session-based review lacked a
documented private-audience reader. It is not the direct Telegram route
used by the current candidate.

The installed 2026.12.6 declarations also distinguish two nearby candidates:
`readSessionFacts` and `withSessionFacts` expose session identity and
lifecycle but no positive private-audience field on the selected row;
`appendAgentMessage` requires an authenticated RPC caller and accepts a
session key, not an expected session incarnation or private audience.
Its message ID is a transcript-write receipt, not a notification receipt.
Do not use these as a background private-delivery substitute or advertise
an activated assignment based on their availability alone.

### Direct channel delivery as a separate candidate

The [runtime channel reference](https://docs.openclaw.ai/plugins/sdk-runtime/channel)
documents loading an outbound adapter through `api.runtime.channel.outbound`.
The [outbound API](https://docs.openclaw.ai/plugins/sdk-channel-outbound#direct-message-targets)
documents `messaging.resolveDirectTarget`: it maps an already known inbound
channel sender ID and channel account to a DM target using configuration.
The 2026.12.6 SDK also declares outbound result message IDs and a live
cancellation signal for the adapter. This is a candidate for an explicitly
confirmed external DM, independent of Cron. It is not a way to publish to
the original Control UI conversation.

A resolved DM target is routing, not consent or a delivery receipt. Neither
the routing helper nor a successful send establishes that an assignment may
disclose mail there. Before qualifying a channel, establish a documented
binding from the authenticated requester to the channel sender and account,
make that exact DM a separately reviewed destination, and verify that the
selected adapter honors revocation before physical sends after asynchronous
preparation. Inspect the provider receipt for the exact target; a missing
or ambiguous receipt must remain unconfirmed, with no blind retry. The SDK's
internal adapter handoff hook is not a public extension point for this
permission check. No real destination was selected and no send was performed.

Core's [inbox notifications](https://docs.openclaw.ai/web/notifications#receive-notifications-in-chat-apps)
already support per-profile, per-bot Telegram DMs to verified linked channel
accounts. Those docs describe native event types and user settings, not a
public plugin API for creating an arbitrary inbox notification. The installed
plugin SDK documentation and export declarations did not identify one for this
use case. Do not impersonate a built-in completion or approval event to obtain
delivery. The native notification feature shows that the Gateway can own this
identity mapping; it does not give the Outlook plugin that mapping or a
publication grant.

The [tool requester context](https://docs.openclaw.ai/plugins/tool-plugins)
describes the verified requester profile as attribution, with transport sender
separate. The [linked-channel native command contract](https://docs.openclaw.ai/plugins/sdk-runtime/background-work#command-scoped-native-children)
rechecks role and identity link for its own retained child work. Neither
documents delegating that recheck to an Outlook background sender. Keep
the notification and activation paths closed unless a supported equivalent
can be verified with a synthetic recipient, including unlink/revocation.

The documented [Gateway session resource authorization](https://docs.openclaw.ai/plugins/sdk-runtime/gateway-and-nodes#session-resource-methods)
is a candidate for an interactive, owner-scoped result view. Its
`sessionAccessAuthority` applies to an authenticated resource request;
`retain()` keeps a live original-person access borrow, while `retainSession()`
checks the exact session without granting person-level operations. This is
not a restart-recoverable private publication grant, and loading such a view
would not satisfy the issue's separate proactive delivery criterion. Do not
substitute a pull-only view for that criterion silently.
