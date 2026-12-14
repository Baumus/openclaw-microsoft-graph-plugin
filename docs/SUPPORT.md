# Support and limitations

## Support scope

This is a community-maintained plugin. Support is best-effort through the repository's GitHub issue tracker. Use [SECURITY.md](../SECURITY.md) for vulnerabilities and never attach credentials or private Microsoft data.

OpenClaw host and plugin API minimum: `2026.10.5`. OpenClaw plugin APIs are experimental; future host versions may require changes.

## Intentional limitations

- Microsoft Graph v1.0 only; beta-only fields and endpoints are excluded.
- Delegated user permissions only; no application permissions or service-principal daemon flow.
- One signed-in account per policy/credential pair. [Named connections](ACCOUNT_ACCESS.md) do not share grants. Agent access defaults to denied; warning and critical prompts default on but are separately configurable per account and service.
- No Teams or general SharePoint search. Eligible OneDrive shortcuts can expose verified linked folders. Partial OneDrive or To Do results do not prove absence.
- Fixed `/me` workload routes; no shared-mailbox impersonation.
- Contact postal addresses and fax numbers are supported with explicit replacement/clear semantics; see [contact address and fax fields](CONTACT_ADDRESS_FAX.md). Fax is stored in fixed native Outlook MAPI properties, not voice-phone fields. A failed post-write readback preserves the mutation receipt; read the exact contact before any retry.
- Contacts tools cover only the signed-in user's default `/me/contacts` collection, not contact folders, shared contacts, or the organization directory. Client-side contact search scans at most 500 records and can report incomplete results.
- Existing credential-vault records are not automatically re-consented for new Contacts scopes. After saving and applying policy, use **Renew Microsoft permissions** in the Control UI. It reuses the existing app/tenant; no terminal commands or new app registration are required. Initial sign-in still refuses to overwrite a nonempty vault.
- No arbitrary Graph URL or raw payload tool.
- No sharing/permissions management, subscriptions, general delta feeds (manual Outlook folder tracking is separate), retention, legal hold, permanent deletion, OneDrive conversion, or unrelated Graph workloads.
- OneDrive content writes require OpenClaw private inbound media. Inline bytes and host-local paths are rejected.
- Calendar multiwrite is capped at 100 operations, non-atomic, and imposes no rollback.
- Search completeness can be limited by Microsoft Graph provider limits and bounded local scan budgets.
- Process-local continuation handles and warning allow-always trust are lost on process restart; warning trust also resets on plugin reload.
- The credential vault requires a local filesystem whose ownership, private permissions, regular-file identity, locking, rename, and durability behavior can be verified by `@openclaw/fs-safe`; unsupported or ambiguous filesystems fail closed.
- Vault encryption does not protect against an OS account or process that can both resolve the key and read or replace plugin state/code. Back up vault files and SecretRef keys independently.
- Vault generation is not externally anchored. Replaying an older valid encrypted backup with its matching key cannot be detected cryptographically; protect backup history and compare sanitized bindings before restore.
- A lost response or abort after OAuth refresh dispatch has an unknowable provider outcome. New authenticated OAuth-only uncertainty permits one recovery after a 60-second cooldown on a later authorized operation, with a durable attempt budget. Legacy markers, exhausted attempts, crashes and uncertain local publication still require reviewed operator recovery.
- Abrupt process or host loss leaves the durable in-flight marker fail-closed; no local mechanism can prove what the provider committed in that window. Recovery never replays Graph data operations.
- The optional OneDrive `AGENTS.md` extension is disabled unless a policy root explicitly opts into `agents_instructions: trusted`. It uses the OpenClaw instruction-file format for remote, policy-pinned content and does not read or expose the host agent's local workspace instructions.
- The package does not configure Microsoft Entra, consent permissions, GNU `pass`, SecretRef providers, OpenClaw tool policy, backups, or production monitoring.

## Size and timeout boundaries

- OneDrive individual-file ceiling: 250 GB, subject to Microsoft account and service limits.
- OneDrive simple upload: through 250 MB; larger writes use sequential upload sessions.
- Outlook mail/calendar file attachments: at most 150 MB.
- Microsoft To Do attachments: at most 25 MB.
- Model-facing text and To Do attachment output: 256 KiB by default, 1 MiB maximum.
- All provider requests and whole operations have configurable bounded timeouts.

Large transfers remain subject to host storage, network, Microsoft throttling, provider behavior, and OpenClaw private-media lifecycle.

## Not promised

The project does not claim official Microsoft or OpenClaw support, enterprise readiness, regulatory compliance, security certification, uninterrupted operation, or fitness for a particular tenant policy. Operators must perform their own review, testing, backup, incident-response, and access-governance work.


## Guided renewal troubleshooting

- In German Entra: **Entra ID → App-Registrierungen → existing app → Übersicht**. **Anwendungs-ID (Client-ID)** identifies the app; **Verzeichnis-ID (Mandant)** identifies the tenant. **Objekt-ID** is neither. Switch to the correct directory first. Renewal does not need these values to be copied.
- Initial setup needs an approved public client and delegated permissions. Required administrator consent and conditional-access rules are not bypassed by sign-in.
- `credential_vault_conflict_identity`: explicit app/tenant differs from the vault. Use the UI renewal action; do not register another app.
- `credential_vault_conflict_exists`: initial connection found a vault. Refresh status and choose renewal instead.
- `credential_vault_conflict_changed`: vault generation/binding changed while consent was pending (for example a normal refresh rotated a token). The current credential is retained. Refresh status, then start a fresh reviewed renewal. Do not automatically replay the old result.
- `credential_vault_conflict_policy_changed`: applied scopes changed during consent. Review the active rules before restarting.
- `credential_refresh_retry_later`: an eligible OAuth-only failure is cooling down; no Graph request was sent. A fresh authorized operation after at least 60 seconds may make its single recovery attempt. Do not automatically replay data writes.
- `credential_refresh_temporarily_unavailable`: Microsoft definitively rejected the token request with a transient error; no Graph request was sent. Wait before a fresh authorized operation.
- `credential_vault_conflict_quarantined`: authenticated in-flight/uncertain refresh state blocks renewal. An administrator must review recovery; this UI does not clear the marker or delete credentials.
- Generic `credential_vault_conflict` remains a safe fallback for an unexpected pre-publication race. No raw provider response, token, credential, or vault content is included in these errors.

Terminology/protocol checked against primary Microsoft documentation on 2026-10-21:
[Register an app (German)](https://learn.microsoft.com/de-de/entra/identity-platform/quickstart-register-app),
[Device authorization grant (German)](https://learn.microsoft.com/de-de/entra/identity-platform/v2-oauth2-device-code).

### Comparing OneDrive list and create targets

For a bounded local incident diagnosis, set `OPENCLAW_GRAPH_TRACE_FOLDER_SHA256`
in the connector host process to the hex SHA-256 of the UTF-8 compact JSON
array `[accountIdOrNull, rootLabel, normalizedRelativeParent]`. For a create,
use the parent path, not the filename. A matching list and create emit
`microsoft_graph_onedrive_target_trace` events for the first 30 minutes after
module load, up to 20 Graph requests per invocation. Remove the environment
setting after diagnosis.

Match events by correlation and compare the `list_children` and
`create_request` phases. Build hashes describe the executing module's file;
generation identifies its module load, not a process ID. The drive and parent
fingerprints are keyed per process and cannot be compared across processes.
A null parent means the request was not addressed by concrete parent ID;
do not infer parent equality from it. Share only equality/difference and
status, not the trace records. No URL, filename, token, body or raw provider
error is logged. This diagnostic never changes the request or retries it.

## Operational notes

### Temporary Graph media

With gateway state resolution available, Graph downloads (OneDrive, Outlook and To Do) are temporary. Save anything you want to keep separately. After 24 hours the plugin checks for expired downloads at registration and hourly alongside workspace staging recovery, without an agent or cron. The host can independently expire inbound media earlier. Pending approval admission pins last 15 minutes; executing tools hold their own references. Document preparation reads inputs into memory; completed document outputs are **not** expired by this mechanism.

A private `baumus-msgraph-transfers-v1` journal under gateway state records SDK media IDs, local file identity, process identity and creation time, not file contents or account credentials. Failed document batches are rolled back; recorded writes from demonstrably dead processes are recovered. Cleanup skips untracked files (including legacy downloads), replacements, unsafe links, originals and sandbox results. Failed removals are retried. Never remove this journal to free media space: losing a receipt leaves its file under host retention. The same applies if a process dies between SDK publication and receipt persistence. Active references are shared across imports in one gateway process, not across separate gateways sharing state.

### Automatic failure diagnostics (3.24)

Relevant Microsoft Graph failures automatically include `serviceHealth` evidence in the existing tool result; no extra agent call or tool is required. Local policy/approval denials and successful requests never trigger a privileged status probe. OAuth/token-endpoint failures are not evidence that mail, calendar, contacts, tasks or files are down.

The optional check uses [Graph v1.0 service issues](https://learn.microsoft.com/en-us/graph/api/serviceannouncement-list-issues?view=graph-rest-1.0), requiring **ServiceHealth.Read.All** with administrator consent in an organizational tenant. This plugin currently uses delegated refresh-token credentials, not application credentials. Personal accounts and ambiguous `common` tenants are unsupported. Default Control UI sign-in does not add this permission. An operator must separately review/consent and provision an organizational vault credential explicitly containing the scope; this release never changes live consent, credentials or configuration. Data-operation tokens continue requesting only their existing service scope, including the read-only scope ceiling.

Without that existing grant the result reports `not_authorized`; credential/status failures report `unavailable`, unsupported account/service combinations report `unsupported`. These are not successful health checks and do not replace the original error. Checks add at most 1500 ms to the caller, use at most three bounded pages without retries, share concurrent checks, and cache sanitized results for 30 seconds using isolated vault-generation/service identities. Caller cancellation takes precedence without cancelling another caller's diagnostic. A rotating credential refresh is independent of diagnostic deadlines/cancellation: once started it may finish in the background under the normal 10-second token-request timeout, retaining its singleflight/capacity slot until settlement and durably saving any replacement refresh token. Expired diagnostics skip the status request after refresh. Genuine transport or publication uncertainty still follows the vault's existing fail-closed quarantine rules; a diagnostic timeout alone does not cancel the refresh.

Only fresh, unresolved Microsoft incidents with exact service/feature matches are returned as IDs, status and timestamps. Unknown feature names remain unmatched. An incomplete listing or no matching incident never means healthy; repeated 503s never imply a global outage. Provider titles, posts, impact descriptions, raw error bodies, URLs and account data are not agent-facing diagnostic content. Existing `error`/`code`, `nextAction`, `retrySafety` and `mutationApplied` remain authoritative. Uncertain writes must be read back before retrying and are never automatically replayed.

### Historical notices

**Earlier ClawHub validation notice:** Older validation runs flagged `contracts.tools` as an unsupported manifest contract (`manifest-unknown-contracts`). OpenClaw requires this field to discover the plugin's agent tools. The [upstream Inspector fix](https://github.com/openclaw/plugin-inspector/commit/d0cfd5ef980e6fc9c10a2252760249a79baa8e3c) has merged, and local validation at that time reported no findings. Check the hosted result for each published version separately.

**OpenClaw SDK migration:** Version 3.16.0 uses the awaited `getSessionEntryAsync` reader for session-bound approval checks, eliminating the `getSessionEntry` deprecation warning. This API requires OpenClaw 2026.10.5 or newer. Earlier plugin releases remain available for older hosts; this change does not itself alter Microsoft permissions or stored credentials.
