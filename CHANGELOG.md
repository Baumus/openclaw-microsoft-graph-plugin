# Changelog

## 3.54.0-rc.7.54

- Distinguish discoveries from replay and show the age of the last nonempty linked page when it is the latest accepted page, using host-only diagnostic bands (#450). This does not establish net growth or completion. Private M2 acceptance remains pending.

## 3.54.0-rc.7.53

- Resume staged OneDrive delta pages after throttling and distinguish linked paging from pending root reconciliation or reader changes in host-only diagnostics (#450). Private M2 acceptance remains pending.

## 3.54.0-rc.7.52

- Distinguish OneDrive catalog resets and discarded linked continuations with rate-limited diagnostic labels (#450). Search behavior is unchanged; private M2 acceptance remains pending.

## 3.54.0-rc.7.51

- Keep interactive OneDrive discovery independent of background sync. Recheck access and folder instructions before returning results, including after restart (#449, #451).
- Improve recovery after interrupted sync and retire obsolete catalog entries when access changes (#450, #452). Private M2 acceptance is pending.

## 3.54.0-rc.7.50

- Keep verified OneDrive search results when a separate route is denied or incomplete. Only verified paths participate in ranking and output (#555, #530). Private search acceptance remains outstanding.

## 3.54.0-rc.7.49

- Distinguish queued and paging OneDrive feeds in the existing host-only diagnostic for unconfirmed links (#553). Search results and permissions are unchanged. Private search acceptance remains outstanding (#530).

## 3.54.0-rc.7.48

- Attribute linked child snapshots to the catalog without implying complete coverage (#549).
- Keep a linked probe denial without a provider delay local to its target so other folders can progress (#550). Private search acceptance remains outstanding (#530).

## 3.54.0-rc.7.47

- Update development dependencies for security advisories. Dependencies bundled inside npm 12.2.3 remain subject to upstream fixes; plugin runtime dependencies are unchanged.
- Distinguish unresolved root and linked feeds in existing host-only OneDrive search diagnostics (#547, #530). This diagnostic candidate does not change hit eligibility or establish search coverage. Private acceptance remains outstanding.

## 3.54.0-rc.7.46

- Recheck pending direct OneDrive links before returning live-verified filename hits (#529). Recovery is bounded to eight pending links and coverage remains partial. A miss does not establish absence.
- Add an offline installed-package search check across restart and resync (#530). Private operator acceptance is still required.
- Centralize draft attachment reconciliation and MIME export key validation without changing permissions (#521, #522).

## 3.54.0-rc.7.45

- Distinguish reasons for inconclusive OneDrive catalog projection using bounded diagnostic labels (#511). This diagnostic candidate does not establish live search coverage or fix missing hits (#528).
- Include linked inventory recovery, shortcut paging, idle wait bounds and miss proof rechecks since the last published candidate (#499, #500, #506, #507).

## 3.54.0-rc.7.37

- Identify the delegated default OneDrive by ID and drive type when Microsoft omits client_info. Personal and business drives no longer need a user owner field for catalog access.

## 3.54.0-rc.7.36

- Revalidate warm linked filename matches without rediscovering mounts and keep the same catalog scope across fast ranked pages.

## 3.54.0-rc.7.35

- Rank linked filename fragments in fast connection searches and verify matching files across aliases before disclosure.
- Check one bounded batch of missing sibling instruction chains before reporting a dated exact miss. Unknown or unacknowledged scope remains inconclusive.

## 3.54.0-rc.7.34

- Persist connection inventory in encrypted blocks and retain dormant checkpoints across restarts.
- Bound combined staged and retained inventory and avoid collecting all projected files before checking aliases. Incomplete traversal cannot certify absence.

## 3.54.0-rc.7.33

- Check an exact child by live metadata before catalog lookup for reliable scoped filename searches.
- Route fast default-drive filename queries through the authorized connection reader for scoped linked hits and dated exact misses.

## 3.54.0-rc.7.32

- Isolate connection maintenance failure delays so another authorized account can continue syncing.

## 3.54.0-rc.7.31

- Restore credential status for mail delta and attachment policies and offer an account status retry when unavailable.

## 3.54.0-rc.7.30

- Keep unrelated verified OneDrive matches when a route is rejected, retain revalidated candidates through checkpoint-only refreshes and explain inconclusive fast searches.

## 3.54.0-rc.7.29

- Reuse bounded OneDrive maintenance responses without extending freshness. Recheck scoped folder instructions before reporting a dated miss.

## 3.54.0-rc.7.28

- Require a reachable directory for dated catalog misses and respect search depth. Try verified exact names before default ranked pagination.

## 3.54.0-rc.7.27

- Use the available shared OneDrive catalog for fast scoped filename searches. Check equivalent routes before returning only in-scope paths and preserve existing ranked lookup when the shared reader is unavailable.

## 3.54.0-rc.7.26

- Distinguish a failed OneDrive identity request from an invalid drive ID or missing or invalid owner ID without logging provider details.

## 3.54.0-rc.7.25

- Bind the OneDrive connection catalog to drive and owner when Microsoft omits client_info. The delegated drive lookup may provision a licensed drive on first access. Recheck authority before and after the lookup.

## 3.54.0-rc.7.24

- Distinguish missing, malformed and insufficient OAuth catalog proofs in rate-limited service warnings without logging provider values or changing access checks.

## 3.54.0-rc.7.23

- Recognize opaque Microsoft account identifiers and equivalent Graph scope names when binding OneDrive catalogs, without changing access grants (#446, #479).

## 3.54.0-rc.7.22

- Start OneDrive catalog sync automatically for connections with an effective reader and stop it when the last reader loses access. Legacy connectionCatalog flags no longer control sync (#446, #477).

## 3.54.0-rc.7.21

- Report bounded OneDrive catalog startup stages and allow dated exact-name misses after confirmed root instructions and complete linked checks. Unresolved nested rules still block a dated miss (#446).

## 3.54.0-rc.7.20

- Honor explicit OneDrive catalog opt-in for the default connection in maintenance and search without changing credential selection or named-account isolation (#446).

## 3.54.0-rc.7.19

- Add an opt-in connection catalog for OneDrive filename searches across dynamically discovered shortcuts. Recheck reader access and verify hits live. Keep folder-only snapshots partial; a dated catalog miss is not proof of live absence (#446).
- Bind stored generations to authenticated connection identities and retire obsolete payloads across restarts. Privileged host operators remain trusted (#468).

## 3.54.0-rc.7.18

- Report inconclusive catalog searches as catalog evidence, not live enumeration (#446).

## 3.54.0-rc.7.17

- Date deterministic OneDrive filename misses only for synchronized scopes with complete checkpoints. Keep uncertain linked coverage partial and verify hits live (#446).

## 3.54.0-rc.7.16

- Clarify when to stop after verified OneDrive matches and how to interpret incomplete shortcut coverage (#443, #444).

## 3.54.0-rc.7.15

- Recover global OneDrive filename discovery across a concurrent linked refresh and distinguish scoped absence from incomplete coverage (#439, #440).

## 3.54.0-rc.7.14

- Separate fixed-time chat consent from guarded calendar booking, explain rechecks and reconcile single-event retries (#437).

## 3.54.0-rc.7.13

- Recover listed SharePoint files after a shortcut file lookup returns 404 and support DOCX digests through verified shortcuts (#433).

- Start queued trusted-root catalog work on the first authorized ranked lookup. Clarify OneDrive continuation and exhaustive literal lookup; verify cold and warm linked-folder results against independent enumeration (#429, #430). No change to grants or catalog completeness flags.

## 3.54.0-rc.7.12

- Resume reliable ranked OneDrive searches across unfinished linked folder previews, including folder-only pages, without repeating verified matches (#424, #425, #426).

## 3.54.0-rc.7.11

- Add scoped OneDrive coverage diagnostics and fast, reliable and exhaustive filename search, with bounded recovery and catalog repair during rebuilds (#413, #412).
- Report Outlook attachment sync previews as read-only (#402).

## 3.54.0-rc.7.10

- Keep Outlook draft attachment approval descriptions within the native 512-character limit (#400).

## 3.54.0-rc.7.9

- Fix HTTP 400 during Outlook draft attachment removal and replacement preflight by qualifying derived attachment metadata (#398).

## 3.54.0-rc.7.8

- Use fresh, independently authorized direct OneDrive results when a recursive preview expires. Never reuse expired rows.
- Guard Outlook draft attachment removal, replacement and reconciliation (#390).

## 3.54.0-rc.7.7

- Include regular drive-root files in direct searches and partial recursive previews while preserving live verification and instruction checks.

## 3.54.0-rc.7.6

- Preserve earlier local files across partial maintenance rounds only within the original freshness window. Continue live verification and partial coverage.

## 3.54.0-rc.7.5

- Wait briefly for active catalog maintenance before attempting an interactive search. Retain the existing lock, request cancellation and live verification.

## 3.54.0-rc.7.4

- Retain earlier linked file matches across partial search refreshes within the same fresh traversal. Preserve live verification and partial coverage.

## 3.54.0-rc.7.3

- Check new linked subfolders before recursive listing and rank prepared folder links alongside local results. Keep partial coverage and existing access checks.

## 3.54.0-rc.7.2

- Search live-verified dynamic folder links on named trusted drives in a separate, partial children catalog. Keep existing grants and instruction identities unchanged.

## 3.54.0-rc.7.1

- Index local children for named trusted drive roots without explicit shortcut bindings. Report excluded shortcut coverage and distinguish rejected scope checks from queued work.

## 3.54.0-rc.7

- Improve OneDrive selector handling, catalog diagnostics, bounded search recovery and trusted instruction retries.
- Export Outlook messages as private EML and verify approved create-only filing. Report workflow support separately from live readiness.
- Read Word sections, find typed Excel rows, compare two version-bound Office inputs and identify guarded edit previews. No new grants.

## 3.54.0-rc.6

- Guide agents through native document execution, report missed collection separately and close idle authenticated runners before their transport timeout.

## 3.54.0-rc.5

- Enable autonomous document processing for already listed agents by default, including expert jobs. Set documentRuntime.autonomousByAgent per agent to opt out. Direct user handles stay separate. No write approval changes.

## 3.54.0-rc.4

- Bind private document reads to verified OneDrive paths, including authorized linked folders. Reject route or version changes without expanding write access.

## 3.54.0-rc.3

- Fix offline document preparation after OneDrive downloads with automatically resolved folder bindings. Account, run, policy and content checks remain in force. No configuration change required.

## 3.54.0-rc.2

- Select a linked folder by path under one existing root. Confirm its verified target before saving; existing agent permissions still apply. Review other linked folders before replacing dynamic discovery with an explicit list.
- Preview a single ordinary folder move (including its contents) or up to four files. A folder preview does not inventory its descendants.
- To roll back, restore the previous policy and RC1 package together. Remote changes are not undone.

## 3.54.0-rc.1

- Verify folder creation and same-drive moves under direct roots and pinned shortcuts. Preview up to four selected files with onedrive_metadata_update. No new grants.
- Upgrade from v3.53.0: retain policy and credentials, verify bindings before filing. Roll back by restoring the verified v3.53.0 archive and restarting the host; reconcile outstanding moves separately. Downgrade does not undo remote changes.

## 3.53.0-rc.10

- OneDrive encrypted metadata: reuse verified identity across token rotation, fence revoked scopes and expire disabled storage after 168 hours without resetting opt-outs. No new permissions or remote deletion.
- Due-time maintenance, provider backoff and bounded SQLite page reuse. Five-minute freshness; partial coverage is not completeness.
- Upgrade the plugin only; keep protected state and preferences. For rollback stop the worker, reinstall the verified RC9 package without restoring old catalogs or keys, retain opt-out markers and recheck policy. RC9 treats timestamped disabled markers as invalid and fails closed. See CONTRIBUTING for qualification.

## 3.53.0-rc.9.4

- Show per-scope OneDrive catalog switches before opening details and preserve sync diagnostics. Includes RC9.3 checkpoint yielding. Roll back to RC9.3 with existing protected storage and preferences intact.

## 3.53.0-rc.9.2

- Identify OneDrive catalog maintenance failure stages without exposing provider data. Diagnostic prerelease; live qualification pending.

## 3.53.0-rc.9.1

- Separate stale and denied maintenance from unexpected failure. Offer bounded, live-verified partial ranking during slow recursive children scans without shortcut mounts. Preserve checkpoints, freshness and opt-outs. See README for rollback.

## 3.53.0-rc.9

- Default eligible OneDrive metadata catalogs on, preserve opt-outs, and synchronize in a bounded Gateway service without a search session. See README for migration and rollback.
- Expose background state in search setup and keep interactive result verification separate.

## 3.53.0-rc.8

- Distinguish missing search sessions, missing recursive catalogs and incomplete checkpoints. Document agent skill filters and direct folder recovery.

## 3.53.0-rc.7 (unreleased)

- Limit direct catalog searches to the requested folder without traversing unrelated children. Keep recursive searches separate.

## 3.53.0-rc.6 (unreleased)

- Expose scoped catalog opt-in for policy-only folders, report partial health and recover expired verified feeds.
- Return authorized logical paths, separate inventory and index coverage, and resume bounded empty pages.
- Add explicit auto search and scoped recent file candidates; verify original dates separately.

## 3.53.0-rc.5 (unreleased)

- Guide eligible trusted-folder searches without catalog ranking to a separate literal filename request. No automatic retries or new access.

## 3.53.0-rc.4

- Rank agent-supplied filename and folder variants without inference. Verify authorized results live and preserve partial coverage on scoped fallback.

## 3.53.0-rc.3

- Support opt-in catalogs for trusted policy-only recursive subfolders without implicit shortcut access. Keep per-directory instruction checks and clarify optional host defenses.

## 3.53.0-rc.2

- Isolate account catalogs, enforce folder instructions across aliases and continuations, and verify scoped filename results before returning them. See docs/SEARCH_QUALIFICATION.md for synthetic benchmarks and limits.

## 3.53.0-rc.1

- Search OneDrive by authorized location, follow eligible nested shortcuts and resume partial searches with the same criteria. Reuse verified paths for reads without widening access.
- Add an optional encrypted metadata catalog with exact path and filename matching, typo tolerance, folder context and bounded caller-supplied variants. Verify results live and keep discovery partial.

## 3.52.0

- Add fixed, offline Excel reads, edits and table append, Word literal replacement, and PDF page extraction and merge. Use version-bound downloads, separate native verification, preview by default and explicit new-copy approval. Explicit XLSX edits can replace the original after one-time approval, a final identity/version check and conditional PUT, with separate readback status. Concurrent changes between check and save remain possible. No automatic activation or extra permission.

## 3.51.1

- Avoid duplicate native delete prompts on repeated preflight of the same approved invocation. Execution still consumes the exact approval once.

## 3.51.0

- Find and rank Outlook meeting slots directly from authorized calendar views and guest schedules. Guard bookings with a fresh check and exact event readback.
- Check reviewed Outlook message versions before replying, forwarding, revising or sending. Tool guidance and receipts work without the bundled skill.
- Reconcile the Outlook skill alongside matching grants in supported Control UI configurations, preserving operator-owned skill settings.

## 3.50.0

- Guide Outlook replies, forwards, and scheduling in chat with the bundled workflow skill and setup examples.

## 3.49.0

- Inspect a known OneDrive file or folder with `onedrive_read` mode `metadata`, using existing read access without opening the item.

## 3.48.1

- Separate warning and critical approval checkboxes into full-width rows for each service. Long labels wrap beside the checkbox on narrow screens.

## 3.48.0

- Match OneDrive folder checkboxes to Calendar and show agent names in individual Documents chips. Search still accepts IDs.
- Group local tests, updates, technical overrides and deactivation. Remember the same-account preference separately from explicit operator confirmation.

## 3.47.0

- Check Documents prerequisites automatically. Set up securely, then choose agents.
- Show saved agents and activation separately from local image diagnostics. Review or cancel changes across all accounts and expand cleanup history as needed.

## 3.46.0

- Separate the Documents welcome screen, three-step setup wizard and workspace management. Keep technical settings collapsed and show agent changes and storage metrics directly.

## 3.45.0

- Guide administrators through Documents setup and workspace checks. Search agents and review selections before saving.
- Show tracked temporary file sizes, the last successful cleanup pass and cumulative bytes automatically removed.

## 3.44.0

- Automatically reclaim expired Graph downloads and failed document batches using private, identity-checked receipts. Successful document results and untracked media remain under host retention.

## 3.43.0

- Configure critical approvals separately for OneDrive, Calendar, Mail, Contacts and To Do. Each service still requires approval by default. Turning off prompts does not grant access or change document execution rules.
- Apply the normal OneDrive warning policy to first uploads through shortcuts and replacements through legacy shortcuts, including scoped Allow Always decisions. Keep target and content checks in place.

## 3.41.2

- Distinguish local document validation failure from an uncertain remote write. Leave edit verification to agents. Update the worker image: preserveFrom now binds VBA/signature checks, not a content or structure comparison.

## 3.41.1

- Fix document setup failing at `self_test` when a private build context leaves the Python entrypoint readable only by root. The image now sets and checks read access for the unprivileged worker. Retry build/update after upgrading; working images need no migration.
- Save the document runtime and agent tool changes separately so a plugins `$include` remains intact. Verify each step before reporting success.

## 3.41.0

- Add optional isolated Python document analysis, conversion and editing for authorized Graph downloads, including private reusable outputs and independent validation. No automatic upload or delivery.
- Add an administrator-only document setup panel with explicit rootless image provisioning, synthetic self-test, agent opt-in, packaged launcher for trusted hosts and an optional hardened launcher. No installation hooks or changes to existing execution approvals.

## 3.40.1

- Fix Control UI saves of warning-approval settings when an existing access grant refers to an agent not listed in the UI roster. The editor previously rejected the draft before sending a Gateway patch, even though no access grants changed. Saves still validate the policy on the Gateway, and edits to service access still receive the roster check.

## 3.40.0

- Refresh the native Microsoft Graph Control UI with responsive navigation, account context, and OneDrive settings in German and English. Adding all of OneDrive still opens a preview before any access is granted.
- Update the development-only CSS selector parser to 8.1.0.

## 3.39.5

- Add opt-in, folder-scoped diagnostics for comparing OneDrive list and create requests.


## 3.39.4

- Bind the first approved create through a legacy OneDrive shortcut to its verified destination. Remember that destination across restarts, recheck it before writes, and stop if it changes. Existing configured bindings and write permissions remain authoritative.

- Require a reviewed shortcut binding for uploads through legacy OneDrive aliases instead of falling back to the local path.
- Give OneDrive callers separate recovery guidance for Microsoft item locks without replaying writes.
## 3.39.3

- Keep OneDrive shortcut replacement prompts within the Gateway description limit without changing approval checks.

## 3.39.2

- Allow replacements through legacy OneDrive shortcuts with one-time approval bound to the resolved file, ETag and replacement content. Existing read and write grants are required. The dynamic route supports direct uploads up to 250 MiB.

## 3.39.1

- Resolve replacements on recursive OneDrive roots by file ID. Shortcuts without a reviewed binding remain readable but report an explicit binding-required denial on update; existing write approvals and ETag protection are unchanged.

## 3.39.0

- Include manual Outlook folder Delta in the existing mailbox read permission. Explicit Delta folder restrictions still apply; no monitoring or writes are enabled.

## 3.38.1

- Allow in-place Outlook draft updates with complete HTML containing remote images, so the caller can keep quoted history and signatures.

## 3.38.0

- Add opt-in manual, metadata-only Outlook folder delta reads, including a created filter for the #155 investigation. No watcher or fresh-delivery guarantee.
- Preserve exact named-connection approval binding across plugin imports and clarify OneDrive replacement guidance (#161).

## 3.37.0

- Review existing nested OneDrive folder shortcuts together in Control UI, then save their verified targets as part of one recursive folder grant. Changed targets still require review; runtime access checks are unchanged.

## 3.36.2

- Make in-place Outlook draft editing explicit in agent tool guidance and verify the exact target is an unsent draft before updating it.

## 3.36.1

- Verify plain-text calendar bodies that Exchange returns as equivalent HTML, without accepting actual content mismatches (#137).
- Distinguish unsafe or unverifiable credential-vault sentinel permissions from lock contention without relaxing file checks (#124).

## 3.36.0

- Add opt-in recursive OneDrive folder shortcut grants with pinned alias and target identities.
- Apply configured write and delete operations to verified original items, without changing existing grants.

## 3.35.3

- Guide agents through scoped OneDrive filename and full-text searches and partial results.
- Remove the opt-in experimental library index probe and its extra OAuth token request; regular OneDrive search is unchanged.

## 3.35.2

- Validate OAuth refresh prerequisites before writing a durable refresh marker, so an optional OneDrive index probe without its required scope does not block ordinary reads.

## 3.35.1

- Prevent the optional OneDrive library-index deadline from interrupting an in-flight OAuth refresh and blocking subsequent reads. Existing permissions and search containment are unchanged.

## 3.35.0

- Add an opt-in, account- and root-scoped Microsoft Search probe for OneDrive full-text search. Keep pinned hit verification and the existing search path for coverage. Disabled by default; live performance is not yet qualified.

## 3.34.0

- Let scoped OneDrive full-text search target a known exact filename without changing the Microsoft index query. Give agents an explicit next action for matches, continuation, throttling, and incomplete coverage.

## 3.33.6

- Report terminal partial coverage when scoped OneDrive search reaches a hard limit. Continue remaining parent-index pages when possible, and never label incomplete empty search results as a confirmed miss.

## 3.33.5

- Run up to two eligible subfolder index searches concurrently during folder-scoped recursive OneDrive full-text search. Keep result order and continuation behavior, and report opt-in timings separately for folder resolution, index requests, and hit verification.

## 3.33.4

- Interleave verified subfolder discovery with parent-index pagination in recursive OneDrive full-text searches. Preserve continuation when Graph throttles a search and add opt-in timing and request counts by phase without logging queries, paths, or file metadata.

## 3.33.3

- Advance empty folder-scoped index pages within one bounded search call and reuse verified folder metadata within that call. Recursive full-text searches can continue into verified subfolders even when the parent index already returned results.

## 3.33.2

- Continue recursive OneDrive full-text searches into verified subfolders when the selected folder’s index returns no match. Preserve the existing read boundary and report incomplete coverage when the fallback budget is exhausted.

## 3.33.1

- Fix verification of nested OneDrive index hits under linked library roots. Folder-scoped search includes descendants unless `directOnly: true` is set.

## 3.33.0

- Add opt-in folder-scoped OneDrive search with file-extension and modification-time filters, verified root-relative result paths, and explicit coverage. Keep the existing read grant and distinguish Microsoft index matches from filename matches.

## 3.32.4

- Alternate bounded OneDrive and linked SharePoint index work so linked results do not wait for the local index to finish. Add opt-in, count-only search diagnostics without logging queries, paths, or provider identifiers.

## 3.32.3

- Include the OneDrive indexed shortcut-search fix from 3.32.2 and integrate Dependabot updates for @openclaw/fs-safe, TypeBox, ClawHub, Vitest, and the OpenClaw development SDK.

## 3.32.2

- Fix OneDrive `full_text` routing on shortcut-enabled roots. Search the local index and verified folder shortcuts with the existing read grant, and report incomplete coverage when linked targets or hits cannot be verified.

## 3.32.1

- Add opt-in OneDrive shortcut diagnostics (`NODE_DEBUG=openclaw-onedrive-shortcuts`) for request stages, HTTP status codes, and root listing counts. Diagnostics omit provider data and do not change access rules.

## 3.32.0

- Follow OneDrive shortcuts under the granted My files root for listing, filename discovery, reading and downloading, without a separate SharePoint root.
- Add explicit OneDrive indexed full-text search within the pinned OneDrive root. Results do not assert a verified body match; full-text search does not extend into linked SharePoint folders.

## 3.31.0

- Add an opt-in sandbox copy for OneDrive and Outlook downloads while preserving the default private download.
- Prepare sandbox uploads as session-bound, single-use snapshots for existing OneDrive, Outlook and To Do upload operations; retain their authorization and approval rules.
- Transfer bytes in bounded blocks without an additional sandbox file-size ceiling. The current sandbox helper needs Python 3 and a writable transfer directory.


## 3.30.0

- Explicitly select the OneDrive root (My files) with a whole-drive scope warning; adding it does not grant any agent access until reviewed and saved.

## 3.29.2

- Let already connected named accounts authorize read-only OneDrive folder discovery before granting their first folder. Check the saved credential before requesting a token for folder verification.

## 3.29.1

- Document a read-only Outlook agenda workflow and add links to GitHub Sponsors. No runtime or permission changes.

## 3.29.0

- Add a bounded, read-only aggregate of open Microsoft To Do tasks across lists, with explicit coverage and output limits.
- Make tool validation errors easier to act on.

- **Microsoft To Do compatibility change:** `list_tasks` and `search_tasks` return summaries (ID, title, status, importance, and due date when available), not full task records. Update integrations that read notes, categories, or other task details from these results to call `get_task` with the list and task IDs. Follow continuations for lists and narrow searches that report partial results.

## 3.28.6

- Recover a quarantined Microsoft connection through fresh device sign-in, and link missing delegated permissions to Microsoft Entra guidance.

## 3.28.5

- Guide Microsoft sign-in with linked Entra setup steps, connection-specific delegated permissions, and actionable AADSTS7000218 recovery.

## 3.28.4

- Show validated numeric Microsoft error codes for rejected device-code token requests in Control UI diagnostics without exposing provider text or credentials.

## 3.28.3

- Distinguish Microsoft device sign-in transport, response, rejection, token-field and Vault failures without exposing credentials or raw responses.
- Reduce filesystem work in staging regression tests and give the cold approval-entry import a dedicated time budget.

## 3.28.2

- Streamline OneDrive agent access with a compact folder list and a pencil shortcut from the AGENTS.md status to the matching folder settings.

## 3.28.1

- Separate OneDrive folder management from per-agent access and link each folder directly to its shared AGENTS.md setting.

## 3.28.0

- Remove named connections from OpenClaw without touching the Microsoft account or other connections. Retire the old connection ID so its retained encrypted sign-in state cannot be reused.

## 3.27.2

- Confirm named connection saves as soon as the saved configuration is visible, without waiting for plugin activation.
- Show activation separately and let administrators retry the plugin reload without recreating the connection.

## 3.27.1

- Save named connections by display name and distinguish persisted configuration, active rules, and Microsoft sign-in.
- Set up OneDrive with read-only Microsoft consent before granting any agent access.

## 3.27.0

- Manage named Microsoft Graph connections in the Control UI, with account-scoped sign-in, grants, calendar and folder lookup, and activation status.
- Use the four-section integration layout; review changes from the edit flow and manage OneDrive within Agent Access.

## 3.26.0

- Support named Microsoft Graph connections with independent encrypted OAuth state and per-agent resource policies. Existing calls without an account ID continue to use the legacy connection.

## 3.25.8

- Match the approved Control UI layout with desktop sidebar, responsive mobile navigation, a dedicated account page, and a saved-access overview.

## 3.25.7

- Group OneDrive and Microsoft service access by agent, add a searchable agent picker, and preview Windows Explorer paths before adding folders. Use native Control UI theme tokens and preserve per-calendar access.

## 3.25.6

- Fix native Outlook file attachments by preserving original tool inputs and binding staged content privately, including repeated approval preflights. Approval, fingerprint, path and tamper checks remain enforced.

## 3.25.5

- Fix first-attempt workspace staging failures when concurrent cleanup removes a quota entry between directory enumeration and filesystem inspection. Skip only disappeared entries (ENOENT), without retrying provider writes or relaxing quota, path, integrity or approval checks.
- Add phase-specific, allowlisted staging failure diagnostics without file paths, contents, raw exceptions or caller identities. Existing public error codes stay unchanged.
- Regress-test concurrent file/directory removal, retained permission denial and private diagnostic redaction. No configuration or Microsoft permission changes.

## 3.25.4

- Accept bounded collection limits through 100 consistently in tool schemas, PreToolUse validation, and execution; document the range explicitly for agents.
- Regress-test folder listing with recursive true/false and invalid limits.

## 3.25.3 - 2026-11-16

- Fix workspace-source OneDrive uploads and updates when the host preflights the same call more than once. Reuse its exact bound staged artifact instead of creating a conflicting private copy.
- Retain exact caller, session, target-root, content-integrity and single-use checks. Prevent delayed preflight from resurrecting consumed approvals or cleaning execution-owned staging. Mixed snapshot protocol versions fail closed.
- Add bounded approval-binding diagnostics using process-local opaque correlation and fixed categories; do not log file contents, paths, raw caller identities or content fingerprints. No permission or configuration changes.

## 3.25.2 - 2026-11-16

- Fix OneDrive uploads and updates blocked by native Codex approval parameter integrity checks. Preserve original caller input while privately binding staged content to the single-use approval snapshot.
- Retain caller, session, root, fingerprint verification and staging cleanup protections; mixed snapshot protocol versions fail closed. No permission or configuration changes.

## 3.25.1 - 2026-11-15

- Fix mail attachment listing HTTP400 by selecting only base attachment properties; retain safe contentId metadata when returned by the provider.
- Add bounded, allowlisted HTTP400 provider codes without exposing private provider messages. Remove the temporary diagnostic interface.

## 3.25.0 - 2026-11-15

- Create native reply/reply-all drafts before inserting only the newly authored answer; preserve provider HTML, remote signature images and existing CID attachments without reconstructing the quote. Body fields are optional for untouched native drafts.
- Add `prepend_reply_draft` for existing drafts; expose mail attachment content IDs. Keep authored-content validation, policy and approval boundaries unchanged.
- Retain the created draft identity when insertion fails; never automatically recreate, send or delete it. Support retained histories up to 4 MiB without truncation.
- Migration: reply body fields now contain only the new answer, not an entire composed message. No after-write preservation comparison, edit-conflict locking or Outlook UI acceptance workflow is introduced.
- Add workspace-relative sourceWorkspacePath to Outlook mail add_attachment, mutually exclusive with attachmentMediaUri. Reuse private automatic staging with trusted caller/session isolation, safe regular-file reads and exact SHA-256 approval binding.
- Reverify attachment bytes before credentials or provider access. Workspace staging remains capped at 64 MiB; existing private-media attachments retain the 150 MB limit. No additional Microsoft scopes or manual staging are required.

## 3.24.0 - 2026-11-13

- Automatically enrich relevant Graph failures with bounded Service Health evidence when an organizational credential already carries ServiceHealth.Read.All; never request consent or widen data-operation scopes automatically.
- Preserve legacy errors and lifecycle write-safety contracts while adding failure categories, HTTP status, bounded retry timing and attempt metadata. Health incidents are conservatively matched, stripped of provider prose, cached briefly and never interpreted as proof of a global outage.

## 3.23.1 - 2026-11-12

- Fix trusted OneDrive workspace context across separate native module imports while preserving bounded agent/session isolation. Thanks to @JakubKolacek!
- Make device-code terminal-state tests resilient to asynchronous vault I/O and retain focused Linux/macOS compatibility coverage with lean CI.

## 3.23.0 - 2026-11-11

- Add a discreet per-agent OneDrive folder action menu with a named confirmation for removing only that explicit assignment. Other agents, root permission caps, parent-folder grants, permission toggles and the add-agent workflow remain unchanged; the last assignment leaves an empty deny-by-default root.
- Keep folder-wide removal separately labeled, explain that inherited parent access remains effective, and retain the existing review/save/apply flow. Native light-dismiss menus support keyboard, touch and responsive layouts; synthetic unit/browser regressions cover removal, cancel and empty-root authorization.

## 3.22.1 - 2026-11-10

- Fix Microsoft To Do default-list task creation through native Codex: preserve the original tool parameters while keeping the resolved list ID in the one-time, agent/session/call-bound execution snapshot.
- Keep exact target selection before approval, independent read/create grants, approval text, owner checks and replay/tamper rejection. No permission or host compatibility changes.

## 3.22.0

- Support every Microsoft Graph v1.0 contact property in bounded reads and every documented writable property in contact create/update, including birthday, private landlines, family/work details, notes, categories, phonetic names and individual email slots.
- Return provider-owned contact timestamps and change keys as read-only metadata. Preserve full-address replacement and fixed native fax handling.
- Normalize date-only birthdays to UTC and reject invalid calendar dates before approval or credentials. Omitted fields remain unchanged; collections replace as a whole.
- Clarify that contact photo and arbitrary extension relationships require separate APIs and are not accepted as contact fields.


All notable changes to this project are documented here.

## 3.21.0 - 2026-10-30

- Add business, home and other postal addresses plus Outlook-compatible business, home and primary fax numbers to contact reads, creates and updates, using only existing contact permissions. Require complete address replacements and explicit clearing; omitted fields stay unchanged.
- Verify saved fax values through exact-contact readback. Preserve an accepted-write receipt with a readback warning if verification fails; never replay the mutation automatically.

- Recover an explicitly OAuth-uncertain refresh once on a later authorized operation after a 60-second cooldown, with an authenticated, durable same-vault retry budget consumed before dispatch. No timer, background worker, Graph operation replay, permission change, or Microsoft sign-in is added.
- Treat definitive transient token-endpoint responses separately from real Microsoft reauthorization errors. Keep legacy/ambiguous markers, in-flight crashes, exhausted recovery, uncertain local publication, changed vault bindings and storage/integrity failures fail-closed; never fall back to an older secret.
- Preserve existing reviewed binding-bound recovery and guided reauthorization. Document upgrade/downgrade constraints for v3 refresh-state markers. No host-version floor increase.

## 3.20.1

- Report the exact bounded stage of failed original-message `.eml` transfers without exposing MIME bytes, upload URLs, tokens, or provider bodies. Distinguish failures before any attachment write from uncertain upload-session outcomes, so agents know when draft readback is required before retrying.
- Exercise an 11 MiB synthetic original MIME through the multi-chunk Outlook path, covering the size class of a mail with an 8.2 MiB video. The observed live provider response remains to be diagnosed after activation; this release does not claim to repair an unobserved provider-specific failure.

## 3.20.0

- Add `outlook_mail_write.add_message_attachment`: attach an existing own-mailbox message's unchanged Graph MIME as an `.eml` file to an existing draft, including reply-all drafts, without sending. One source per call up to Microsoft Graph’s 150 MB attachment maximum, with automatic direct/upload-session transport and an optional leaf `.eml` filename.
- Require independent Mail `read` and `update` policy grants, `Mail.ReadWrite`, native approval bound to both IDs, and explicit draft checks before reading and attaching. Keep MIME and provider-echoed bytes out of results and logs; preserve unknown-outcome handling without POST retries.


## 3.19.1 - 2026-10-27

- Make Microsoft Graph capability discovery part of every saved agent grant and existing deny-aware tool reconciliation. Include the folder-instruction helper only for trusted read-authorized roots; prune obsolete exact helper opt-ins without weakening restrictive allowlists.
- Require exact caller-discovered OneDrive root labels in tool descriptions and schemas. Capability responses identify only authorized folders by configured root path; never expose foreign roots, drive/item IDs, or credentials.
- Guide local access denials through caller capability discovery before policy review, without guessing labels, retrying unchanged, widening rights, or misdiagnosing Microsoft consent. Report trusted-instruction read prerequisites for write-only callers. No new Graph scope or host-version requirement.

## 3.19.0 - 2026-10-27

- Replace the ambiguous incomplete-access warning with the selected agent plus exact missing, surplus and explicitly denied tools for every affected agent. Distinguish an idle mismatch, saving tools, awaiting activation and completed repair.
- Automatically reconcile Microsoft Graph tool opt-ins when an administrator opens the Control UI or checks status, after the exact saved Microsoft policy is confirmed active. Synchronize all saved service/OneDrive grants; remove only obsolete exact Graph tool names, preserving unrelated tools, wildcard/group grants, global policy and explicit denies. No background daemon or provider request is added.
- Preserve restrictive Core allowlist semantics: never remove the final exact Graph tool from `tools.allow`, because Core interprets an empty allowlist as unrestricted. Explain the blocked repair and require an explicit agent-policy decision instead; empty additive `alsoAllow` remains safe.
- Claim each repair durably for the authenticated administrator before dispatching one native revision-checked, include-preserving config patch. Fresh pages recover uncertain tool stages without replay, concurrent saves fail closed, blocked agents do not prevent eligible peer repairs, and no duplicate reload or forced drain is introduced.

## 3.18.5 - 2026-10-27

- Fix native Outlook deletion and other write approvals racing execution when OpenClaw notifies the asynchronous approval callback without awaiting it. Execution now joins the exact call's pending approval binding before consuming its single-use snapshot.
- Preserve fail-closed target, caller, session-generation and decision checks. Abort, session-end, a newer decision or a 30-second binding deadline cancels pending work without resurrecting approval; superseded callbacks cannot discard the newer snapshot, and concurrent execution cannot reuse an approval. No policy, permission, confirmation or compatibility-floor changes.

## 3.18.4 - 2026-10-27

- Resume reviewed include-split saves after a fresh browser, UI module or plugin generation: an administrator-bound, 24-hour server intent retains only hashes and exact tool targets, never credentials or policy drafts.
- Continue paced activation checks beyond the initial drain timeout. Wait for the exact saved policy to become active before enabling the reviewed tools; do not force ongoing work to stop or issue duplicate reloads.
- Claim the tool step once with fresh config CAS and unchanged target-agent tool policy. Preserve denies and unrelated agents; reject stale, expired, different-owner and changed-source intents. Ambiguous tool dispatches are reconciled, never blindly replayed.
- Distinguish saved/waiting, pending tools and fully active access, with explicit cancellation/current-state review when a dispatch cannot be confirmed.

## 3.18.3

- Preserve `$include` ownership when saving service grants: save the exact policy, verify its active generation, then enable only the edited agents' required optional tools with a fresh revision. Ambiguous replies are reconciled without duplicate writes or forced reloads.
- Opt edited calendar, mail, contacts and To Do grants into their exact read/write tools while preserving explicit deny rules and unrelated agents.
- Classify include-ownership refusals as failed saves; retain drafts and distinguish tool preparation, policy persistence and runtime activation.

## 3.18.2 - 2026-10-27

- Reconcile ambiguous save responses until the bounded verification window expires instead of falsely reporting an external policy edit. A late committed target is recognized without repeating the write; genuine policy conflicts still preserve the draft and stop.
- Permit saves after unrelated configuration changes by verifying the Graph policy and authored source, then revision-checking the single patch against the fresh snapshot. Preserve unrelated settings and tool grants.
- Coalesce pending-save host notifications, avoid config/credential reads for unrelated active-session events, refresh credentials only on application transition, and load independent status checks concurrently.
- Plugin-only changes; no Core changes, provider calls, credential migration, permission expansion, compatibility-floor changes, or duplicate automatic reloads.

## 3.18.1 - 2026-10-27

- Atomically opt OneDrive-granted agents into the matching optional OneDrive tools when saving in the administrator Control UI. Select only operations permitted by both root and agent; preserve unrelated tool grants.
- Refuse conflicting explicit tool-deny or missing-agent configurations, and verify tool-policy persistence before reporting the rules as saved and active. Existing Microsoft credentials and Graph grants are unchanged.

## 3.18.0 - 2026-10-26

- Add an opt-in AGENTS.md working-instructions checkbox to each OneDrive folder card, preserving existing root-wide settings and unrelated agent grants. Disabling removes the optional setting; changes use the existing review/save/apply flow.
- Explain mutable-source trust, receipt acknowledgement (not guaranteed compliance), unchanged access/security boundaries, the root AGENTS.md prerequisite, and the one-hour cache in a keyboard/touch-accessible info popover. No provider calls, permission expansion, runtime activation, or compatibility-floor increase is introduced by the control.

## 3.17.1 - 2026-10-24

- Confirm Control UI policy persistence independently of a delayed `config.patch` response, with an early status read and no duplicate automatic plugin reload. Keep an exact-target manual retry for pending application.

## 3.17.0 - 2026-10-22

- Let OneDrive upload and update transfer any file type that the generic download can carry, including Word, PowerPoint, WebM, HTML, and custom binary formats. Validate MIME syntax and retain path, workspace-staging, per-agent policy, native approval, fingerprint, size, timeout, and transport integrity checks. Content-reading eligibility remains narrower.
- Investigated reported post-install reload failures: host logs show active-turn plugin leases exceeding the Core 60-second drain window, not a plugin crash. No speculative plugin reload workaround or Gateway restart behavior is added; use OpenClaw’s turn-yielding reload path and verify the applied generation.

## 3.16.3 - 2026-10-22

- Fix OneDrive private-media downloads to accept any file type within the existing folder and per-agent read grants, including Word, PowerPoint, custom binary, and HTML files. Retain MIME syntax validation and normalization, safe filenames, folder/size/stream bounds, cancellation, and byte/hash verification.
- Clarify that download is opaque byte transfer, not content parsing, rendering, or execution. Read/upload type restrictions, Outlook behavior, all 19 tools, permissions, compatibility floors, and the 3.16.2 Control UI startup fix are unchanged.

## 3.16.2 - 2026-10-21

- Bundle the unchanged scoped Microsoft Graph stylesheet into the native Control UI entry and install it synchronously before page registration, removing a separate stylesheet download from plugin startup. Release styles and registrations on failed activation or disposal, including overlapping activations.
- This plugin-only startup mitigation does not establish the cause of previously observed browser initialization timeouts. No Core, permissions, credentials, policy, tools, or compatibility-floor changes.

## 3.16.1 - 2026-10-21

- Guide existing-vault permission renewal entirely through the administrator Control UI, reusing authoritative app/tenant identifiers and retaining consent/binding/quarantine safeguards.
- Preserve open disclosures, in-progress text, focus and caret during background UI renders; clarify German Entra identifier labels and sanitized conflict recovery.
- Ignore stale sign-in responses after cancellation, a new session, authority loss or unmount; omit browser-stored tenant attribution from renewal failure diagnostics. No Microsoft permission, policy, vault format or compatibility-floor change.

## 3.16.0 - 2026-10-21

- Add policy-gated access to the signed-in user's default Outlook Contacts collection: bounded list/search/get and create/update/delete of selected contact fields. Existing policies remain valid and deny Contacts by default. Contact deletion uses call-bound critical approval; creation and updates use warning approval by default.
- Derive `Contacts.Read` and `Contacts.ReadWrite` from explicit Contacts grants. Show missing scopes in sanitized credential status and guide operators through terminal reauthorization. Validate the new grant before an atomic, binding-checked vault replacement; unsuccessful consent retains the prior credential.
- Replace deprecated synchronous OpenClaw session-entry reads with awaited `getSessionEntryAsync` for session-bound Microsoft Graph approvals. Preserve fail-closed checks before approval, on approval resolution, and at tool execution. Require OpenClaw 2026.10.5 or newer for the awaited runtime API; no Microsoft permissions or policy changes.
- Guide agents to use `reply_draft` when answering an identified email, use `reply_all_draft` only when all recipients are intended, and reserve `create_draft` for independent messages. Ask for clarification when the original email is missing or ambiguous instead of creating a standalone draft. No Graph behavior, permissions, or compatibility-floor changes.

## 3.15.0 - 2026-10-21

- Support PNG, JPEG, and GIF images positioned inside Outlook HTML drafts by matching a `cid:` image reference with `inlineContentId` on `outlook_mail_write` `add_attachment`. Both direct and upload-session attachments carry Graph `isInline` and `contentId`; ordinary attachments remain unchanged. Validate CID, MIME, and image signature before provider access. No additional Microsoft permissions or compatibility-floor changes.

## 3.14.1 - 2026-10-15

- Explain on the ClawHub package page why the v3.14.0 `getSessionEntry` deprecation warnings are not actionable on OpenClaw 2026.10.3, and link the upstream request for target-version-aware diagnostics. Documentation only; runtime behavior, permissions, and compatibility floors are unchanged.

## 3.14.0 - 2026-10-15

- Show each agent's effective calendar scope in the Control UI, including the legacy default-calendar-only fallback. Let administrators select available calendars per agent without altering operation rights; preserve unresolvable IDs, show explicit grant changes before save, and use a bounded admin-only calendar-name lookup.

## 3.13.1 - 2026-10-14

- Explain the temporary ClawHub `manifest-unknown-contracts` false positive for the required `contracts.tools` declaration, linking the merged Inspector fix. Plugin behavior, permissions, and tool contracts are unchanged.

## 3.13.0 - 2026-10-13

- Document a single `plugins.json` include containing all plugin settings and an inline Microsoft Graph policy, so OpenClaw can update plugin config without a nested-include write refusal.
- Add a fail-closed, one-time pre-upgrade migration helper with dry-run, a byte-exact private backup, preservation of other plugin entries and root comments, and no live installation or provider effect. OpenClaw cannot run this migration automatically from a newly installed plugin because its config write occurs first and npm install scripts are disabled.
- Show the top-level included config source in the Control UI while retaining policy-only, revision-checked saves.

## 3.12.1 - 2026-10-10

- Distinguish saving from activation, lock duplicate writes immediately, and reconcile persisted policies even when the save response times out or disconnects. Keep drafts and operation state in authenticated host memory across page remounts.
- Confirm activation against the running Microsoft Graph policy hash instead of unrelated Gateway configuration changes. Provide a targeted, drain-aware application retry without rewriting saved rules or interrupting admitted work.
- Preserve confirmed Microsoft account connection while policy activation is pending; add bounded polling, explicit uncertainty, conflict recovery, and regression coverage.

## 3.12.0 - 2026-10-09

- Extend the existing Microsoft To Do write tool with explicit actual-default-list task creation. Safe bounded discovery requires independent read/create authorization, resolves the owned non-shared default before native approval, and binds execution to that exact list. Known-ID writes are unchanged; no new tool or post-write readback is introduced.
- Include the macOS workspace-staging repair from #38: canonical state-root identity checks, Darwin owner identity, targeted regressions, and actual macOS CI coverage.

## 3.11.4 - 2026-10-07

- Restore the feature-focused ClawHub subtitle: “Bring Outlook mail and calendar, OneDrive files, and Microsoft To Do into OpenClaw with per-agent access you control.” Keep the display name and README attribution unchanged.

## 3.11.3 - 2026-10-07

- Present the plugin as “Connect Microsoft 365 to OpenClaw” with the attribution “Independent community plugin by Baumus” across ClawHub metadata, README, and Control UI. This is a display-name and copy change only; the package name, plugin ID, permissions, tools, and configuration keys remain unchanged.

## 3.11.2 - 2026-10-07

- Restore the manifest tool contract required by OpenClaw 2026.9.8. The v3.11.1 package installed but left all Microsoft Graph agent tools unavailable on that host; v3.11.2 restores registration without changing Graph permissions, tool behavior, or policy.

## 3.11.1 - 2026-10-07

- Remove the unsupported generated tool contract from the plugin manifest while keeping runtime tool registration and supported tool metadata intact. The build now strips that field so future packages remain ClawHub-valid.

## 3.11.0 - 2026-10-07

- Guide Microsoft account connection from saved, non-secret app identifiers or two clearly labeled fields, with a separate Entra administrator path. Identifiers are stored only in the current browser after a successful device-code start; sign-in and consent remain unverified until the existing flow completes.
- Show explicit Microsoft device-code steps, pending state, and a user-facing failure handoff with copyable, bounded diagnostics. Keep existing vault, policy, and credential protections unchanged.
- Add responsive styling, reviewed translations, and DOM tests for the fast path, missing identifiers, and failure path.

## 3.10.1 - 2026-10-06

- Accept Microsoft's exact `https://www.microsoft.com/link` verification page for personal-account device-code sign-in, while continuing to reject lookalike and altered destinations. Thanks to [@DevilBehindTheSofa](https://github.com/DevilBehindTheSofa) for the clear report and verified workaround in [#28](https://github.com/Baumus/openclaw-microsoft-graph-plugin/issues/28).
- Replace the removed `infra-runtime` SDK import with the existing direct `@openclaw/fs-safe` dependency for protected local-file access.

## 3.10.0 - 2026-10-06

- Show a read-only update badge beside the established-connection status when ClawHub reports a newer, security-clean stable plugin release. The administrator-scoped Gateway check sends no credentials or policy data, is bounded and cached, and never installs an update.

## 3.9.0 - 2026-10-05

- Upload or replace a workspace-created file in one OneDrive call with `sourceWorkspacePath`. The plugin confines and streams the file into private inbound media, hashes it before native approval, verifies the staged bytes again before Graph access, and retains the existing `sourceMediaUri` path for already-staged files.
- Make source selection, path constraints, MIME inference, and recovery guidance explicit in the tool schemas and descriptions.
- Bind native mutation approval to the persisted session generation when the Host supplies only a session key; reject missing or reset sessions before approval or execution without changing OpenClaw Core.

## 3.8.1 - 2026-10-03

- Build and validate this release with OpenClaw 2026.9.8; keep the compatible host floor at 2026.9.6.
- Fix native approval snapshots across plugin module instances and resolve protected inbound media from the authoritative Gateway state root, preventing substituted or unreachable attachment inputs. Thanks to [@BrewingCoder](https://github.com/BrewingCoder) for the report and initial fix in [#22](https://github.com/Baumus/openclaw-microsoft-graph-plugin/pull/22).
- Accept a successful Microsoft Graph `201 Created` attachment response with an attachment ID regardless of provider-reported `size`. Report the locally known uploaded byte count without implying a content readback, and avoid misleading retry guidance after creation. Thanks to [@BrewingCoder](https://github.com/BrewingCoder) for the report and initial fix in [#24](https://github.com/Baumus/openclaw-microsoft-graph-plugin/pull/24).

## 3.8.0 - 2026-10-03

- Make every agent tool self-describing at runtime and add caller-scoped, read-only `microsoft_graph_capabilities` discovery without credentials or Graph calls.
- Add bounded `timeoutMs` transport metadata to mutation schemas, strip it before semantic approval and provider execution, and validate mutation syntax/policy before native approval. Critical managed-root deletion now requires cached instruction acknowledgement before prompting.
- Add additive lifecycle, retry-safety, mutation-certainty, send-acceptance, and pagination guidance to tool results. Legacy chat confirmation fields remain accepted but ignored.

## 3.7.0 - 2026-10-03

- Let OneDrive upload/update callers omit SHA-256 and byte size: the plugin derives both from protected inbound media before native approval and re-verifies the approved identity before transfer. Supplied values remain strict paired assertions.
- Explain the self-contained upload and critical-delete approval contracts in tool descriptions and documentation, including the host-owned `operator.approvals` requirement.

## 3.6.0 - 2026-10-02

- Redesign OneDrive access as responsive folder cards showing every authorized agent. Read/write/delete bubbles now toggle permissions directly; each card also exposes adding agents and a confirmed folder-removal action while preserving the review-and-save workflow.

## 3.5.4 - 2026-10-02

- Collapse the completed setup checklist to a compact connection status only when the vault SecretRef, saved agent grant, applied rules, and valid Microsoft credential are confirmed. This does not claim that an agent read has been tested.
- Keep actionable setup and sign-in states for missing or regressed prerequisites. Hide redundant connected sign-in and applied-version success cards, and show the policy source while editing or handling a save error.

## 3.5.3 - 2026-10-01

- Accept Microsoft's `https://login.microsoft.com/device` device-code verification page while keeping the browser destination on an exact allowlist.
- Accept the required `offline_access` scope in CLI sign-in start and completion results.
- Accept equivalent Microsoft Graph `mailFolders('id')` continuation paths only when they resolve to the exact expected mail collection; preserve origin and traversal checks.
- Add synthetic regression tests for sign-in validation and multi-page mail reads.

## 3.5.2 — Guided setup status

- Show a setup checklist and the next required step for the vault key, agent grant, applied policy, and Microsoft connection.
- Keep account connection distinct from verified agent access; the first read still requires an explicit authorized test.
- Present access rules before the sign-in card so the UI follows the actual setup dependency order.
- Clarify that a user-owned public-client Entra app with device-code sign-in needs no callback service or redirect URI; tokens remain in the local encrypted vault.

## 3.5.1 - 2026-10-01

- Refresh public positioning, installation guidance, and package metadata for Microsoft 365 for OpenClaw; no runtime permission or API changes.

## 3.5.0 - 2026-10-01

- Add a guided, four-language Control UI sign-in that opens Microsoft in the browser, displays the one-time code, tracks completion, and supports cancellation. Keep the terminal helper as an alternative.
- Remove the legacy `migrate-from-pass` command and Gateway method; preserve optional `restore-pass` emergency backup.

## 3.4.0 - 2026-09-30

- Localize the Microsoft Graph configuration UI for English, German, Spanish, and Arabic, with English fallback for other host locales.
- Resize the packaged plugin identity icon to OpenClaw’s recommended 512 × 512 pixels for reliable display.

## 3.3.2 - 2026-09-30

- Show a persistent saved-versus-applied Gateway status in Microsoft Graph Zugriff, recheck pending application automatically for one minute, and offer a manual status check without claiming success when revision evidence is missing.

## 3.3.1 - 2026-09-29

- Refine the Microsoft Graph access UI with readable theme-aware controls, clearer hierarchy, responsive layout, and a non-overlapping footer.
- Rename the app navigation and page to “Microsoft Graph Zugriff”.

## 3.3.0 - 2026-09-29

- Narrow the native Microsoft access page to OneDrive folder/agent rights, per-agent Calendar/Mail/To Do use, and per-service warning approvals. Preserve critical call-bound approval and existing fine-grained grants.
- Resolve new OneDrive folder paths to immutable drive/item IDs through an admin-only, bounded, credential-backed Gateway query; no token or provider content enters the browser.
- Keep service warning approvals inside the policy so one Gateway config patch can write through a supported single-file `$include` boundary.


## 3.2.0 - 2026-09-29

- Add a native, configuration-only Microsoft Graph Control UI page with guided resources, per-agent permissions, review, and admin-scoped validation.
- Save policy changes through revision-checked `config.patch` on a supported single-file include boundary; keep credential migration and recovery in the CLI.
- Require OpenClaw 2026.9.6 for the native UI and browser asset contract.

## 3.1.0 - 2026-09-25

- Bound native approval copy, severity, decisions, and execution to one exact host-composed parameter snapshot. The plugin now makes its inspected parameters authoritative in the OpenClaw hook result and rejects any later execution-time rewrite, including warning-to-critical changes after process-local `allow-always` trust.
- Capped each calendar multiwrite at 100 operations in schema and runtime.
- Replaced bespoke chat-confirmation authority with configurable OpenClaw-native warning approval. Warning approval defaults on, supports process-lifetime agent/tool/action `allow-always` trust, and leaves critical mutations at `allow-once` or `deny`; legacy chat fields are inert compatibility inputs.
- Added privacy-minimized native approval copy that names the action, target, and action-specific risk, including OneDrive root/path, calendar/event identity, multiwrite counts, and recipient-count context.
- Bound every OneDrive upload and replacement to required SHA-256 and byte-size claims, verified against an immutable opened artifact before credentials or Graph access.

## 3.0.0 - 2026-09-25

- Initial public release.
- Added a credential-free, default-deny policy in resolved `plugins.entries["microsoft-graph"].config.policy`.
- Added one shared delegated OAuth credential, one encrypted vault record, one lock/quarantine lifecycle, and one SecretRef-only `credentialVaultKey`.
- Routed credential status, migration, restore, and recovery through strictly validated, operator-scoped Gateway RPC methods so local CLI loads never depend on unresolved SecretRef config.
- Added single-source migration and single-destination backup/restore receipts.
- Kept transactional bounded access-token caching, dedicated OAuth request timeouts, durable uncertainty quarantine, authorization/approval ordering, and fail-closed secure storage.
- Documented that vault generations have no external monotonic anchor and that replay of an older valid encrypted backup remains an operator-managed residual risk.
- Added exact-pinned `@openclaw/fs-safe` 0.13.1, a version-2 policy example, migration documentation, and deterministic vault/config/CLI/rotation tests.
- Added manifest and runtime schema validation for the complete default-deny policy while preserving authorization before GNU `pass` credential access.
- Added normal OpenClaw host-level `$include` composition guidance for splitting the policy into a JSON5 file.
- Added bounded OneDrive, Outlook Calendar, Outlook Mail, and Microsoft To Do tool coverage, private-media transfer, continuation handling, provider timeout/retry controls, and deterministic synthetic tests.
- Capped each confirmed calendar multiwrite at 100 operations in schema and runtime.

This changelog does not claim official Microsoft or OpenClaw support, security certification, or production suitability.
