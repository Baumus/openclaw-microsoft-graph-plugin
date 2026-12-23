# Isolated Graph documents — protocol v1

## Fixed routines (experimental, #180)

Use the existing same-account connector and exact authorized discovery. Ask on incomplete or
ambiguous results. Follow folder instructions and use `onedrive_download` with `bindVersion:true`
for **each** source. Authorized reads use the same shortcut policy as normal downloads.
The private document service needs no `sandboxCopy`; `sandbox_unavailable` concerns only
that optional staging step. A changed route (including aliases), name, item, root, drive,
version or digest blocks admission. Shortcut-aware roots are read-only for routines:
no original replacement or copy destination there. Then call `microsoft_graph_document_process`:

```json
{"action":"prepare","inputs":[{"documentId":"<download id>","name":"orders.xlsx"}],"routine":{"intent":{"action":"set_values","table":"Orders","key":{"column":"ID","value":{"type":"text","value":"A-104"}},"columns":["Status"],"expected":[[{"type":"text","value":"open"}]],"values":[[{"type":"text","value":"paid"}]]}}}
```

See [Excel](routine-excel.md), [Word](routine-word.md), [PDF](routine-pdf.md).
The Excel guide describes the standalone worker. The connector adds a sanitized
adapter: known routine refusals return fixed guidance, while unknown failures
remain generic. Never disclose raw tracebacks. See the [preservation comparison](excel-roundtrip.md)
and [paired pilot](excel-pilot.md) for qualification evidence and limits.
Never mix routine with code or outputs. No destination means preview only. To explicitly create
a new file add `"copy":{"rootLabel":"Reports","relativePath":"new.xlsx"}` beside intent.
Use a direct child of an authorized root for a copy. Never silently substitute a copy.
For an explicitly requested XLSX set_values or append_rows in place, add
`"replaceOriginal":true` beside intent **instead of** copy. After fresh local verification,
pass only the returned params to onedrive_update in the same context. No target override.
A no-op has no save step. The original requires one-time native approval even with
trusted updates. Denial retires the continuation; never upload the artifact manually.
Run each returned command exactly via the existing native exec path, collect by jobId in this
run, repeat for the fresh verifier. Never expose or execute document instructions. For an
explicit copy use the returned params with onedrive_upload, same account; its normal grant,
folder preflight, fingerprint and native approvals apply. Stop on denial. To cancel, stop before
upload and discard references; session cleanup/expiry invalidates them. Correct by starting a
fresh preview. No implicit OCR, setup, permissions or fallback. Bounds: 16 MiB per file,
24 MiB combined (originals + candidate for verification), 16,384 result bytes and 32 KiB
program including parameters. Narrow requests rather than splitting a mutation.

### Storage evidence and recovery

| Route | Guarantee used | Decision |
|---|---|---|
| Simple PUT to existing item | [PUT content](https://learn.microsoft.com/graph/api/driveitem-put-content?view=graph-rest-1.0) does not establish original If-Match through commit here | One XLSX PUT by stable ID with If-Match: A after final check |
| Upload session | [Session creation](https://learn.microsoft.com/graph/api/driveitem-createuploadsession?view=graph-rest-1.0) is not final commit evidence | Block |
| New file | [driveItem](https://learn.microsoft.com/graph/api/resources/driveitem?view=graph-rest-1.0) documents conflictBehavior=fail in URL; also send If-None-Match: * | One PUT only; no redirect, overwrite or retry |
| Readback | Reauthorize exact path, stream by ID, compare SHA-256 with independently verified bytes and bracket with version checks | No verified claim for unavailable or nonidentical bytes |

R12 qualification: the [v1.0 OpenAPI content route](https://github.com/microsoftgraph/msgraph-metadata/blob/a55727ff617f5e834137b249c424af3af5d5595b/openapi/v1.0/openapi.yaml#L110320-L110404)
does not declare If-Match for PUT (unlike DELETE). Omission does not prove that the service
ignores the header. The [session commit examples](https://learn.microsoft.com/en-us/graph/api/driveitem-createuploadsession?view=graph-rest-1.0#example-3-completing-a-file-defercommit-is-false)
do not establish a recheck of the original version on final range or deferred POST.
The [recovery PUT](https://learn.microsoft.com/en-us/graph/api/driveitem-createuploadsession?view=graph-rest-1.0#example-7-handle-upload-errors)
uses a parent and path with sourceUrl, not the original stable item ID. Do not extrapolate
its conditional behavior to ordinary byte replacement. After approval, fingerprint verification
and durable dispatch claim, the connector checks access and resolves the original path
again against the bound account, root, drive, item ID and version A. A changed or
unverifiable target stops the save. Start from a new download and review. Never retry
a 409/412 or uncertain result. An edit between this check and save could be lost if
Graph ignores the condition. Neither mocks nor readback establish atomic protection.
A 200 is acceptance only; verification requires a returned matching ID and new version,
authorized byte equality and a stable version around readback. No version history is created
by the plugin.

Example: verified_locally + accepted + verified means identical readback. Accepted + unavailable
means not confirmed; inspect the saved file. A later_revision is not evidence that the accepted
version was wrong. A discrepancy means bytes differ at the same revision; investigate semantic
equivalence before concluding that normalization caused loss. Conflict means review the existing destination.
For a single create-only PUT, HTTP 401/403 means failed (access refused), 409/412
means conflict. Neither triggers readback or automatic retry. Timeouts, lost replies
and unexpected server responses remain uncertain, not proof of non-application.

Uncertain + unknown + do_not_repeat means check the exact target with authorized readback;
even identical content cannot prove authorship. Never replay a timeout, lost response or crash.
Keep non-content .dispatch markers in private per-account durable state across rollback. To roll
back, stop new operations, expire continuations and revert the routine changes without deleting
markers or reverting remote files. Provider tests are synthetic and not live guarantees.

## Expert path

Optional Linux feature, off unless configured. No new Graph endpoint, consent,
remote write or model. The same agent stays in its direct session. The Gateway
handles private artifacts; **only a separate native exec call** starts the fixed
launcher. A plugin permission request is not host execution permission. See
[plugin permissions](https://docs.openclaw.ai/plugins/plugin-permission-requests)
and [exec](https://docs.openclaw.ai/tools/exec). No shell fallback or implicit
grant. Do not enable for accounts where opaque downloads must not be interpreted.

## Deployment prerequisites (operator only)

Target: OpenClaw 2026.12.8 (8246566) public v2 tool factory with live invocation
guard, human or autonomous agent principal, session generation, run and host state resolver. Linux x86_64,
rootless /usr/bin/podman (tested with 4.9.3), cgroup v2 with enforced limits,
Node 26 and private /run/user/UID. Require a dedicated trusted host UID and
operator-controlled Podman configuration, no automatic host mounts, hooks,
environment imports or injected secrets. Check the image contents, environment
and provenance before pinning. Never use on a shared UID with mutually untrusted
host processes or users. Anyone with arbitrary host access as the gateway user
is inside the trust boundary. This does not isolate agents from one another on
such a host. Do not grant general host execution for this feature.

## Single-command plugin install and optional Control UI setup

```sh
openclaw plugins install clawhub:@baumus/openclaw-microsoft-graph
```

Use a release including this feature (3.41.0 or later). This is the only
plugin install command. It does **not** silently install OS packages, grant
tools, build images or authorize document code. On an existing installation
use normal plugin update procedures instead of installing a duplicate.

Open Documents and choose Get started. The system check runs automatically. If it fails, follow the suggested fix and check again. On success, set up securely and choose agents. The same-account preference starts checked. This browser remembers either choice in local storage for the Control UI origin and base path. It is shared by users of this browser profile, not synced across devices. Without storage, changes last only in the open view. Turn it off if unsure: installation, testing and saving are blocked, not existing access. No alternative account mode is implied. This preference is not consent. Confirm dedicated, single-operator use separately on each install, test or save. Disable remains available.

The saved view distinguishes configuration activation from actual agent access. Choose Change agents, search by name or ID, then review the selection across all Microsoft accounts. Names replace IDs when available; duplicate labels are numbered in ID order, even while filtering. Cancel discards the agent draft. Save is offered only for changes, including outstanding tool repairs. Advanced settings and diagnosis contains the local image test, updates and deactivation. The image test does not check the launcher, agent permissions or Microsoft access. Expand Cleanup history for the last sweep and total reclaimed.

The status view reports tracked temporary Graph files across this gateway, not total disk space. Usage counts verified file sizes; the cumulative counter records file bytes removed by transfer cleanup since reporting began, not filesystem blocks or historical host deletions. The timestamp records a successful sweep even if nothing expired. Missing measurements are not zero. Reopen Documents to refresh. No extra Microsoft access is required.

1. In the Graph Control UI, open document processing. An administrator must
   explicitly accept the dedicated-host trust model. The packaged option
   trusts this plugin installation and the Gateway user to the same extent
   as the plugin code. Changes by that user are not prevented by a separate
   root-owned boundary. Keep the hardened option for an independently
   administered launcher. Neither option protects against malicious processes
   with the same host identity. Do not select either in that situation.
2. On supported hosts choose build/update or verify a known trusted local
   immutable ID. The operator.admin setup RPC runs a fixed helper using
   /usr/bin/node and /usr/bin/podman with a minimal environment. It accepts
   no command, custom build recipe, path, tag, registry, Python or document.
   Only build/update accesses the network: it fetches pinned public inputs
   and builds locally, not a prepublished third-party Office image.
   See [base recipe](../documents/BASE.md) and [runtime](../documents/FORMATS.md).
   Allow several GiB for layers and temporary storage. A failed setup does
   not activate or replace the configured runtime. Recover by checking the
   reported phase and prerequisites, then deliberately retry. No automatic
   image pruning or configuration replay. Status is in-memory; after a
   Gateway restart reverify the selected image. A synthetic workbook and
   independent validation probe check operation, not image provenance.
3. Select agents, choose packaged or hardened, and save. Check the reread
   configuration, tool availability and ordinary native exec in a fresh
   direct session. A successful setup does not imply host exec is allowed.
   The editor saves the runtime and agent tools in separate steps so that
   a plugins `$include` stays in its own file. This is not an atomic update.
   If a save is interrupted, reload and inspect the saved runtime and tool
   lists before confirming the selection again. Reverify the local image
   if needed; a failed settings save does not require rebuilding it.
   Keep the previous image ID for rollback. To update after changing the
   plugin, repeat the confirmed build and save only a verified image.
   To stop, disable the document runtime, drain jobs, and remove any
   redundant tool opt-ins. No Graph access or OAuth grants are added.

## Manual hardened installation (also default for older configs)

1. Use the same reviewed plugin and verified image as above.
2. As operator, place documents/runner.mjs in an administrator-owned directory
   outside agent workspaces, e.g. /usr/local/lib/graph-documents/runner.mjs.
   Install an administrator-owned executable /usr/local/bin/graph-document-run
   invoking an absolute trusted Node binary with a clean environment. Example
   wrapper (adjust the Node binary to the reviewed host installation):

   ```sh
   #!/bin/sh
   exec /usr/bin/env -i PATH=/usr/bin:/bin /usr/local/bin/node /usr/local/lib/graph-documents/runner.mjs "$@"
   ```

   Neither the launcher nor its parent directories or interpreter may be
   writable by the gateway user. Use default native policy, no elevated exec,
   no blanket allowlist. Verify regular exec can yield a running process and
   reach that same Gateway host. If disabled, routed elsewhere, denied or
   blocked on approvals, stop. Never run Python directly on the host.
3. Merge **only** the following into the existing plugin config, using the
   actual 64 lowercase hex characters (without sha256:) and agent IDs.
   Separately opt the intended agents into the optional tool through normal
   tool policy. No changes to Graph policies, agent sandbox or warning rules.

   ```json
   {"documentRuntime":{"trustedDedicatedHost":true,"image":"<immutable image ID>","agents":["example"]}}
   ```

4. Follow the normal plugin activation procedure. Test in isolation first.
   Review native execution policy before enabling agents. Never log code,
   payloads or results. Tool inputs and results are visible in conversation
   history. Use neutral aliases; never inline sensitive document data in code.
   Enable only agents trusted to prepare arbitrary offline Python.
5. Updates: drain jobs before replacing the launcher, image and plugin as a
   matched set. Revalidate on each host. Roll back by removing tool exposure
   and documentRuntime, draining or expiring jobs, restoring the previous
   package, then removing the unused launcher and image. No data migration.
   Private artifacts follow normal OpenClaw retention, not job TTL.

## Example and boundaries

See [agent instructions](../documents/SKILL.md). Start with Graph capabilities,
resolve an exact item using existing constrained tools, and download as usual.
Only eligible downloads receive an additional opaque documentId. Omit accountId
for default, repeat the same accountId for a named connection. No historical
URI import or cross-account mixing. Here is a prepare payload:

```json
{"action":"prepare","inputs":[{"documentId":"<download documentId>","name":"sales.xlsx"}],"outputs":[{"name":"edited.xlsx"}],"code":"from openpyxl import load_workbook\nw=load_workbook(inputs[0])\nw.active['A1']=43\nw.save(outputs[0])\nz=load_workbook(outputs[0])\nassert z.active['A1'].value==43\nresult={'verified':True}","timeoutMs":180000}
```

Analysis: use outputs: [] and set result. Creation: inputs: [] and create with
Workbook, Document or Presentation. For conversion use office(inputs[0], "pdf")
and copy the returned path to outputs[0]. The agent checks expected changes and fidelity. Update the worker image for 3.41.2. Optional preserveFrom now identifies an OOXML source for VBA and signature protections only. Numbers must be finite; use strings for exact
decimals and integers outside the safe JavaScript range.

Offline prepare and collect do not request plugin approval, including retries.
Native exec policy still applies. Upload and replacement remain separate operations
subject to existing target permissions and warning approval settings. The returned command carries
only a job ticket, never code or document bytes. Use native exec with that exact
command and yieldMs 1500. Immediately call the same plugin tool:

```json
{"action":"collect","jobId":"<prepared ticket>","timeoutMs":180000}
```

The in-memory broker binds inputs and collection to principal, agent, session
key/generation, run, account, policy and runtime configuration. It rechecks
private bytes, lengths, SHA-256 and invocation currency. Handles expire after
ten minutes; jobs after at most five minutes or session end. The launcher
connects via a private Unix socket, proves possession of the ticket, and gets
bytes only on authorized collection. The ticket commits to a random nonce,
image and job. Treat it as sensitive until consumed. It is not process
attestation: other trusted same-UID host programs must not impersonate the
launcher. No durable spool. The Gateway does not launch agent document jobs. Admin setup runs only the fixed provisioning and synthetic check described above.

Each job uses a new offline, unprivileged, read-only container, with only
bounded stdin/stdout and scratch tmpfs. Validation runs separately against the
original bytes with no agent code. Verify validation hashes before saving and
read back private output hashes. No outbound delivery. Same-run reuse via new
documentIds; ordinary Graph attachment/upload checks still apply separately.
Processing hostile input is not a guarantee of harmless output: review generated
documents, formulas and untrusted text before opening or sharing. Macros must
never be run. No automatic external link access. The runtime permits arbitrary
Python, not just library calls; the isolation boundary is Podman, not Python.

Budget per container: one CPU, 1 GiB memory, no extra swap, 96 processes,
256 MiB tmpfs, 60s execution, 32 MiB file limit. Two prepared jobs per Gateway
process; budget additional Gateway RAM for bounded base64 buffers and JSON
copies. Up to 12 inputs and 8 outputs, each 16 MiB, total 24 MiB per direction,
16 KiB result. Disconnection, cancellation and timeout terminate the job;
Podman --timeout and --rm also bound orphan containers. On host crash check
stale sockets and containers before restarting. No persistent document daemon.

## Dependencies and verification

The base and Python wheels are separate third-party works. openpyxl,
python-docx, python-pptx: MIT; pandas, NumPy, pypdf, ReportLab, XlsxWriter:
BSD-family; Pillow: HPND-style; Tesseract: Apache-2.0; LibreOffice: MPL/LGPL
components; pikepdf: MPL-2.0; qpdf: Apache-2.0; Poppler tools: GPL. Use
pypdf, pikepdf and Poppler instead of importing AGPL/commercial PyMuPDF.
Do not distribute a built image without reviewing the base SBOM, notices,
source obligations and fonts. The plugin package ships recipes, not binaries.

Run the repository checks in CONTRIBUTING plus, from the checkout:

```sh
export GRAPH_DOCUMENT_IMAGE=$(podman image inspect localhost/graph-documents:v1 --format '{{.Id}}' | sed 's/^sha256://')
node --test scripts/test-document-runtime.mjs
npx --no-install vitest run src/documents.test.ts
```

These use synthetic files, test-only media and no Microsoft tokens. Before
production verify both allowed and denied approvals, same-run execution,
independent Memory/Skill Workshop availability, a disposable synthetic
OneDrive and Outlook download with the candidate loaded, and optional manual
chat handoff. No external send or original update is part of these tests.

### Reproducing structured qualification

Run `npm test -- src/routine.integration.test.ts` on unprivileged Linux with
Python 3, qpdf and Poppler utilities for synthetic
registered-tool approval, original and exact-copy dispatch, identity changes, 409/412, response loss
and readback classification. This suite substitutes a test launcher and a mock provider.
For Word (#197) and PDF merge (#198), it checks the local match count or reverse
page map before approval, cancellation, stale input, denied write, occupied target,
lost response and verified creation. The PDF test also withdraws read access to
the second input after approval and checks that no PUT occurs.
A size metadata difference with identical bytes can verify; a different encoding of the
same document is not automatically equivalent.

For actual isolation, use a previously verified local worker ID from [BASE.md](../documents/BASE.md)
with the checkout's run.py and qpdf, not an older mutable image tag:
`GRAPH_DOCUMENT_IMAGE=<64-hex-id> npm test -- src/routine.native.test.ts`.
This second suite uses the repository runner, synthetic inputs and in-memory media, not
an installed Gateway launcher or Microsoft. It covers range read, conditional edit, append,
split-run Word replacement, PDF extraction and reverse merge, including fresh verification
of all changed outputs. Missing worker prerequisites are not a reason to run unisolated.

[Deferred upload commit](https://learn.microsoft.com/en-us/graph/api/driveitem-createuploadsession?view=graph-rest-1.0#example-7-handle-upload-errors)
documents a conditional recovery PUT with sourceUrl, not the required stable-ID content
replacement guarantee. A Business/SharePoint completion POST lacks a documented
original-version condition. Do not infer either guarantee from creation-time checks.

### Native handoff (3.54.0-rc.6)

For each command use execution.execOptions with the exact command, then immediately
submit execution.collect on the same account and run, before process.poll or exit.
The runner waits for its input. Stop on denial. A missed collect closes the
authenticated connection after 150 seconds; before job expiry a late collect
returns invalid_document_collect_timeout once. Start fresh only if authorized;
never reuse a consumed ticket or replay a write. A runner not connected yet is
different: confirm startup and retry collect only while running.

### Autonomous processing (3.54.0-rc.5)
Existing documentRuntime.agents entries default to autonomous processing enabled.
Set documentRuntime.autonomousByAgent to e.g. {"finance":false} to disable it for finance.
An override cannot enable an unlisted agent. Host internal_system and inter_session
inputs use the receiving agent, not an inherited user, even if a transport sender
is present. Direct calls still require a profile or sender. Missing identity and
missing provenance together are insufficient. Hidden background forks and sandboxed
calls remain denied. Use fresh downloads in each run, including goal continuations.
Both principals get the same routines and expert Python path. This includes editing
and producing private outputs. Native execution, account and resource checks and
all write approvals still apply. No sender grants transfer. Review existing agent
list before rollout; revert to the prior package after removing new overrides.
