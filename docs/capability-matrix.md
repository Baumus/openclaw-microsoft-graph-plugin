# Offline capability matrix (#385)

[The inventory](../src/capability-matrix.ts) is a reviewed list, not generated from the
plugin. Follow each Microsoft Graph **v1.0** resource reference (the slug in
`resource(...)` under [Graph resources](https://learn.microsoft.com/graph/api/overview?view=graph-rest-1.0))
to its methods. The baseline is the delegated resource families exposed here,
not all of Graph, beta endpoints, tenant configuration or generic extensions.
No network crawl runs in CI.

Use the [operation and rule map](ARCHITECTURE.md#operation-and-rule-map)
to trace each supported route to its owner, effect and negative check.
When changing registration, compare the action literals in `src/index.ts`
and `src/documents.ts` with `matrix` and update the map in the same diff.
Keep exclusions here in the baseline, not as tool routes in the map.

## Reading and changing an expectation

1. Review the resource methods. Add a `family` with its reference and five
   ordered entries: **create, read one, list, update, delete**. Add relevant
   domain operations by name after the tuple. Include unsupported slots;
   never drop a row to fix a test.
2. Use `r.action` or `w.action` for service read/write tools, or a full standalone
   tool name. Space-separated tokens after it are the policy operations for
   the representative request. Prefix plugin composites with `+`. A leading
   `-` requires a concrete exclusion reason (including non-applicability);
   `#number` tracks an open repository issue, not a grant. Local host routes
   have no standalone Graph operation. Attachment operations are separate for
   [messages](https://learn.microsoft.com/graph/api/resources/message?view=graph-rest-1.0),
   [events](https://learn.microsoft.com/graph/api/resources/event?view=graph-rest-1.0)
   and [tasks](https://learn.microsoft.com/graph/api/resources/todotask?view=graph-rest-1.0).
3. Reconcile a gap in the same change as its implementation. Draft file
   [removal](https://learn.microsoft.com/graph/api/attachment-delete?view=graph-rest-1.0)
   (#383) requires both read and remove_attachment. Replacement (#384)
   and set reconciliation (#386) are plugin workflows, not Graph PATCH.

   Replacement requires read, update, remove_attachment and replace_attachment. Its dispatch test checks the original file read and upload; mail-replacement.integration.test.ts verifies the download and guarded deletion.

   Record additional prerequisites in tests: e.g. a mixed calendar batch
   needs both create and update; a single-kind batch needs just its kind.
   Default To Do list resolution and mail version checks can add read;
   delta uses a folder pin for explicit grants or mailbox read otherwise.
4. Add a synthetic request to [the tests](../src/capability-matrix.test.ts).
   Run `npm test -- src/capability-matrix.test.ts` then `npm run verify`
   (standard Vitest discovery). Inspect both missing and unexpected routes
   and grants. Do not copy runtime enums into the baseline.

Discovery reports **caller policy**, not provider support, OAuth readiness,
host tool selection or completion of a write. The tests compare registration,
policy vocabulary, caller grants and named-account isolation. Dispatch probes
clear approval evidence before execution, then require a specific Graph method
and path, a dedicated downstream helper call, or a distinctive local result.
Shared endpoints use query, payload or filtering evidence. Synthetic media,
draft inventory and ownership responses allow protected actions to reach
their execution boundary. Negative probes preserve the schema and a working
sibling while disabling or misrouting just one action. These checks do not
prove provider success, complete payload semantics, storage safety or approval
binding; retain the dedicated integration tests for those paths.
No runtime imports, grants or provider calls are added by the inventory.
The sync_attachments preview dispatch checks inventory reads without mutation. Apply requires all replacement grants plus sync_attachments; see mail-sync.integration.test.ts for guarded writes.

## Route contract and drift checks

Use the full tool name plus action (tool name alone for standalone tools)
as the join key. For **each** implemented row, read these together:

- **Schema and compatibility:** the factory's registered `parameters` in
  `src/index.ts` (document schema in `src/documents.ts`) and the existing
  request in `src/capability-matrix.test.ts`. Preserve the route, accepted
  input and bounded result semantics for existing callers. The probe checks
  one valid input, not every combination or old client. The installed
  workflow compares the unpacked route set and checks shipped filing calls
  against installed schemas. Missing or renamed actions must not silently
  disappear from examples.
- **Effect and failure owner:** look up the same key in
  [Registered routes](ARCHITECTURE.md#registered-routes). The decision owner
  there handles operation-specific validation, partial results and recovery;
  the adjacent effect, test and unsafe case identify what to inspect.
  The test checks coverage and dispatch, not the truth of that prose.
  [Shared gates](ARCHITECTURE.md#shared-gates-and-non-tool-entry-points)
  own admission and transport. Only the transport may retry eligible reads
  within its budget. Do not replay an uncertain write; reconcile the actual
  target first. Multiwrite is ordered, not atomic. See
  [failure and retry behavior](ARCHITECTURE.md#failure-and-retry-behavior).
- **Grant and approval:** compare the row to observed service authorization
  at execution and root authorization through preflight and execution.
  These are caller grants, not OAuth scopes. With default approval settings
  reads and local probes require none; writes require warning except deletes,
  send, meeting response, attachment removal/replacement and sync apply
  (critical). Check `classifyApproval` and the registered hook, not just
  the tool suffix. The OneDrive mutation probes need read for instruction
  access as well as write or delete; delete can fail on read at execution
  even after approval. This describes the tested paths, not a policy change.

### Review semantics the schema cannot decide

- A schedule POST reads availability. A download or MIME export reads Graph
  but can create private media. Export needs message ID and expected version;
  check identity before and after streaming and withhold stale output.
- Sync preview and apply share five grants and one plan. Preview only reads;
  a binding is not approval. Apply requires a fresh check and critical
  approval. Stop on uncertainty and inspect inventory before any further
  mutation. The installed test observes one approved removal and readback.
- Discovery is local, staging copies private bytes, and document prepare
  and collect have no standalone Graph grant. Review nested routine writes
  separately at their own dispatch boundary. Do not infer safety from a
  host route or a schema-valid request.

For a new operation, add the row and its rule-map entry, a valid probe,
a distinctive effect assertion, permission denial before effect, and a
failure/retry counterexample. Review approval variants, old calls and result
compatibility explicitly; update affected packaged examples and exercise
them through the installed workflow. Run
`npm test -- src/capability-matrix.test.ts src/agent-usability.test.ts src/workflow-installed.test.ts`
then `npm run verify` for the unpacked path. Inspect omissions, substituted
grants and stale calls; never regenerate expectations from registration.
