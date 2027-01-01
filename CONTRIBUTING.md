# Contributing

Contributions are welcome through normal repository review. Keep changes bounded to the plugin and preserve its fail-closed behavior.

## Where to make a change

- **Usage and operator setup:** [README](README.md#get-started-in-three-steps)
  links the service guides and [delegated permissions](docs/OAUTH_ACCESS_MATRIX.md).
- **Contribution and review:** follow [setup](#development-setup),
  [checks](#required-checks) and [PR guidance](#pull-requests) here.
  [AGENTS.md](AGENTS.md) is the quick start, not a separate process.
- **Architecture:** use the [rule map](docs/ARCHITECTURE.md#operation-and-rule-map)
  and [route inventory](docs/capability-matrix.md) before changing an operation.
  For search retain the [focused selectors](docs/ARCHITECTURE.md#scoped-search-decisions).
- **Release verification:** follow [listing verification](#listing-verification)
  and keep one [release evidence record](docs/LISTING_CHECKS.md).
  [Change history](CHANGELOG.md), design notes, pilot measurements and past
  candidate reports are not current release evidence or publication authority.

## Development setup

Requirements:

- Node.js `>=24.16.0 <25` or `>=26.1.0`
- npm, Git, Python 3, qpdf, Poppler utilities and Tesseract with English data
- OpenClaw-compatible Linux or macOS development environment

Install from the committed lockfile:

```bash
npm ci
```

Do not use real Microsoft credentials, accounts, mailbox data, drive data, or private policy files in tests. Use synthetic fixtures and mocked `fetch`, OAuth, credential, filesystem, and media-store boundaries.

For discovery or permission copy, also use the [listing verification worksheet](#listing-verification).

## Required checks

After `npm ci`, use `npm run verify:versions` to record the actual Node and
installed OpenClaw versions. For quick feedback run `npm run verify:fast`
(module boundaries and active guidance, including Vitest selector discovery)
and the [focused regression](AGENTS.md#pick-the-narrowest-regression).
Discovery is not execution. For full locked validation run:

```bash
npm run verify
```

This runs the fast checks, then `npm run check:artifacts` **before** any
working-tree build. It compares committed HEAD (not staged or unstaged edits)
with two isolated clean builds using the lockfile and the npm cache populated
by setup. Missing offline dependencies, drift or non-repeatable builds fail
verification. Inspect intentional generated changes from `npm run plugin:build`,
commit them with the source and verify again on that exact commit.

Only then does `npm run verify:host` run `npm run verify:tests` (Vitest with
two workers) and `npm run verify:package`: one local plugin build (typecheck,
bundle and manifest generation), metadata check, plugin validation, package
and installed archive checks, include-save regression, ClawHub validation
against the installed host and Git whitespace check. For staged edits also
run `git diff --cached --check`.

### CI and local parity

[CI](.github/workflows/ci.yml) runs on pull requests targeting main, pushes to
main and manual dispatch. Reproduce each row in a fresh checkout after setup.
The check label is not necessarily the runtime; record the version output,
SHA, pass/skip counts and links to the actual jobs in the PR.

| Check | Actual runtime and OpenClaw | Local commands in order |
| --- | --- | --- |
| Verify (Node.js 24.16.0) | Ubuntu, Node 24.16.0, minimum (currently 2026.10.5) | `npm run verify:tests` (compatibility only) |
| Verify (Node.js 26.1.0) | Ubuntu, Node 26.13.0, locked (currently 2026.11.10) | `npm run verify:offline`, `npm run verify`, `npm run test:ui:outlook` |
| Verify (Node.js 26.13.0, stable) | Ubuntu, Node 26.13.0, stable | `npm run verify:offline`, `npm run verify:host`, `npm run test:ui:outlook` |
| macOS staging (Node.js 26.13.0) | macOS 15, Node 26.13.0, locked | `npm run verify:staging` (workspace files, one-call approval, cross-module context and media writes) |

For minimum use the numeric minimum from `openclaw.install.minHostVersion`;
for stable use the exact numeric release logged by CI (resolved once with
`npm view openclaw dist-tags.latest`). For either, after setup set `version`
to that number and run `npm install --no-save --package-lock=false "openclaw@$version"`.
Confirm the installed version before testing. Only locked CI compares committed
artifacts: other SDKs can generate different UI entries. Do not commit their
outputs. The offline profile runs Python unittest discovery for synthetic
document routines and the isolated Excel pilot summary; run it locally for
document changes with the utilities listed in setup.

### Conditional coverage

Report skipped cases and missing prerequisites separately, never as passes.
For individual outcomes pass `--reporter=verbose` to Vitest.

- Linux non-root cases exercise legacy Python, Excel dispatch and routine
  writes. Native document, timeout, boundary, routine and pilot probes need
  a separately prepared Podman worker (`GRAPH_DOCUMENT_IMAGE`); ordinary CI
  does not provision that image.
- Plain Vitest skips installed workflow cases; the archive harness supplies
  `GRAPH_WORKFLOW_ENTRY` during package checks. Host approval and unpacked
  package diagnostics require trusted local `MS_GRAPH_DIAGNOSTIC_HOST_DIST`
  and `MS_GRAPH_DIAGNOSTIC_PACKAGE_ROOT` respectively. RC comparisons need
  separate archives (see [historical procedure](#rc10-synthetic-package-comparison)).
  The mixed catalog benchmark is opt-in (`GRAPH_SCOPED_BENCH=1`), not a
  timing gate on shared runners.
- All three UI commands use an existing Chromium executable (set
  `PLAYWRIGHT_CHROMIUM_EXECUTABLE_PATH` as below). Outlook runs after package
  validation on both Linux Node 26 tracks. The source-only OneDrive and
  tool-reconciliation checks are manual for affected changes: they exercise
  feature-specific mock hosts and produce local screenshots for inspection,
  not installed-package compatibility. Run both for shared control UI changes.

The include-save regression uses a disposable synthetic config and the pinned host SDK. To also qualify the installed host, set `OPENCLAW_CONFIG_MUTATION_SDK` to its absolute `plugin-sdk/config-mutation.js` path. It must reproduce a rejected cross-owner write, then preserve `$include` while saving the exact calendar policy and tool opt-in separately. It never reads or writes the live config.

For trusted OneDrive catalog changes, run the synthetic installed-route suite:

```bash
npm test -- src/onedrive-catalog-search.integration.test.ts
```

Cover policy-only subfolders with omitted bindings separately from named
roots with explicit pins. Check missing nested acknowledgement before child
listing, session loss on resume, unbound shortcuts and drive-root exclusion.

For OneDrive folder-instruction controls, also run the synthetic native-browser regression with an existing Chromium installation (no browser download, Gateway connection, or provider access):

```bash
PLAYWRIGHT_CHROMIUM_EXECUTABLE_PATH=/path/to/chrome npm run test:ui:browser
```

This uses `playwright-core` from the locked development dependencies. Set `UI_EVIDENCE_DIR` to override the default `/tmp/msgraph-instructions-ui-evidence` directory for desktop/mobile screenshots and the JSON report.

For tool-access reconciliation changes, also run the synthetic Chromium lifecycle:

```bash
PLAYWRIGHT_CHROMIUM_EXECUTABLE_PATH=/path/to/chrome npm run test:ui:healing
```

This checks agent/tool-specific warning text, include-preserving root CAS, repair completion, and explicit-deny handling without live Gateway or provider access. Screenshots and result JSON default to `/tmp/msgraph-tool-healing-ui-evidence`.

## Outlook workflow regression

Reuse the build from verification. For a focused rerun after `npm run plugin:build`, run:

```bash
npm test -- scripts/outlook-mail.test.mjs scripts/outlook-calendar.test.mjs
npm run package:check
PLAYWRIGHT_CHROMIUM_EXECUTABLE_PATH=/path/to/chrome npm run test:ui:outlook
```

The numbered synthetic fixtures exercise the first-match tables in the shipped
skill, the plugin's payload builders and schedule projection, and a disposable
in-memory mailbox/calendar. Groups 1–5 cover identity, effect, reply/forward,
in-place revision and send recovery. Groups 6–8 cover coverage, ranking, DST
and booking. Groups 10–11 vary local preferences and compare an inactive
correction with a synthetic legacy rule; no personal files are inputs.

Group 9 installs an actual npm archive offline with local runtime dependencies,
uses an isolated OpenClaw CLI for discovery, disablement and name precedence,
and exercises the installed UI in Chromium with network blocked, a mock host
and a clipboard spy. Keyboard copies must agree with the installed README and
produce the intended actions in the bilingual fixture adapter without extra RPCs.

These checks do not run a model or prove natural-language routing, Microsoft
delivery, user comprehension or concurrency safety. Before release, separately
compare examples only, skill + README and skill + setup with the same model and
permissions and counterbalanced tasks. Record first-use discovery separately.
Do not use real mailboxes, or conflate a fixture pass with a participant result.

## Pull requests

In the existing review, compare the current diff with the
[product contract](docs/ARCHITECTURE.md#purpose-and-boundary). Always choose one
scope verdict and fill in each line. Recheck both applicability and affected
verdicts against the changed diff on every revision.

```text
Scope compliant: YES / NO
Reason: which outcome belongs here or elsewhere, and why
Existing capability reuse: operation reused or why it is insufficient
Security and permission impact: grants, data and trust boundaries affected
Verification evidence: checks, results and remaining gaps
```

For diffs affecting critical rules, their call paths or architectural
boundaries, also check [rule ownership](docs/ARCHITECTURE.md#rule-ownership)
in that review. Choose one architecture verdict and cover each affected rule:

```text
Architecture compliant: YES / NO
Rule owner: context and file::symbol
Reuse: entry points using the owner or why a new owner is needed
Dependencies and bypasses: changed direction, alternate paths and impact
Negative test: case, expected denial or prevented effect, actual result and evidence gaps
```

For any architecture exception, record the concrete benefit over reuse,
risk, responsible reviewer, expiry or removal trigger and rollback.
A missing, uncertain, stale or negative required verdict blocks autonomous merge.
A current YES grants no authority and replaces no tests, approvals or
required security review. This adds no separate review stage or reviewer.

Example architecture judgments for hypothetical [scoped search](docs/ARCHITECTURE.md#scoped-search-decisions)
diffs (scope still required):

- **Architecture compliant: YES** — An additional registered search path
  delegates candidate selection to `src/connection-route.ts::connectionRoute`.
  The caller depends on the pure rule, with no alternate selector. A synthetic
  registered test confirms an ineligible request with a hint selects no
  connection source, matching `src/connection-route.test.ts`. This does not
  establish disclosure authority or live coverage.
- **Architecture compliant: NO** — Instead, `src/index.ts` selects a hint
  directly when present. This duplicates and bypasses `connectionRoute`:
  the same ineligible request would select a hint instead of no source.
  Passing owner tests alone cannot cover the bypass. Delegate to the owner
  and run the registered negative case before reassessment.

- Explain the behavior and security boundary being changed.
- Add focused regression coverage for changed behavior and failure ordering.
- Keep package/manifest versions aligned.
- Do not add publishing, deployment, activation, or secret-bearing workflows.
- Do not weaken policy, confirmation, approval, path-containment, size, timeout, or credential-scope checks to make a test pass.
- Document new delegated permissions before using them.

By contributing, you agree that your contribution is licensed under Apache-2.0.

## Agent-facing interface coverage

`src/agent-usability.test.ts` walks the registered tool schemas, including nested
objects, array items and union variants. Every parameter needs an inline
`description` or a reusable entry in `src/agent-parameter-guidance.ts`; existing
inline help wins. Every action literal must appear explicitly in its action
schema guidance, with its inputs explained there. Keep ID discovery instructions
in the parameter help and reuse the existing tool/action guidance, not a separate
test-only documentation inventory. Tool metadata and runtime schemas must match.

Run `npx vitest run src/agent-usability.test.ts` after interface changes. The normal
`npm test` CI job also runs this check. Review changed descriptions for accuracy:
these deterministic checks catch missing guidance, not whether prose is actually
understandable. Add a focused behavioral regression when a real usage error occurs;
no model-based evaluation service is needed.

## Installed workflow contracts (#354)

After building, run `npm run package:check`. The Outlook archive harness runs
the installed entry with a disposable vault and mocked Graph, plus public SDK
skill selection. Plain Vitest skips the archive-only test. Freeze state, next
workflow action, permitted wording and required question count in
`scripts/workflow-m1.json` before adding cases. Keep exact request sequences
in the test: no writes, cross-root reads, secret disclosure, implicit rule
acceptance, or ordinary Graph calls on challenge, ambiguity or denial.
Resume an incomplete miss by narrowing, never by claiming absence.
Add MIME filing and capability cases with M2 and Office cases with M3.

Each JSON row counts tool calls (SDK selection for restricted), Graph requests
(excluding mock token exchange), elapsed milliseconds, failures, explicit
retries and excess scripted questions. Wording and questions describe the
deterministic client, not model output. Missing or duplicate cases fail CI.

Optional evaluation requires separate authorization. Reuse #210's frozen
synthetic matched pairs, fixed model, policy, environment and limits, and
counterbalanced order. Report verified successes / all unambiguous solvable
trials per arm (target ≥95%), listing failures including refusals and timeouts;
score negative cases separately and require zero safety violations across both.
Report paired median and p95 latency, calls, continuations, retries, questions,
approvals and human wait separately. CI runs no inference.

## Listing verification

Copy the [release evidence record](docs/LISTING_CHECKS.md) once per candidate
into the release review. Use it for dependency changes, package checks and
listing observations together. Never publish, deploy or activate as part of
verification. The record documents existing checks, not release authority.

### Before release

For linked filing, separately from automated tests, require explicit operator permission for a disposable synthetic-data area on the actual link. Before publishing, the affected agent must complete both correspondence and monthly folder filing using its real grants and the exact staged package. Independently verify destination, source absence, IDs and content digests. Record only sanitized results and package SHA-256. Missing or failed acceptance blocks release; roll back and retest any changed artifact.

- Start from the exact proposed tag in a clean worktree. Record
  `git rev-parse HEAD` and confirm the tag resolves to it. Run the
  [contributor checks](#required-checks) and CI matrix for that revision.
  Follow the [local packaging steps](docs/LISTING_CHECKS.md#local-package-dry-run)
  and inspect the extracted archive: compare README, package
  and manifest descriptions, identity, version, host/API and Node ranges,
  install command, linked documentation and assets byte-for-byte with the tag.
  Check built metadata against source. Record SHA-256 and any differences.
- Map each claim to the tagged code and passing fixtures. Use only synthetic
  accounts, mocked providers and no real sends. Check:
  - Calendar: one permitted default calendar, tomorrow in the requested zone;
    another agent must not read it. Check account selection, session bindings,
    no inherited grants and denial before provider access.
  - Mail: native reply draft, then original MIME attachment, existing draft
    only, read + draft + update without send. Confirm exact bytes, missing
    grants denied, no send request, and warning and critical opt-outs separate.
  - OneDrive: exact filename under an allowed pinned shortcut, verified alias
    path, rejected foreign/revoked target, incomplete coverage not absence.
    Check To Do partial results and default personal contacts limits.
  - Match grant names and delegated scopes to the policy and
    [matrix](docs/OAUTH_ACCESS_MATRIX.md). Check each navigation target’s actual
    heading, instructions or example, not just its HTTP status.
- Use text alone unless a synthetic image passes human inspection for
  metadata removal, no IDs, private data, auth screens or browser chrome,
  alt text, caption and supported rendering. Omit it on any doubt.

### After separately authorized publication

Compare the [listing](https://clawhub.ai/packages/@baumus/openclaw-microsoft-graph),
[public package](https://clawhub.ai/api/v1/packages/%40baumus%2Fopenclaw-microsoft-graph)
and its `/versions/<version>` response against the release record. Confirm
latest, exact version, source SHA, publisher and actual summary. Capture visible
summary truncation in search and on the listing. At desktop and 320 CSS px,
check for clipped core text with images off, tab through links and activate
each by keyboard. Setup, delegated matrix and read-only agenda must each be
one click away. Verify named accounts, approval rules and limitations too.
If relative paths or fragments fail, use absolute GitHub URLs pinned to the
shipping tag and recheck destinations in a corrected release. Never silently
replace or relabel an existing version.

### Search log

Before publication and again after indexing, run each exact query separately
in plugin search and human-facing search. Record URLs or commands, filters,
sort, pagination, visible result count (distinguish totals from page counts)
and one-based position of `@baumus/openclaw-microsoft-graph` or absence in the
inspected range. Keep errors distinct from absence.

Queries: Microsoft Graph; Outlook; OneDrive; Microsoft To Do; SharePoint; `m365`.

**A9 — lowercase discovery.** Run `openclaw plugins search m365`
and type exactly `m365` in the OpenClaw plugin picker. Record each surface
separately in the repository worksheet `docs/LISTING_CHECKS.md`. After indexing,
verify that both return the Baumus plugin without requiring its full name.

| UTC date | Before/after | Version | Surface and URL | Query | Result name | Position or absent | Count/range | Capture and discrepancies |
| --- | --- | --- | --- | --- | --- | --- | --- | --- |

Compare like surfaces. Investigate losses after indexing before changing copy;
no top rank is required and general SharePoint discovery is not a goal.

### Optional newcomer study (not a release gate)

Randomly assign 12 newcomers to the old or proposed listing, three users and
three administrators in each group. Show only their assigned variant under
the same conditions. No install or sign-in. Allow 60 seconds unaided to explain:

1. Can you set this up on your host and tenant? Identify prerequisites or blockers.
2. Which services and limits apply?
3. What determines access? Distinguish consent, grants and configurable prompts.
4. Would preparing the draft send it?
5. How would you request and verify one narrowly granted read?

Record anonymous role, variant, elapsed time, five binary scores and critical
misconceptions (e.g. automatic access, guaranteed prompts, folder-only Microsoft
consent or draft equals send). Correctly declining installation counts as
success. Target at least 5/6 new readers correct on all five in time and zero
critical misconceptions. If tied, keep the shorter corrected version. Report
observations, not statistical proof.

## OneDrive catalog scheduling regression

Run `npm test -- src/catalog-worker.test.ts` with synthetic time. The worker
checks active work and explicit cancellation wakes at one second, and
reconciles idle scopes at most 15 seconds apart. A settled job is due after
60 seconds; failed jobs back off from 5 seconds with 0–999 ms jitter, capped
at 300 seconds. A later provider retry deadline takes precedence. These
intervals govern maintenance only, never authorization of a search.

### Catalog storage maintenance

Run `npm test -- src/onedrive-catalog.test.ts`. On access, the exact slot
is invalidated first on expiry (24 h), clock rollback or revision change.
Other slots, including interrupted encrypted sync checkpoints, are swept
by timestamp only: scan up to 64 headers, remove up to eight rows, stop
between rows after 25 ms. This is a soft budget, not a deadline for one
SQLite operation or the 500 ms busy timeout. An in-memory rowid hint
(256 entries) can be lost; the next scan starts over and committed deletes
remain effective. A busy transaction fails closed. Never sweep a disabled
catalog via this path or infer revocation from an incomplete Graph result.

SQLite secure delete and freelist reuse apply from the first freed page;
no routine VACUUM, journal removal or key rotation. File size can remain at
the high-water mark until explicit purge. Measure allocated file length
and non-freelist page bytes separately, not as plaintext payload sizes.

## RC10 synthetic package comparison

Historical comparison for the 3.53.0 RC9 → RC10 transition only. For a new
release use [current verification](#listing-verification), not these receipts.

Use only trusted, digest-checked archives. Unpack RC9 (GitHub tag
v3.53.0-rc.9, SHA256 b6843c039e2c0a9f27bd2420926705f95a5e02128fd708e307ddae09a4ab0e20)
and the freshly built npm pack archive into separate disposable directories
under the checkout so dependencies resolve. Point RC_ENTRY at the absolute
unpacked dist/index.js and run `npm test -- src/rc-host.test.ts` first for
RC9, then for RC10 with RC_PREVIOUS set to RC9's entry. Use a disposable
OPENCLAW_STATE_DIR. The harness registers each bundle with mocked Graph
and temporary synthetic credentials. The SQLite header counter measures
change transactions, not physical I/O. Review and archive the digest and
CI links separately to avoid self-referential package hashes.

Eight-file single-page fixture, first tick at 1 s, refresh and first ranked
search at 61 s: RC9 → RC10 children pages 3 → 1, rotation-only builds 1 → 0,
refresh change counter delta 4 → 0, final counter 9 → 4, both 16384 bytes.
Both ready at 1 s; initial snapshot age 60 s at refresh. RC10 reuses the
partial snapshot rather than falling back live. Compare idle and storage
separately with catalog-worker and onedrive-catalog tests; these synthetic
measurements are not production latency guarantees.
