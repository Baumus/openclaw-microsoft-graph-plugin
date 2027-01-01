# Release and listing evidence record

Follow the [verification protocol](../CONTRIBUTING.md#listing-verification).
Keep sanitized evidence outside the package. Record pass, fail or pending
per observation, with UTC date, observer and evidence link. Missing, skipped
or unobserved evidence stays pending with reason, owner and next step. Keep
failures visible. Separate pre-release requirements from observations possible
only after separately authorized publication.

## Candidate

- Package name / version / proposed tag / full source SHA / clean tree: pending
- Lockfile SHA-256 / dependency classes / direct and transitive changes
  (old → new, reason): pending
- Build OS and architecture / Node / npm / installed OpenClaw SDK / resolved
  runtime dependencies: pending
- Staged tarball filename / SHA-256 / inventory and tagged file comparison: pending
- Declared Node, host, Gateway and plugin API ranges / build metadata /
  observed compatibility and exceptions: pending
- Checks (repeat per [CI row](../.github/workflows/ci.yml) and local probe):
  revision, OS, actual Node/npm and OpenClaw version, command, result,
  pass/fail/skip counts where available, job or log link: pending
- Synthetic agenda and denial / unsent reply with MIME / shortcut and partial results: pending
- Manual evidence: linked correspondence and monthly filing with independent
  readback on this digest / Outlook comparison / applicable browser and
  [conditional probes](../CONTRIBUTING.md#conditional-coverage): pending
- Public latest / exact version / source SHA / publisher / summary: pending
- Desktop and 320 CSS px, images off, keyboard links, truncation and target content: pending
- Surface URLs / viewports / sanitized captures / discrepancies / correction owner: pending
- Rollback owner / trigger / last known good tag, SHA, lockfile, package
  digest and compatible host / recovery checks and result: pending

Rehash the retained archive before relying on acceptance. **A changed digest
invalidates prior acceptance**, even at the same version. Stop, preserve the
old record, recheck the new candidate and repeat artifact-specific acceptance.
Changed source, lockfile or host also needs fresh evidence for that combination.
On regression withhold the candidate; for an installed release hand off to
the authorized operator to restore the known-good package and compatible
host, check identity and rerun affected probes. Never overwrite a release.

## Local package dry run

From a clean checkout after [setup](../CONTRIBUTING.md#development-setup),
use synthetic fixtures only. For a rehearsal without a tag mark tag comparison
pending; for release compare HEAD with `git rev-parse "$tag^{commit}"` using
the proposed tag. Run from the repository root, stopping on any failure:

```bash
git status --short
git rev-parse HEAD
npm --version
npm run verify:versions
npm ls --omit=dev --all
npm run verify
out=$(mktemp -d)
npm pack --json --ignore-scripts --pack-destination "$out" > "$out/pack.json"
shasum -a 256 package-lock.json "$out"/*.tgz
tar -tzf "$out"/*.tgz
tar -xzf "$out"/*.tgz -C "$out"
git status --short
```

Expect no tracked drift. Reuse the verified build without another prepack
build, as in [package checks](../scripts/check-package-contents.mjs).
Compare the inventory and extracted files under `$out/package` as specified
[before release](../CONTRIBUTING.md#before-release). Retain those exact bytes.
The [installed harness](../scripts/check-outlook-package.mjs) packs its own
archive; its result alone does not establish staged digest equality, consumer
dependency resolution or manual acceptance. Local checks do not prove CI.

## Dependency and host probes

Use the [existing matrix and commands](../CONTRIBUTING.md#ci-and-local-parity)
for every candidate. Review the manifest and lockfile diff by effect, not
just dependency section. Combine applicable rows; these are probe targets,
not additional CI jobs.

| Change | Evidence to inspect |
| --- | --- |
| Build (TypeScript, esbuild) | Locked clean builds agree with HEAD; inspect bundle, generated UI and manifest drift, typecheck and package contents. |
| OpenClaw SDK or host | Separate installed SDK from declared build versions and minimums. Check minimum tests, locked and resolved stable host validation, installed discovery, include-save and Outlook UI; record macOS staging separately. |
| Runtime (shipped libraries or Node) | Record resolved versions and engine fit, run affected positive and denial fixtures plus installed archive checks on applicable runtimes. Distinguish external dependencies from bundled code. |
| Tooling (Vitest, Playwright, ClawHub) | Compare discovery with actual executed cases, skips and failures; rerun affected test, browser or package validation command. |

- **Dependency only:** a JSON5 patch with no host change still needs the
  lockfile diff, resolved version, locked verification and package checks.
  Exercise valid policy input and rejection of invalid input; do not infer
  runtime safety from an unchanged bundle.
- **Host upgrade:** when stable moves beyond the locked SDK, record both
  numeric versions, run the stable row in a separate checkout and compare
  discovery, include preservation and browser results with locked. Do not
  promote stable-generated files. A missing browser run stays pending even
  if minimum tests pass.

## Search comparison

Use one copy per surface (plugin search, human-facing search). Each cell needs UTC date, version, URL or command, result name, position or absence, count and inspected range.

| Query | Before | After indexing | Investigation |
| --- | --- | --- | --- |
| Microsoft Graph | pending | pending | |
| Outlook | pending | pending | |
| OneDrive | pending | pending | |
| Microsoft To Do | pending | pending | |
| SharePoint | pending | pending | |
| `m365` | pending | pending | |

### A9 — lowercase `m365` discovery

| Surface / exact query | Before | After indexing |
| --- | --- | --- |
| Native `openclaw plugins search m365` | 2026-12-14: 1 result, inspected 1–1: `carapace-m365` only; `@baumus/openclaw-microsoft-graph` absent. carapace-m365 v2.0.2. | pending |
| [ClawHub web](https://clawhub.ai/plugins?q=m365) | 2026-12-14 10:12 UTC: server HTML, 1/1 Microsoft 365 (carapace-m365); Baumus absent. | pending |
| OpenClaw Plugins → All: `m365` (installed) | not observed | pending |
| OpenClaw Plugins → All: `m365` (clean, not installed) | not observed | pending |

## Optional newcomer observations

Record anonymous scores separately. Summarize old vs proposed all-five successes within 60 seconds, critical misconceptions, and decision: pending.
