# Contributing

Contributions are welcome through normal repository review. Keep changes bounded to the plugin and preserve its fail-closed behavior.

## Development setup

Requirements:

- Node.js `>=24.16.0 <25` or `>=26.1.0`
- npm
- OpenClaw-compatible Linux or macOS development environment

Install from the committed lockfile:

```bash
npm ci
```

Do not use real Microsoft credentials, accounts, mailbox data, drive data, or private policy files in tests. Use synthetic fixtures and mocked `fetch`, OAuth, credential, filesystem, and media-store boundaries.

## Required checks

```bash
npm test
npm run typecheck
npm run build
npm run plugin:build:check
npm run plugin:validate
npm run package:check
node scripts/check-include-save.mjs
npx --no-install clawhub package validate .
git diff --check
```

The include-save regression uses a disposable synthetic config and the pinned host SDK. To also qualify the installed host, set `OPENCLAW_CONFIG_MUTATION_SDK` to its absolute `plugin-sdk/config-mutation.js` path. It must reproduce a rejected cross-owner write, then preserve `$include` while saving the exact calendar policy and tool opt-in separately. It never reads or writes the live config.

If runtime metadata changes, run `npm run plugin:build` once to regenerate `openclaw.plugin.json`, inspect the diff, then rerun `npm run plugin:build:check`.

For OneDrive folder-instruction controls, also run the synthetic native-browser regression with an existing Chromium installation (no browser download, Gateway connection, or provider access):

```bash
PLAYWRIGHT_CHROMIUM_EXECUTABLE_PATH=/path/to/chrome npm run test:ui:browser
```

This uses `playwright-core` supplied by the pinned OpenClaw development dependency. Set `UI_EVIDENCE_DIR` to override the default `/tmp/msgraph-instructions-ui-evidence` directory for desktop/mobile screenshots and the JSON report.

## Outlook workflow regression

After `npm run plugin:build`, run:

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

- Explain the behavior and security boundary being changed.
- Add focused regression coverage for changed behavior and failure ordering.
- Keep package/manifest versions aligned.
- Do not add publishing, deployment, activation, or secret-bearing workflows.
- Do not weaken policy, confirmation, approval, path-containment, size, timeout, or credential-scope checks to make a test pass.
- Document new delegated permissions before using them.

By contributing, you agree that your contribution is licensed under Apache-2.0.

For tool-access reconciliation changes, also run the synthetic Chromium lifecycle:

```bash
PLAYWRIGHT_CHROMIUM_EXECUTABLE_PATH=/path/to/chrome npm run test:ui:healing
```

This checks agent/tool-specific warning text, include-preserving root CAS, repair completion, and explicit-deny handling without live Gateway or provider access. Screenshots and result JSON default to `/tmp/msgraph-tool-healing-ui-evidence`.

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
