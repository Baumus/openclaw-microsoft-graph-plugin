# Microsoft Graph Control UI mock port: producer checks

> **Historical evidence** for the mock port against `f1c61ec`, not current acceptance. Use [current checks](../CONTRIBUTING.md#required-checks) and the [UI rule owners](ARCHITECTURE.md#operation-and-rule-map).

Baseline: v3.39.3 (`f1c61ec`). The production renderer implements the final mock's navigation, page headers, account context, service scopes and OneDrive layouts. It does not import the demo host, fixtures or overlay. Existing approval rules, save/confirmation handlers, RPC contract, backend and package version are unchanged. Locale catalogs retain their existing coverage and fallbacks; DE and EN cover the port.

## Reproduce

1. In a disposable checkout, with a scratch HOME, OPENCLAW_STATE_DIR and OPENCLAW_CONFIG_PATH (not a running installation) and an environment that does not contain tokens or vault keys, use the locked dev dependencies and run `npm run plugin:build`, `npm run plugin:build:check`, `npm run plugin:validate`, `npm run package:check`, and `npm test`.
2. Run `node scripts/check-mock-port-browser.mjs <playwright-core module path> <Chromium executable>` from the checkout. The default browser target is the generated artifact named by `openclaw.plugin.json`. The harness serves only explicit assets on a random loopback port, registers the real candidate renderer against a fake Control UI host, blocks external page requests and WebSockets, and writes PNGs to `reports/control-ui/`. Use Chromium headless shell if the checkout path makes Chromium's temporary socket path too long.

| Area | Browser assertions |
| --- | --- |
| Access gates | Admin and connection gates display errors and send no RPCs |
| Credentials | Interruption and Entra client-secret error rendered from synthetic responses; no Microsoft login attempted |
| Rules | Approval-rule view still says critical actions require individual confirmation; include-backed draft requires explicit review confirmation before apply |
| Save | Tool reconciliation and include apply, conflict/rejected/unconfirmed responses, reset |
| OneDrive | Missing Files.Read flow, empty linked-folder scan and explicit apply, folder candidate and explicit adoption, AGENTS.md help keyboard open/close, trust persistence, whole-drive warning/preview |
| Layout and locale | DE light/dark at 1280, 650, 390 and 320 px; EN titles, descriptions, accessible account selector and OneDrive settings; DE/EN screenshots |
| Native language menu | On isolated OpenClaw 2026.12.7, English → German → English via Settings → Appearance → Language in one browser; reopened Graph after each change and verified its heading and document language. Not a complete translation audit. |
| Account switching | In the deterministic fixture, `work → personal → work`: cancel preserves the work draft; confirm discards it; personal never inherits its mail grant; returning to work does not resurrect it; no `config.patch` |
| Isolation | No external requests, WebSockets, CSP violations or uncaught page errors |

Native host locale preferences are documented under [Control UI language support](https://docs.openclaw.ai/web/control-ui/settings#language-support) and [Gateway UI preferences](https://docs.openclaw.ai/gateway/config-browser-ui-desktop#ui). Host locale support does not imply full plugin translation coverage. Native run evidence and its limits are in the local `reports/REAL_GATEWAY_ACCEPTANCE.md`.

The simulated browser host does not run Microsoft's service, an authenticated OpenClaw Gateway, or the real reload transport. Backend authorization, approvals, and RPC behavior are covered separately by the existing automated regression suite; running a live compatibility canary is not part of this candidate. No package is installed, published or deployed by these commands.

## Native repeat

With OpenClaw 2026.12.7 available on this host and the cached Playwright module in `reports/playwright-core/`, run from the checkout:

```sh
env -i PATH=/home/linuxbrew/.linuxbrew/bin:/usr/bin:/bin node scripts/check-native-control-ui-browser.mjs
```

The runner accepts optional installed OpenClaw package root and Chromium executable paths. It packs the built candidate, extracts it into scratch space, starts a loopback Gateway with fresh HOME/state/config and a synthetic token, and verifies the packed asset bytes, HTTP 401 without auth, and `plugins.reload` over the real CLI transport. It tests seeded browser locales before changing the profile language via the native menu, so the profile setting cannot override seeded contexts. This does not test Microsoft sign-in, a browser save triggering reload, or OS-level egress isolation.

## Recovery

Revert the local port commit (including the generated manifest entry), then regenerate the bundle in the candidate checkout. Compare the manifest against `f1c61ec` and rerun the build freshness and package checks. No config, permissions, credential or schema migration needs to be reversed.
