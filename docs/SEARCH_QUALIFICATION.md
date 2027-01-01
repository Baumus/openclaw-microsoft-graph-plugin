# OneDrive search qualification

Start with the [registered search decision map and focused selectors](ARCHITECTURE.md#scoped-search-decisions).
Run `npm test -- --maxWorkers=2` with local dependencies. The synthetic
[traversal oracle](SEARCH_ORACLE.md) covers scoped live search. See
`src/onedrive-filename-index.test.ts` for lexical ordering and
`src/onedrive-catalog-search.integration.test.ts` for the registered tool:
catalog isolation, approved aliases, filters, variant pagination, stale
snapshots, revocation and live lookahead. UI and agent guidance are checked
in control-ui-instructions and agent-usability tests.

Build with `npm run plugin:build`, check generated metadata with
`npm run plugin:build:check`, then run `npm run package:check`.
Synthetic fixtures do not establish service latency, production recall,
provider index completeness or release readiness.
