# Offline OneDrive search baseline (#213, parent #212)

After `npm ci`, run from the repository root (no provider or network needed):

```sh
node_modules/.bin/vitest run src/onedrive-search-oracle.test.ts
```

## Historical #213 results (before reconciliation)

Fixture v1, seed 21301, production base `1ea88bdd812a2c7fd0994c725a544937f92e2220`, Node 26.14.0. The independent
manifest enumerates authorized logical paths, not Graph responses or search
output. Each synthetic file ID encodes its drive; never infer identity from the
returned path. Twenty equal filenames on each of three drives give 60 distinct
files. Shared and Mirror alias the same library including its Nested shortcut.
Three single-file targets bring the total to 63 files and 103 valid paths.
Back points to the root (cycle); neither it nor the sibling link is approved.
Only the pinned read-only fixture caller is exercised. No content is fetched.

The runner invokes registered tools via their policy hook, reuses unchanged
criteria with each opaque continuation (32-call safety limit), and prints
aggregate JSON. Each pair below is **first page → cumulative at stop**.
Rows count raw results, IDs count distinct correctly located items. Calls
include the initial call and every resume; Graph counts every fetch attempt
including repeated resolution and any retries. Elapsed milliseconds include
local tool and comparison overhead and vary; they are not latency targets.

| Scenario | Rows | IDs | Missing paths at stop | Calls (resumes) | Graph | ms |
| --- | --- | --- | ---: | --- | --- | --- |
| root-list (folders) | 2→4 | 2→3 | 2 | 1→3 (2) | 4→12 | 29.62→39.01 |
| direct-Hidden | 1→1 | 1→1 | 0 | 1→1 (0) | 3→3 | 1.91→1.91 |
| direct-Facet | 1→1 | 1→1 | 0 | 1→1 (0) | 3→3 | 3.10→3.10 |
| direct-Filtered | 1→1 | 1→1 | 0 | 1→1 (0) | 3→3 | 1.38→1.38 |
| metadata | 1→1 | 1→1 | 0 | 1→1 (0) | 5→5 | 3.85→3.85 |
| exact | 1→1 | 1→1 | 0 | 1→1 (0) | 9→9 | 6.66→6.66 |
| root-exact | 5→5 | 3→3 | 3 | 1→1 (0) | 25→25 | 8.15→8.15 |
| scoped | 10→40 | 10→40 | 0 | 1→5 (4) | 5→34 | 2.94→14.68 |
| root | 10→100 | 10→60 | 3 | 1→11 (10) | 9→69 | 9.23→41.52 |
| delayed | 0→0 | 0→0 | 1 | 1→1 (0) | 10→10 | 3.80→3.80 |
| refreshed | 1→1 | 1→1 | 0 | 1→2 (1) | 11→20 | 3.62→5.99 |

- Root listing crosses a genuinely empty second children page with nextLink.
  Hidden is absent from children, Facet lacks remoteItem there, and Filtered
  lacks parent metadata there. Listing recovers Facet but not Hidden or
  Filtered. Direct listing by each known alias succeeds.
- Exact path lookup uses `onedrive_read` with `mode: "metadata"` for
  `Shared/Nested/Atlas-1.txt`. Four GETs resolve the two pinned aliases and
  their targets; the fifth returns the file. The result preserves the logical
  path and identifies `deep-0`. No listing, index or content request is used.
- Exhaustive filename searches use limit 10. Exact looks for Atlas-1.txt
  under Shared/Nested or at root. Contains searches for Atlas under Shared or
  at root. Both root searches miss Hidden, Facet and Filtered even after all
  continuations. These are observations, not required misses.
- Scoped full_text for Atlas-1.txt under Shared/Nested returns nothing before
  a deterministic index refresh and one verified hit afterward. Only the mock
  index changes. Every search ended without a cursor and with scan_complete
  false, including successful matches. No partial miss proves absence.
- No unexpected rows, wrong paths or repeated identity/path pairs observed.
  Fault tests inject those and remove a branch or alias. This is not a ranking
  evaluation or a diagnosis of any live provider. Roll back by reverting the
  test and this document; there is no runtime state to migrate.

## #214 reconciliation compared with #213

Same seed and command, based on `6563f95`. The assertions now require the
verified paths, not the historical omissions. Timings are one local sample.

| Scenario | Rows | IDs | Missing paths at stop | Calls (resumes) | Graph | ms |
| --- | --- | --- | ---: | --- | --- | --- |
| root-list | 2→6 | 2→5 | 0 | 1→3 (2) | 4→16 | 32.45→43.46 |
| root-exact | 5→8 | 4→6 | 0 | 1→2 (1) | 21→35 | 11.6→19.45 |
| scoped | 10→40 | 10→40 | 0 | 1→4 (3) | 5→24 | 3.7→14.07 |
| root | 10→103 | 10→63 | 0 | 1→11 (10) | 9→72 | 8.26→50.35 |

Root listing now includes Hidden and Filtered. Both root filename queries
reach Hidden, Facet and Filtered, adding three identities without duplicating
aliases. The nested metadata lookup still costs one tool call and five GETs.
A stale full-text index still yields zero hits before refresh and one after:
`scan_complete` describes index traversal only. A pinned empty index result
reports unknown completeness, not confirmed absence.

Only immediate policy bindings are independent candidates. The provider
cursor carries forward which policy paths were already considered. The last
page schedules missing bindings; list overflow is verified on demand, not
replayed from a cache. Search queues paths, not authorized results. Missing
ordinary ancestors, changing provider snapshots and unknown legacy aliases
cannot be reconstructed from pins. Existing depth, queue and time limits
still apply. No new discovery endpoint or content retrieval is involved.

For synthetic diagnostics set `NODE_DEBUG=openclaw-onedrive-shortcuts` on
the focused command. The explicit discovery stage separates local rows,
binding candidates, terminal omissions, missing facets, parent mismatches
and identity conflicts. The policy label identifies the exclusion rule, not
the presence or number of excluded links. Projection and branch resolution
report failures without paths or identifiers. Run the shortcut unit and
pinned integration suites for denial, paging and index cases. Revert the
#214 commit to restore #213 behavior; no persistent state or policy migration.

## Exact recall and warm timing (#411)

Run after npm ci with synthetic credentials and mocked Graph only:

    npm test -- src/onedrive-search-oracle.test.ts src/onedrive-catalog-search.integration.test.ts -t '411:'

Seed 21301, exhaustive exact search with limit 2, no prior listing or
parent hint for root. Compare sorted physical ID and scoped path pairs,
including multiplicity, at the end of pagination. No extra rows or early
complete pages. Root 63/63: home 20/20, site 20/20, deep 20/20 and hidden,
facet and filtered 1/1 each. Local 20/20; Shared and Mirror each 40/40;
their Nested directories each 20/20; each single-file ancestor 1/1.
Maximum 40 mocked requests per query including resumes (guardrails:
256 fetches and 32 tool pages). These are fixture budgets, not live quotas.

During a throttled children rebuild after expiry, reliable exact search
found 8/8 unchanged files: one from the new preview and seven through
live recovery (cap 8 requests each). See also #407 generation tests in
onedrive-sync.test.ts for move/delete, promotion and expiry; catalog search
integration tests for restart, stale hits, denial and mid-flight revocation.

Separate timing sample: Linux x64, Node 26.15.1, eight-file installed
fixture, one initial catalog fill then 10 warmups and 100 sequential fast
exact queries (limit 1), fixed 5 ms delay per mock request. Nearest-rank
p95 of tool execution: 33.6 ms, below the 2 s target. Maximum two requests
per query (cap eight); no children scans or provider search. Timing is
reported, never a CI latency assertion or live SLA.
