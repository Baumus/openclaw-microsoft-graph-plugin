# Offline OneDrive search baseline (#213, parent #212)

After `npm ci`, run from the repository root (no provider or network needed):

```sh
node_modules/.bin/vitest run src/onedrive-search-oracle.test.ts
```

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
