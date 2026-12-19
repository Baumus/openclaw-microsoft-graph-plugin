import { normalizeRelativePath } from "./policy.js";

type SearchPage = Record<string, unknown> & { items: unknown[]; continuationState?: object };

// Called only after the route-specific authorization checks. An indexed
// candidate is never proof of a document body match.
export function searchResults(page: SearchPage, indexed: boolean, accountId?: string): SearchPage {
  const source = indexed ? "provider_index" : page.freshness === "catalog_snapshot" ? "catalog" : "live";
  const verification = indexed ? "scope_only" : "live_metadata";
  let gaps = 0;
  const items = page.items.map(raw => {
    const item = raw as Record<string, unknown>;
    const path = item.relative_path;
    const base = { ...item, parent: null, source, verification, ...(accountId === undefined ? {} : { accountId }) };
    if (typeof path === "string" && path && path.length <= 1024 && path.split("/").length <= 48) {
      try {
        if (normalizeRelativePath(path) === path)
          return { ...base, downloadable: item.is_folder === false };
      } catch { /* Unusable provider name; never return a guessed path. */ }
    }
    gaps++;
    return { ...base, relative_path: null, web_url: null, downloadable: false,
      recovery: "Use onedrive_list in the same authorized scope to verify the exact path." };
  });
  if (!gaps) return { ...page, items };
  const coverage = { ...page.coverage as Record<string, unknown> };
  delete coverage.exhausted;
  if (!page.continuationState) coverage.terminal_reason ??= "unresolved_path";
  return { ...page, items, scan_complete: false, coverage: { ...coverage, status: "partial", unresolved_paths: gaps } };
}
