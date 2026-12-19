---
name: graph-onedrive-search
description: "Find OneDrive or SharePoint files and verify recent receipts. Dateisuche, neuester Beleg, Originalprüfung und Suchabdeckung."
---

# Scoped file discovery

For files directly inside a known folder, use directOnly: true with its verified relativePath. This excludes descendants. A direct snapshot does not prove recursive readiness. Status checks never start a build. A missing session requires an authorized search, not waiting.

Call microsoft_graph_capabilities({}) first. Substitute the exact unique location, accountId if named, and a folder from onedrive_list. Never fan out across roots. Read and acknowledge trusted instructions for each requested directory in the same session, then retry unchanged. Never guess a path or grant.

- Known path: onedrive_read with mode metadata and exact rootLabel plus relativePath. Known filename: filename_exact.
- Combined discovery: onedrive_search with {"location":"Docs","mode":"auto","query":"parking","variants":["garage","ticket"],"fileExtensions":["pdf","jpg"]}.
- Document terms: explicitly use {"location":"Docs","mode":"full_text","query":"parking"}. This is a separate Microsoft-index query, not proof of content or absence. Do not silently send variants to it.
- Latest candidates: {"location":"Docs","relativePath":"Expenses","mode":"auto","query":"parking","variants":["garage"],"strategy":"latest_candidates","includeRecentUnmatched":true,"fileExtensions":["pdf","jpg","jpeg","png"],"limit":10}. Use a narrowed folder and limit >=2. Groups reference zero-based item positions. Rank cost is a sorting heuristic (lower is better), never confidence. Inspect recent_unmatched too; these are not confirmed matches.
- Use the returned root_label and item relative_path as rootLabel and relativePath for onedrive_download, retaining the account. Verify relevant originals. Never derive paths from URLs.
- Continue partial pages with the same criteria and returned continuation. Respect retry guidance. With no cursor, do not repeat unchanged. For try_literal_filename use a fresh filename_contains request with a single fragment. Drop continuation, variants, fileExtensions, strategy, sortBy and includeRecentUnmatched. Example: {"location":"Docs","relativePath":"Expenses","mode":"filename_contains","query":"parking"}. Retain account and scope; filter multiple extensions locally. Literal hits alone cannot rule out generic names: list the narrowed folder and inspect relevant originals. For unavailable ranking, distinguish opt-out from stale or blocked storage. Ask an authorized operator to inspect the account, folder and agent switch in OneDrive folders. It reads status automatically; Check search index shows details. ON does not guarantee ranking. Treat catalog_reason as a request diagnostic, never proof of absence. Do not broaden access.
- First, latest, highest and all require coverage of the relevant population and evidence for the requested ordering. Modification and creation dates are not document dates. Page or snapshot order and exhausted index results are not global proof. If November is verified but another page or generic image remains: “November is the latest I verified so far; coverage is incomplete.” Continue when possible. If a December original is confirmed, do not claim latest until alternatives are ruled out. After checking every candidate in a complete scoped inventory: “The latest receipt in Expenses is dated 12 December.” Report the scope and any gaps.
