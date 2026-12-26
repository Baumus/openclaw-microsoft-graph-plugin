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

For explicit auto mode, a unique rootLabel may replace the unique location. Example: `{"rootLabel":"reports","mode":"auto","query":"invoice","variants":["bill"]}`. Substitute the exact selector from microsoft_graph_capabilities({}) and repeat accountId for a named connection. Do not guess across accounts.
- Use the returned root_label and item relative_path as rootLabel and relativePath for onedrive_download, retaining the account. Verify relevant originals. Never derive paths from URLs.
- When result_source is literal_fallback, a bounded live filename pass has already run on immediate files of the acknowledged folder only; descendants remain unchecked. Ranking is unavailable. Verify candidates by metadata; an empty page does not establish absence. Resume only with the original criteria and cursor, respecting Retry-After.
- Continue partial pages with the same criteria and returned continuation. Respect retry guidance. With no cursor, do not repeat unchanged. For try_literal_filename use a fresh filename_contains request with a single fragment. Drop continuation, variants, fileExtensions, strategy, sortBy and includeRecentUnmatched. Example: {"location":"Docs","relativePath":"Expenses","mode":"filename_contains","query":"parking"}. Retain account and scope; filter multiple extensions locally. Literal hits alone cannot rule out generic names: list the narrowed folder and inspect relevant originals. For unavailable ranking, distinguish opt-out from stale or blocked storage. Ask an authorized operator to inspect the account, folder and agent switch in OneDrive folders. It reads status automatically; Check search index shows details. ON does not guarantee ranking. Treat catalog_reason as a request diagnostic, never proof of absence. Do not broaden access.
- First, latest, highest and all require coverage of the relevant population and evidence for the requested ordering. Modification and creation dates are not document dates. Page or snapshot order and exhausted index results are not global proof. If November is verified but another page or generic image remains: “November is the latest I verified so far; coverage is incomplete.” Continue when possible. If a December original is confirmed, do not claim latest until alternatives are ruled out. After checking every candidate in a complete scoped inventory: “The latest receipt in Expenses is dated 12 December.” Report the scope and any gaps.

## Move an explicit selection (non-atomic)

Use one account and root throughout. Confirm read and write authority; follow trusted instructions for every source and destination. Never derive a selection from partial search. For one to four explicitly selected files call onedrive_metadata_update (normal approval policy, preview only) with relativePath set to the first source, destinationRelativePath set to the destination directory and moveSources set to the exact source paths. Show every source → target. Stop on any error, blocked preview, duplicate or collision. Preview grants no authority.

For each unblocked row in order call onedrive_metadata_update with relativePath, destinationRelativePath and expectedMove from that row, one native approval decision per operation under existing policy. Do not send target or rename. Stop immediately on drift, denial, failure, missing verification or uncertain outcome. Report verified, failed, uncertain and unattempted paths separately. Compare the exact source and destination identities and digests against pre-move evidence before resuming; absence alone proves nothing. Re-preview only confirmed remaining files. Never replay a completed move, automatically roll back, or copy/delete.

### Trusted directory retry (synthetic example)
1. Call onedrive_list with {"rootLabel":"demo","relativePath":"Local","limit":1}.
2. On onedrive_agents_instructions_required, read all supplied instructions in order
   (AGENTS.md and Local/AGENTS.md). If missing, request onedrive_agents_instructions
   with {"rootLabel":"demo","relativeDirectory":"Local"}. Stop if you cannot accept them.
3. Only after explicit acceptance, repeat the same list with retry.patch merged in:
   {"rootLabel":"demo","relativePath":"Local","limit":1,"agentsInstructionAck":"<receipt>"}.
   Replace the placeholder with the exact returned acknowledgement. For onedrive_search
   likewise preserve every original argument including location, account, filters and continuation.
4. Alternatively, after reading and accepting the chain, call onedrive_agents_instructions
   with {"rootLabel":"demo","relativeDirectory":"Local","acknowledgement":"<receipt>"}.
   Once acknowledgementRequired is false, repeat the original request unchanged.

Never automatically accept, log or transfer receipts between sessions. A changed or
expired challenge requires a fresh review. Never replay mutations or replace native approval.

## Preview before saving
Use a version-bound input. Omit copy and replaceOriginal. For example, preview set_values on Orders A1 from expected [[{"type":"number","value":1}]] to values [[{"type":"number","value":2}]]. For Word, count replace_text matches in body first without expectedCount, then preview with the confirmed count (e.g. 1), find "{{x}}" and replacement "A & B". Run and collect each required isolated step, including verification. Check sourceVersion (opaque version fingerprint), targets, count, differences or requestedText, warnings and preservation limits. A count alone is not a verified preview. Stop on mismatch, truncation requiring further inspection, refusal or noOp.

A preview is not permission to save. For an explicit save, repeat the verified intent on the same bound input with an authorized destination. Word copies only; never replace shortcut originals. Use only the returned one-time continuation and normal approval. Stop on denial or conflict. Reconcile uncertain outcomes by readback, never replay or silently change destinations. A local reopen does not prove a remote save, visual fidelity or atomicity.
