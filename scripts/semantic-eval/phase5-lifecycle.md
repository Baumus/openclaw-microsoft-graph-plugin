# Installed managed E5 candidate — #255 / #212

Partial evidence only. No release decision or production claim.
[CI](https://github.com/Baumus/openclaw-microsoft-graph-plugin/actions/runs/50078392358)
passed both Node checks and macOS staging at d65052d2f146bb69ee787a04ed8209fa73cceb1b.
Linux x86_64, Node v26.15.0; archive built at 27242ce396ecb8bf932805446c39664bfcab56fc.
The intervening changes affect tests and evaluation tooling only.
The coordinator checked the archive digest and compared all 46 regular files
byte-for-byte against both the reviewed working tree and the installed package.
This does not attest transitive dependencies or a reproducible rebuild.

- Archive SHA256: fd8a05f4510d8deac5ff2d415ba013b0ffda68f04eb84dc9d3eb4643a276aa40
- Runtime digest: 6b31fbc7c13246e179fd7f5c5467aae828a6bb5576f6c23660fa36424aa602b6
- Quantized model SHA256: df7a9a29309e3ad491e1783adf8baee710262cc06079c7cbab63c630277fac94
- Tokenizer SHA256: 62c24cdc13d4c9952d63718d6c9fa4c287974249e16b7ade6d5a85e7bbb75626

## Reproduce the lifecycle check

Use the trusted previous archive and local artifacts described in [README](README.md).
Clean npm dependency installation requires registry access; Graph and setup
transport are simulated. No live account or external inference.

```sh
set -e
for feed in confirmed children; do
  SEARCH_247_CLEAN=1 SEARCH_247_FEED="$feed" SEARCH_247_PREVIOUS="$old_tarball" \
    node scripts/semantic-eval/installed-search.mjs "$candidate_tarball" "$artifacts"
done
```

With a confirmed subtree feed, one opt-in reached ready after one scan.
The restarted process had zero scans and zero artifact downloads.
Children-only coverage stayed degraded as required, including after restart.
Both paths passed the encrypted catalog canary, verified local semantic
suggestion, read revocation without Graph access, disable with ordinary
search fallback, and purge retaining the disabled marker. The previous
package returned the exact control without semantic suggestions or worker
launches on rollback and after cleanup.

## Independent reviews

Separate static security and privacy reviews at d65052d found no confirmed
blocking defect in the inspected managed paths. Both reviewers accepted
the coordinator's package identity receipts, not an independent rehash.
Neither performed runtime tests. Scope included authorization and live
verification, revocation, worker constraints, data flows and retention.

Network restrictions are not filesystem isolation. Trust includes the OS,
root and service UID. A fallback key stored alongside encrypted state cannot
protect against compromise of both or a combined backup. Disable does not
delete; expiry is access-driven. Purge is not forensic erasure and does not
remove backups or shared runtime artifacts. Setup hosts see transport metadata.
No conclusion about host-wide logging or unseen documents follows from these checks.
