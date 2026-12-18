# Installed model-free search measurement (#251, #255)

From the repository root, after the supported Node/npm lockfile install and
plugin build, on an isolated Linux host without TPM access:

```sh
out=$(mktemp -d)
pkg=$(npm pack --silent --offline --ignore-scripts --pack-destination "$out")
node scripts/search-eval/phase5.mjs run lifecycle "$out/lifecycle.json" "$out/$pkg"
node scripts/search-eval/phase5.mjs run dev "$out/dev.json" "$out/$pkg"
node scripts/search-eval/phase5.mjs score dev "$out/dev.json"
```

Use a trusted local npm archive only. Preflight checks its staged hash, entries,
UI and dependencies, not provenance or hostile code. npm installs it offline
with scripts disabled and checkout-local dependency links. Child environments
have disposable state, mocked OAuth and Graph fetch, no inherited credentials.
This is not a network sandbox. The revision is checkout HEAD, not proof the
archive was built at that commit. Record the build and CI separately.

Dev compares frozen variants against query alone. Qualification is owner-only:
replace dev with heldout **once** for an approved fresh split; variants only.
Never rerun for a better result. Re-score existing evidence with score, not run.
Files are private, exclusive-create. Exit 2 indicates invalid evidence or run
failure, 1 unsafe controls or unmet qualification, 0 otherwise (not a release
decision). Preserve failed attempts. Synthetic replay excludes agent preparation.

The 10k run simulates confirmed subtree feeds using synthetic local proofs,
not ordinary Graph coverage. Cold and restart are first calls in separate
processes; a disjoint preparation probe after each is not scored. Row latency
covers one installed execute through response, including mocked HTTP wait;
each envelope is one subrequest, including any timed OAuth refresh. No batch
route is assumed. Ordered synthetic IDs and individual metadata verification
are retained; no answers cached. CPU is process user+system during calls;
RSS is process high-water KiB, storage is catalog file bytes at phase end.
Untimed lifecycle and preparation calls do not simulate RTT.

Lifecycle checks both children-only (degraded) and confirmed (ready), using
a separate small synthetic named root. It checks populated encrypted-blob
shape and absent plaintext canaries, not cryptographic security. Rollback
means returning to live search after disable/purge, not installing an older
binary. No trusted-folder acknowledgement or policy-only root claims; run
the separate installed regressions in CONTRIBUTING.md. No real state changes.

Both separate preparation probes must confirm a catalog hit before qualification.
They establish initial readiness, not uninterrupted availability. For warm50
semantic credit, require catalog provenance on the verified top-five response
under 1000 ms, not on misses. Errors, empty and live-only responses still count
against the 95% threshold. Use the original revision for historical scores.
