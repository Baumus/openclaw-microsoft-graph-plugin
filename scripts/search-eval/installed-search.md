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

## Installed scoped search (#530)

Use a trusted local npm pack on an isolated host without TPM, after locked
setup. From the repository root, with the committed build verified:

```sh
export TMPDIR="$(mktemp -d /tmp/q.XXXXXX)"
pkg=$(npm pack --offline --silent --ignore-scripts --pack-destination "$TMPDIR")
node scripts/search-eval/phase5.mjs run qualification "$TMPDIR/base.json" "$TMPDIR/$pkg"
# Later, same harness and dependencies, separately trusted RC:
node scripts/search-eval/phase5.mjs run qualification "$TMPDIR/rc.json" /absolute/path/to/rc.tgz
```

Record each archive's source SHA separately: revision identifies the **runner**
checkout, archive is SHA-256 of installed bytes, rules hashes qualification.mjs.
Compare results by mode, phase and label (outcome, calls, Graph/OAuth counts);
keep failures including stderr. Run-only; no benchmark split or scoring.
Each mode uses its own offline install and disposable synthetic vault. The
second process reopens the same state and must see fresh Delta requests.
Only the registered installed search tool and catalog service are used;
Graph and OAuth are mocked. No Gateway, live permission, model, performance
or release conclusion follows.

The #528 matrix uses the #447 identity/path oracle convention: encode drive
by unique fixture ID independently of path, require exactly one expected
identity and path, and reject continuations. Verify route and file GETs per
call, not just the response label. Empty exact controls require dated synced
evidence, never live absence. For #529, compare foreground target 403 with
404 both before and after the background folder probe; even 404 must replay
the source and target before a partial hit. No foreground listing, Delta,
provider search or extra token exchange. Bounds are fixture-specific.

Local synthetic baseline: package 3.54.0-rc.7.45 from
`3decaed8f1f3a8558f45e382c7bd52c70ca07152`, archive SHA-256
`e237af0a5eafa0484125c9f248c247ed32ecc2090c5d89b0497376535ff5e1b2`,
Node 26.15.1, OpenClaw 2026.11.10. Initial and restart had identical
foreground outcomes and counts (one tool call per case, no continuations):

| Cases in order | Outcome in both phases | Graph per case |
| --- | --- | --- |
| R1–R9 | verified | 3,3,2,3,3,5,3,3,5 |
| E1–E3 | verified | 2,3,3 |
| N1–N4 | dated miss | 1,0,0,2 |
| File 403, other agent, revoked read, restored read | withheld, denied, denied, verified | 2,0,0,2 |
| Pending R1 403/404, E1 403/404 | withheld, verified, withheld, verified | 4,4,3,4 |
| Validated R1 403/404, E1 403/404 | withheld, verified, withheld, verified | 3,4,3,4 |

Background Graph (initial/restart): complete 8/5, pending 7/4 plus one
folder probe each. One OAuth request per mode and phase. During harness
development uniform source-label assumptions failed (live vs catalog),
as did a source-fixture trace omitting the installed root GET. The runner
records source separately and checks actual live requests and verification.
