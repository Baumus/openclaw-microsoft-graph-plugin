# Installed development measurements (#255)

Not release qualification. Use the [development commands](README.md) at
each revision with its own npm archive, synthetic 10,000-file corpus, local
E5 inference and simulated Graph. Both saved reports matched replay byte
for byte. Warm semantic results at 50 ms RTT, times rounded to milliseconds:

Revision | Verified top five | Also under 1 s | p50 / p95 / p99 | Archive SHA-256
---|---:|---:|---|---
1491495 | 39/40 | 35/40 | 793 / 1043 / 3516 | 7f5a032b186e6e9469e60b38cdba71e04893b547f8f92988fc6e00005666e456
ce01676 | 39/40 | 37/40 | 819 / 988 / 3310 | 974cd514c1e1dbbb967f0e3034beea2e99d13f94feb96ec25397cce0a9fb67d1

Both modes in both runs reported zero exact failures, denied-control failures,
disclosures and false completeness. A p95 below one second is insufficient:
at ce01676 one semantic case missed and two hits were late. One late hit
included a worker start (3310 ms); the other took 1091 ms without one.
These single runs do not establish causality or predict held-out performance.

## Integrity experiment

Twenty alternating paired warm measurements of the three-thread check
gave median / p95 of 200 / 289 ms before and 173 / 239 ms after splitting
the model at 180 MiB. This isolates hashing, not end-to-end search.
The serial release digest is unchanged. The new parallel digest binds
the full size and both byte ranges in lane order. Use dual-boundary-dev.mjs
for synthetic mutations and dual-integrity-dev.mjs after building for
the pinned runtime check. Neither replaces installed package qualification.

Independent static security and privacy reviews of ce01676..f99dd4a
found no blocking change. The reviewers relied on coordinator-supplied
patch provenance; static analysis does not verify the runtime pin.
Verification does not provide an atomic snapshot against concurrent
malicious writes by the trusted service UID.
