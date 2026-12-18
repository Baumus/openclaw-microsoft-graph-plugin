# Model-free fixture v1 (#251)

`fixture("dev" | "heldout")` from index.mjs returns an ordered array of
`{id, family, request, query, variants, folder, name, slice}`.
Pass that array to `corpus(input)` from ../phase5-corpus.mjs. Its
`cases` retain kind "semantic" for historical scorer compatibility, **not**
a model call. The single positive for row i is physical ID `t` + i (zero
based), available as `cases[i].targets`; append no labels to search arguments.
Replay only query or query + variants. Six trailing controls (including
the historical stress probe and denied caller) are outside the denominator.

## Frozen stages

One UTF-8 line per request, aligned by position within each family. Five
isolated authors wrote natural requests without access to corpus or results.
Development d = computing operations (24); heldout in order h = cultural
production (50), i = environment and earth sciences (51), j = transport and
infrastructure (50), k = learning, recreation and hospitality (50). Do not
rotate the split. No combinatorial expansion. A 51st request in i was
retained, not discarded.

Five other isolated authors received only request text and produced
query|variant|variant|variant. The evaluator supplied the last i query from
its request alone when the author returned 50 lines. Before target creation,
freeze.json recorded requests and queries (manifest SHA-256
f4b875d17e715796a0be5a9536f8eb4174d72822216019bdbc259b1270b0d17d).
Five separate label authors received requests alone and supplied
folder|name.ext|comma-separated descriptors. labels.json pins those rows
with deterministic shortcut assignments. As in the original helper, every
20th row starting at zero also uses the approved shortcut. Path is
Links/Shared/<folder>/<name> on drive B or <folder>/<name> on A. The
10,000 files include related but non-answer administrative records, repeated
yearly names on many shelves, archive filler and controls. A nested shortcut
means a link below a folder, not multiple remote hops.

Run `node scripts/search-eval/fixtures/check.mjs` for static audit only.
Hashes cover stage bytes; they detect drift but do not prove chronology.
Automated uniqueness, label resolution, number and lexical checks supplement
the authors' judgments, not proof of semantic independence or exhaustive
relevance. Synthetic replay is not evidence of live agent preparation.
Never adjust queries, targets or membership based on results.
