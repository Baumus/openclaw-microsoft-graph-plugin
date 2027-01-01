# Module dependency check

After [development setup](../CONTRIBUTING.md#development-setup), run from the root:

```sh
npm run check:boundaries
npm test -- scripts/check-boundaries.test.mjs
```

The first command scans the checkout, prints remaining debt and exits nonzero
for new findings, stale exceptions or analysis failures. Run it separately
from `npm run verify`, which includes the synthetic tests. Neither command
updates the baseline.

## What counts

[Rule ownership](ARCHITECTURE.md#rule-ownership) separates registration,
operations and decision functions. In [the checker](../scripts/check-boundaries.mjs),
`forbidden` enforces these direct dependencies:

- No production module may depend on the plugin entry point, tests or fixtures.
- New modules default to the decision side. They may depend on other decisions,
  not on the named operations and adapters in `operations`, OpenClaw packages
  or the listed Node I/O APIs. Classify a new effect or coordination module
  explicitly in review. Do not reclassify decisions to clear findings.
- Tests (`.test`, `.spec`, tests, __tests__ and fixtures directories) may
  reference production. Test edges have their own prefix. All local edges
  participate in cycle checks, including explicit type-only edges. Runtime
  cycles are labelled separately. Each edge with a return path is recorded,
  so new members and chords in existing cycles also fail.

`legacy` freezes exact finding, kind and file pair with reason and removal
trigger. At introduction: seven direction violations, five runtime cycle
edges (credentials and transfers) and five additional cycle edges involving
types (catalog). An edge can have multiple findings. When removing a
dependency, delete the corresponding stale entries, including any other
edges no longer cyclic. Do not replace entries with counts, glob patterns
or generated output. Review the diff against the owner map; no new debt
is authorized by a successful run.

## Resolution and limits

The checker parses TypeScript files recursively under `src/` independently
of test/build exclusions. It uses the TypeScript compiler API supplied by
the locked OpenClaw plugin inspector (the top-level TypeScript 7 package
does not export that API at its root). Recheck this dependency on lockfile
upgrades. Resolution uses the project's tsconfig options, including paths,
with ESM resolution for this repository. It follows imports, re-exports,
import types, literal dynamic imports and direct require calls without
executing modules. Explicit type-only syntax counts as type; mixed and
implicit references conservatively count as runtime, not a bundle analysis.

Unresolved literals, parse errors, computed production imports and local
production references outside src fail. Computed test loads of built artifacts
and host modules are counted but not followed. External packages and test
targets outside src are leaves. This does not trace aliased loaders, eval,
global APIs or effects within mixed modules. Keep typecheck and review of
decision ownership and indirect effects; this is not a runtime sandbox.
