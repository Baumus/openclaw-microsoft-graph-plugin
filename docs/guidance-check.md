# Check contributor guidance offline

After the [development setup](../CONTRIBUTING.md#development-setup), run
`npm run check:guidance` at the root of a trusted checkout. Expect zero errors.
Fix each reported file:line and rerun. Stage new target files first: the
checker accepts regular Git-indexed files only, not symlinks or outside paths.
Run `npm test -- scripts/check-guidance.test.mjs` for synthetic counterexamples.

The active set in `scripts/check-guidance.mjs` is AGENTS, README, CONTRIBUTING
and the linked architecture, capability matrix and scoped-search decision maps.
Add new decision maps there. Other linked files are destinations only, not
recursively audited. Changelogs, investigations and unlisted reports are not
inputs. Archive, Archived, Historical and RC10 synthetic package comparison
headings exclude their sections through the next peer or higher heading;
the command reports exclusions.

- Use one-line inline Markdown links and simple ATX headings. The checker
  verifies local targets and heading fragments (including duplicate suffixes),
  not external URLs, rendered HTML or full GitHub Markdown semantics.
- Write source owners as src/ paths or bare TypeScript filenames relative to
  src/. Script paths start with scripts/. This checks files, not symbols,
  ownership claims or behavioral coverage. The architecture placeholder
  `src/<stem>.test.ts` requires at least one concrete, validated
  `Test stem` row in the same active section or its subsections. Each listed
  stem must resolve to a file with discovered cases.
- Use inline code or sh/bash/shell fences for npm run, npm test and npx
  vitest run. Give explicit test filenames. One comma brace group per file
  and literal case-sensitive `-t` or `--testNamePattern` alternatives separated
  by `|` are supported. Vitest can exit zero with all tests skipped, so
  check the matched count, not just the exit code;
  quote patterns containing spaces or pipes. Each file and each alternative
  must match, within the selected files only. Replace other placeholders,
  expansions, complex regexes or flags with concrete examples. Unsupported
  selectors fail rather than being evaluated.
- Discovery runs the pinned Vitest list command with static collection.
  Dynamic registrations outside the benchmark module may need manual review.
  The benchmark module uses runtime collection (imports but does not execute
  test bodies) with a fixed synthetic
  GRAPH_SCOPED_BENCH=1 for the wrapped scoped-search benchmark example.
  No shell, environment settings or commands are taken from prose. Discovery
  is not proof of execution or a substitute for the focused run or verification.
