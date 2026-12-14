# DOCX literal replacement (#197)

Closed TypeScript shapes for the fixed worker (not the transport envelope):

```ts
type WordIntent = {
  action: "replace_text";
  scope: "body" | "tables";
  find: string;
  replacement: string;
  expectedCount?: number;
};
type WordResult = {
  scope: "body" | "tables";
  matchCount: number;
  changed: boolean;
  qualification: string;
};
type WordVerification = {verified: true};
```

Both strings are literal single-line XML text, max 1024 Unicode code points each;
find must be nonempty. expectedCount is an integer 0..10000, optional only for
count-only reads. If supplied it must match, even on reads. A count-only read
returns changed=false. Preview and write always produce one local file, byte-identical
to the source when changed=false. Never upload no-ops. Verification requires
the original and candidate in that order. No default/global scope.

## Fidelity profile

- `body`: direct paragraphs under the main document body, not tables.
  `tables`: direct cell paragraphs in top-level body tables, not body paragraphs.
  Count non-overlapping, case-sensitive matches in stored text in document
  order, including hidden text. Do not normalize Unicode, cross paragraph or
  cell boundaries, or rescan replacement text. Empty replacement deletes.
- Insert at the first matched character using its run's formatting. Remove
  only consumed characters from subsequent text nodes. Retain even empty
  runs, neighboring formatting and table markup. Preserve significant edge
  spaces with `xml:space="preserve"`. Headers and footers are never targeted.
- Transitional UTF-8 DOCX only. Refuse main-body fields, revisions, range
  markup, nonordinary body structures, tracked/protected settings, macros
  and signatures. Selected paragraphs must contain only simple text runs:
  e.g. hyperlinks, tabs, drawings and breaks are unsupported there. Nested
  tables in table scope are unsupported. No link refresh or rendering.
- Limit 10,000 matches, 1,024 ZIP members, 32 MiB expanded total, 8 MiB
  per parsed XML part and inserted escaped text budget, 120,000 elements
  per parsed part, depth 80. Shared file/aggregate limits still apply.
- Fresh verification re-derives match slices from the original and request,
  reconstructs the expected node values independently of serialization,
  and checks all intervening XML bytes and every unrelated part payload.
  ZIP metadata/compression may vary. Text and structure are not visual proof.

## Producer checks

Run `python3 -B scripts/test_word.py` from the repository root. Synthetic
packages only; each invocation executes the routine in a fresh interpreter.
Checks cover zero/one/many, split formatting and scope, deletion and no-op,
count and input refusal, package guards, and candidate changes to text,
formatting, table layout, styles, headers and relationships. No provider
mutations. Shared #191 integration must separately exercise cancellation,
version conflict, denied write, ambiguous response and receipt handling.
