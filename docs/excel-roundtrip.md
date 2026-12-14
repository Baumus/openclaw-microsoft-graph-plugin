# XLSX preservation probe (#193)

Run from the repository root with Python, XlsxWriter and openpyxl already available:

```sh
python3 -I -B scripts/excel-roundtrip.py
```

Alternatively use the existing document image without a pull, network, or writable host mounts:

```sh
podman run --rm --pull=never --network=none --read-only --cap-drop=all --security-opt=no-new-privileges --tmpfs /tmp:rw,noexec,nosuid,nodev,size=64m \
  -v "$PWD/scripts/excel-roundtrip.py:/work/scripts/excel-roundtrip.py:ro" \
  -v "$PWD/documents/excel.py:/work/documents/excel.py:ro" \
  "$GRAPH_DOCUMENT_IMAGE" /usr/bin/python3 -I -B /work/scripts/excel-roundtrip.py
```

## Method

XlsxWriter generates a synthetic workbook with fixed creation time, an Orders table
and filter, frozen header, hidden row, list validation, formatted amounts,
leading-zero IDs, a defined name, and a hidden sheet with rich text.
Two formulas have explicit correct numeric caches (42); neither edit changes their inputs.
Each writer starts from the same immutable source for each operation:

- Set Sales!B2 from Open to Paid.
- Append 0019 (text), Open, 15 to Orders; expand both table and filter to A1:C4.

The targeted arm runs the checkout's `documents/excel.py` write and verify paths.
The comparison uses default `openpyxl.load_workbook`, explicit cell assignment or
worksheet append with manual table/filter expansion, and save to a new file.
Temporary files are discarded. No user documents or Graph calls.

The independent ZIP/ElementTree check compares every physical cell against a
literal expected map (resolving shared and inline strings), both formula texts,
and table/filter bounds. It reports cache values and the Q1 bold run separately.
For the targeted arm it additionally requires intact sentinels, exact expected
worksheet and table trees (expanded names, attributes, text, tails, child order),
and byte-identical uncompressed contents elsewhere. ZIP order, timestamps and
compression are excluded. The JSON changed list includes additions and removals.
A rewritten part alone is not evidence of lost functionality. Baseline sentinel
losses are observations, not script failures; incorrect edits or unexpected targeted
deltas fail the run.

## Results

Measured with local image 4ebaa1fb2fbf (set GRAPH_DOCUMENT_IMAGE to the verified
full image ID), CPython 3.13.5, XlsxWriter 3.2.9 and openpyxl 3.1.5.
Source SHA-256: 819e1398b39dc57d8bf81720e2853e3ef2a4aa18aebf88fc9217bf0e61aa41ad.

Both arms produced the expected cells and table bounds. Targeted set changed one
member; append changed two. Both retained the bold Q1 run and both cached 42s.
Both baseline saves affected 12 members including removal of sharedStrings.xml,
lost the bold sentinel and cleared both caches. Cache retention does not establish freshness.

This is not Excel rendering, schema certification, recalculation, a timing test,
or evidence for arbitrary workbooks or alternative openpyxl options.
