# Offline PDF routine (#196, #198)

Worker intent (connector source/destination bindings are separate):

```ts
type PdfRange = { start: number; end: number }
type PdfIntent =
  | { action: "extract_pdf"; ranges?: PdfRange[] }
  | { action: "merge_pdf"; parts: { source: number; start?: number; end?: number }[] }
```

All indices are **one-based** integers. Ranges inclusive, start <= end. Source indexes the original inputs array. Omit both endpoints for a whole source; every input must appear. Extraction takes one input, defaults to all pages. Lists 1–32 entries when present; preserve order and repetitions. Maximum 32 selected pages for extraction, 128 for merge. No extra intent properties.

## Results and limitations

- Extraction has no output files. `pages` reports the physical page number, status (text, possible_scan, blank, unresolved), method (embedded, local_ocr, none), text, truncation and any gap. `coverage` counts selected occurrences, those with text and visually blank pages; partial signals gaps or clipping. It never certifies completeness. Layout text is not structured table data. Blank is sampled at 512 pixels on the long side. Image detection uses qpdf page images and can miss inline or nested images. No OCR for mixed text/image pages; review the images separately. Image-only candidates use local Tesseract with installed English/German data if available, without installation, network or fallback services.
- Merge creates one **new** local file even for preview or single-source selection. Returns `changed: true`, `pageCount`, ordered `pageMap: {source:number; page:number; output:number}[]` and qualification. Static pages only: refuse encrypted files, forms, signature indicators, annotations and selected interactive features rather than promising preservation. Document-level navigation, tags, metadata and labels are not carried over. This is not a PDF sanitizer.
- In fresh isolation, pass originals followed by the candidate, no outputs and verify=true. Expect only `{"verified":true}`. The checker reconstructs the requested sequence from the sources, checks count, compares resolved page graphs (including rotation, resources and raw stream data) independent of object numbering, and compares Poppler grayscale renders at 1200 pixels. Identical page graphs and pixels are indistinguishable; source identity must also be bound by the connector. Cyclic graphs, rewritten streams, warnings or unsupported features can cause conservative refusals.
- Up to 11 original files (reserve a verification slot), 16 MiB per file, 24 MiB including candidate for verification, 4096 pages per file, 40 MiB qpdf inspection JSON per file. Worker time/memory limits may stop work sooner. Text is allocated within 16,384 UTF-8 bytes of compact JSON; inspect the original if one page still clips. No partial merge.
- Connector owns separate source and new-destination authorization, version and artifact binding, preview disclosure, native approval, conditional creation, single dispatch and ambiguous-result recovery. Never infer remote success from a local result. Expert execution remains separate.

## Synthetic checks

Run `python3 -B scripts/test_pdf.py -v` with worker utilities (qpdf, Poppler, Tesseract with English). Fixtures exercise mixed pages, real OCR of a rasterized image-only page (recognized text remains uncertain and coverage partial), absent OCR, bounded text, reordered and repeated selections, fresh verification, equal-length swaps, hidden stream changes, substituted render pixels with unchanged page graphs, page count and rotation changes, encryption, signatures, forms, limits and occupied local output. No provider or remote writes.

On Linux as a non-root user, run `npx --no-install vitest run src/routine.integration.test.ts -t "extracts a mixed PDF"` with the same utilities. The registered tool reads a synthetic text/scan/blank PDF with write permission disabled, reports partial coverage without upload parameters, and makes only GET requests to a mocked provider. Neither check exercises live provider permissions or production isolation.
