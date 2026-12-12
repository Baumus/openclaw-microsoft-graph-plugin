# Local document worker (Linux amd64, Podman, cgroup v2)

Build from the repository root with an operator-approved **local** Debian 13
amd64 office base. Pin its full 64-character image ID in the deployment lock;
never accept a base from a tool argument. Retain the matching image archive
and package inventory. No default registry image or implicit pull is supported.
The base must include the packages below, Liberation Sans fonts, ReportLab,
and Python 3.13. On Debian the relevant packages include libreoffice-calc,
libreoffice-writer, libreoffice-impress, libreoffice-draw, fonts-liberation,
python3-openpyxl, python3-docx, python3-pypdf, python3-pikepdf, python3-pil,
python3-reportlab, poppler-utils, tesseract-ocr-deu and tesseract-ocr-eng.
Reproducibility requires the same approved base, not just package names.

```sh
# Set OFFICE_BASE_ID from the operator lock, not from an unverified tag.
printf '%s' "$OFFICE_BASE_ID" | grep -Eq '^[0-9a-f]{64}$' || exit 1
test "$(podman image inspect "$OFFICE_BASE_ID" --format '{{.Id}}')" = "$OFFICE_BASE_ID" || exit 1
podman build --network=none --http-proxy=false --pull=never --layers --build-arg "OFFICE_BASE_ID=$OFFICE_BASE_ID" -t localhost/graph-documents:v1 documents
podman image inspect localhost/graph-documents:v1 --format '{{.Id}}'
```

Podman's ADD fetches exact wheels over HTTPS at build time. The installer
checks the SHA-256 lock before extraction; RUN steps need no network. The
lock targets CPython 3.13 on x86-64. The base provides openpyxl, python-docx,
Pillow, pypdf, pikepdf/qpdf, Poppler tools, Tesseract (deu, eng) and
LibreOffice. Added libraries include pandas, NumPy, python-pptx, XlsxWriter,
olefile and defusedxml. Use pypdf for PDF parsing (BSD); no PyMuPDF.
Third-party software retains its own licenses; review before redistribution.

## Protocol

Use the inspected immutable image ID, not the tag. Launch **two separate
fresh** rootless containers, no mounts, credentials, proxy inheritance or
other environment forwarding. Example for each step, with MODE set to run or
validate and IMAGE to the local sha256 ID:

```sh
podman run --rm -i --http-proxy=false --network=none --read-only --read-only-tmpfs=false --tmpfs /tmp:rw,noexec,nosuid,nodev,size=256m,mode=1777 --user 1000:1000 --cap-drop=ALL --security-opt=no-new-privileges --pids-limit=96 --cpus=1 --memory=1g --memory-swap=1g --ulimit fsize=33554432:33554432 --log-driver=none --env HOME=/tmp --env OPENBLAS_NUM_THREADS=1 \
  "$IMAGE" /usr/bin/python3 -I /opt/graph/run.py "$MODE"
```

The entrypoint checks effective UID/GID, isolated Python, read-only root,
loopback-only networking, capabilities, seccomp, no-new-privileges, tmpfs,
file and cgroup limits before processing requests. Rootless operation,
trusted image selection, no host mounts, bounded time and pipe sizes,
container cleanup and no logging must be enforced by the caller.

- One UTF-8 JSON request on stdin. Example run:
  `{"code":"result = len(inputs)","inputs":[],"outputs":[]}`.
  Inputs are `{"name":"in.xlsx","data":"<base64>"}`; outputs are
  `{"name":"out.xlsx","preserveFrom":0}` (index optional, zero based).
  Names are unique per array, single-extension ASCII basenames.
  Up to 12 inputs and 8 outputs; 16 MiB per file, 24 MiB per direction;
  code up to 32768 UTF-8 bytes.
- Python receives `inputs` and `outputs` lists of absolute paths in separate
  directories under /tmp. Write each declared output, set `result` to a
  JSON value (default null, at most 16384 serialized UTF-8 bytes).
  Example: `import shutil; shutil.copyfile(office(inputs[0], "pdf"), outputs[0])`.
  The `office` helper creates a private headless profile with macro execution
  disabled, untrusted links blocked, and Writer/Calc link updates disabled.
  Do not invoke office directly, enable macros, or follow external links.
- Run returns `{"files":["<base64>"],"result":null}`. Treat all bytes as
  untrusted: arbitrary Python can forge stdout, change its own process and
  call other binaries. This is not a Python sandbox. Discard stderr, never
  log document data, code, or worker output, and enforce limits independently.
- For validation keep the original inputs and output specifications, omit
  code, and add only `files` in output order. Require exit zero and
  `{"ok":true,"sha256":["<lowercase hex>"]}` matching independent hashes
  of every returned file. Nonzero, timeout, malformed output or mismatch
  means rejection. Validation reopens files, not user Python; it does not
  establish safety, fidelity, correctness or authorization to publish them.

## Output coverage

| Formats | Reopening check |
| --- | --- |
| xlsx, xlsm, xltx, xltm | Package, content type, root relationship, openpyxl |
| docx, docm, dotx, dotm; pptx, pptm, potx, potm, ppsx, ppsm | Package and main type, python-docx or python-pptx using a disposable ordinary-type view |
| xls, xlt, doc, dot, ppt, pot, pps | OLE stream and headless PDF export verified by qpdf; VBA storage rejected |
| ods, odt, odp, odg, ots, ott, otp, otg | Package, manifest, MIME and typed XML body |
| pdf | Unencrypted, parse without recovery, pages, qpdf syntax check |
| jpg, jpeg, png, gif, bmp, tif, tiff, webp | Pillow verify and decode, 40 million total pixels |
| txt, csv, tsv, json | UTF-8, no NUL; rectangular strict CSV/TSV; finite JSON without duplicate keys |
| xml | Well-formed XML, no DTD |

ZIP packages are capped at 4096 entries, 48 MiB per member and 96 MiB
expanded. Resource limits can reject smaller expensive inputs. Input files are
not prevalidated for arbitrary Python. No rendering, malware scan, digital
signature verification, or exhaustive OOXML schema validation is implied.

### Strict preservation

Use `preserveFrom` for every edit requiring preservation. Only same-extension
OOXML is supported; other strict requests reject even if the output opens.
Both files must reopen. The validator compares the complete member inventory
and exact part hashes, except that it compares parsed XML for editable parts,
ignoring core modification time and allowing nonempty-to-nonempty changes to
existing spreadsheet scalar/inline-string cell values, Word body text runs
or PowerPoint slide text runs. Formula cells, styles, layout, relationships,
media and VBA parts must survive. Signature-named parts require identical files.
Prefer surgical package edits; serializer changes, shared-string rewrites,
adding cells or recalculation can cause conservative rejection.

Never execute VBA. Existing OOXML VBA requires strict preservation (for
openpyxl load with `keep_vba=True`); ordinary outputs reject recognizable VBA
projects. Without a preservation index **no comparison** to inputs is made.
Conversion, OCR and extraction are derivatives, not lossless edits.
