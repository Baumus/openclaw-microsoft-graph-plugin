"""Fixed PDF operations. Executed only with connector-supplied local paths."""
import hashlib
import json
import os
import re
import subprocess


MIB = 1 << 20


def require(ok):
    if not ok:
        raise ValueError("Unsupported PDF, selection, limit or verification mismatch")


def encode(value):
    return json.dumps(value, ensure_ascii=False, separators=(",", ":"), sort_keys=True).encode()


def run(args, limit, data=None):
    # No shell, external filenames from the worker only. Bound stdout before
    # decoding it. The outer worker also caps CPU, memory and elapsed time.
    with subprocess.Popen(args, stdin=subprocess.PIPE if data else subprocess.DEVNULL,
                          stdout=subprocess.PIPE, stderr=subprocess.DEVNULL) as proc:
        try:
            if data:
                proc.stdin.write(data)
                proc.stdin.close()
            buf = proc.stdout.read(limit + 1)
            require(len(buf) <= limit and proc.wait(timeout=10) == 0)
            return buf
        finally:
            if proc.poll() is None:
                proc.kill()


def inspect_pdf(path, merge):
    args = ["qpdf", "--suppress-recovery", "--json=2", "--json-key=pages",
            "--json-key=qpdf", "--decode-level=none"]
    if merge:
        args.append("--json-stream-data=inline")
    doc = json.loads(run(args + [path], 40 * MIB))
    objects = doc["qpdf"][1]
    trailer = objects["trailer"]["value"]
    require("/Encrypt" not in trailer and 0 < len(doc["pages"]) <= 4096)
    if merge:
        run(["qpdf", "--suppress-recovery", "--check", path], 65536)
        static_only(objects)
    return doc["pages"], objects


def static_only(obj):
    # Refuse forms entirely, including apparently conflict-free fields.
    if isinstance(obj, dict):
        require(not obj.keys() & {
            "/AcroForm", "/XFA", "/FT", "/ByteRange", "/Perms", "/Annots",
            "/AA", "/OpenAction", "/JS", "/JavaScript", "/EmbeddedFiles",
            "/EF", "/OCProperties", "/Collection", "/RichMediaContent",
        })
        if "stream" in obj and "dict" in obj["stream"]:
            require("/F" not in obj["stream"]["dict"])
        for value in obj.values():
            static_only(value)
    elif isinstance(obj, list):
        for value in obj:
            static_only(value)
    elif isinstance(obj, str):
        require(obj not in {"/Sig", "/DocTimeStamp", "/Widget", "/Filespec",
                            "/JavaScript", "/Launch", "/GoToR", "/EmbeddedFile"})


def interval(part, count):
    start, end = part.get("start", 1), part.get("end", count)
    require(("start" in part) == ("end" in part))
    require(type(start) is int and type(end) is int and 1 <= start <= end <= count)
    return range(start, end + 1)


def raster(path, page, size):
    n = str(page)
    return run(["pdftoppm", "-f", n, "-l", n, "-singlefile", "-scale-to",
                str(size), "-gray", path], size * size + 4096)


def extract_page(path, page, info):
    item = {"page": page, "status": "unresolved", "method": "none", "text": ""}
    try:
        n = str(page)
        raw = run(["pdftotext", "-f", n, "-l", n, "-layout", "-enc", "UTF-8",
                   path, "-"], MIB).decode().strip()
        if raw and "\ufffd" not in raw:
            item.update(status="text", method="embedded", text=raw)
            if info["images"]:
                item["gap"] = "images_not_transcribed"
            return item
        # Visually blank is a raster heuristic, not a claim about hidden data.
        if not raw and not info["images"]:
            pgm = raster(path, page, 512)
            if pgm.startswith(b"P5\n") and pgm.split(b"\n", 3)[3].strip(b"\xff") == b"":
                item["status"] = "blank"
                return item
        if not info["images"]:
            item["gap"] = "no_reliable_text"
            return item
        item.update(status="possible_scan", gap="local_ocr_unavailable_or_failed")
        langs = run(["tesseract", "--list-langs"], 4096).decode().splitlines()
        available = [lang for lang in ("eng", "deu") if lang in langs]
        if available:
            lang = "+".join(available)
            text = run(["tesseract", "stdin", "stdout", "-l", lang], MIB,
                       raster(path, page, 2000)).decode().strip()
            item.update(method="local_ocr", languages=lang, text=text,
                        gap="ocr_uncertain" if text else "ocr_no_text")
    except (OSError, ValueError, UnicodeError, IndexError, subprocess.SubprocessError):
        item.setdefault("gap", "page_processing_failed")
    return item


def extract(path):
    require(intent.keys() <= {"action", "ranges"})
    pages, _ = inspect_pdf(path, False)
    parts = intent.get("ranges", [{"start": 1, "end": len(pages)}])
    require(type(parts) is list and 1 <= len(parts) <= 32)
    selected = []
    for part in parts:
        require(type(part) is dict and part.keys() == {"start", "end"})
        selected.extend(interval(part, len(pages)))
        require(len(selected) <= 32)
    rows = [extract_page(path, n, pages[n - 1]) for n in selected]
    answer = {
        "totalPages": len(pages), "pages": rows,
        "coverage": {"selected": len(rows), "withText": 0, "blank": 0, "partial": False},
        "qualification": "Reading order (especially columns) and table structure uncertain; "
                         "text layers may be incomplete. Blank means visually blank at sample resolution. "
                         "OCR is local and unverified.",
    }
    # Reserve every page reference and disclosure before allocating text.
    texts = [row.pop("text") for row in rows]
    for row in rows:
        row.update(text="", truncated=True)
    remaining = 16000 - len(encode(answer))
    require(remaining >= 0)
    coverage = answer["coverage"]
    for i, (row, value) in enumerate(zip(rows, texts)):
        budget = remaining // (len(rows) - i)
        low, high = 0, min(len(value), budget)
        while low < high:
            mid = (low + high + 1) // 2
            if len(encode(value[:mid])) - 2 <= budget:
                low = mid
            else:
                high = mid - 1
        row.update(text=value[:low], truncated=low < len(value))
        remaining -= len(encode(row["text"])) - 2
        coverage["withText"] += bool(row["text"])
        coverage["blank"] += row["status"] == "blank"
        if row.get("gap") or row["truncated"]:
            coverage["partial"] = True
    if coverage["partial"]:
        answer["nextAction"] = "Inspect affected source pages; retry truncated output one page at a time."
    require(len(encode(answer)) <= 16384)
    return answer


def fingerprint(doc, n):
    # Normalize object numbers and inherited page attributes, not stream
    # contents. Comparing pixels alone would miss invisible text changes.
    pages, objects = doc
    page = objects["obj:" + pages[n - 1]["object"]]["value"].copy()
    parent = page.pop("/Parent")
    ancestors = set()
    while parent:
        require(parent not in ancestors)
        ancestors.add(parent)
        node = objects["obj:" + parent]["value"]
        require(node.get("/Type") == "/Pages")
        for key in ("/MediaBox", "/CropBox", "/Rotate", "/Resources"):
            if key in node:
                page.setdefault(key, node[key])
        parent = node.get("/Parent")
    page.setdefault("/Rotate", 0)
    memo = {}

    def digest(obj):
        if isinstance(obj, str) and re.fullmatch(r"\d+ \d+ R", obj):
            if obj not in memo:
                memo[obj] = None
                entry = objects["obj:" + obj]
                memo[obj] = digest(entry.get("value", entry))
            require(memo[obj] is not None)
            return memo[obj]
        if isinstance(obj, dict):
            obj = {key: digest(value) for key, value in obj.items()}
        elif isinstance(obj, list):
            obj = [digest(value) for value in obj]
        return hashlib.sha256(encode(obj)).hexdigest()

    return digest(page)


def merge(paths):
    require(intent.keys() == {"action", "parts"})
    parts = intent["parts"]
    require(type(parts) is list and 1 <= len(parts) <= 32)
    docs = [inspect_pdf(path, True) for path in paths]
    plan, args = [], []
    for part in parts:
        require(type(part) is dict and part.keys() <= {"source", "start", "end"})
        source = part.get("source")
        require(type(source) is int and 1 <= source <= len(paths))
        numbers = interval(part, len(docs[source - 1][0]))
        require(len(plan) + len(numbers) <= 128)
        args.extend([paths[source - 1], f"{numbers.start}-{numbers.stop - 1}"])
        plan.extend((source, n) for n in numbers)
    require({s for s, _ in plan} == set(range(1, len(paths) + 1)))
    if verify:
        candidate = inputs[-1]
        actual = inspect_pdf(candidate, True)
        require(len(actual[0]) == len(plan))
        trailer = actual[1]["trailer"]["value"]
        require(trailer.keys() <= {"/ID", "/Root", "/Size"})
        catalog = trailer["/Root"]
        require(actual[1]["obj:" + catalog]["value"].keys() <= {"/Pages", "/Type", "/Version"})
        for out, (source, n) in enumerate(plan, 1):
            require(fingerprint(docs[source - 1], n) == fingerprint(actual, out))
            require(raster(paths[source - 1], n, 1200) == raster(candidate, out, 1200))
        return {"verified": True}

    data = run(["qpdf", "--empty", "--suppress-recovery", "--stream-data=preserve",
                "--pages", *args, "--", "-"], 16 * MIB)
    require(data and sum(map(os.path.getsize, paths)) + len(data) <= 24 * MIB)
    with open(outputs[0], "xb") as target:
        target.write(data)
    return {
        "changed": True, "pageCount": len(plan),
        "pageMap": [{"source": s, "page": n, "output": i}
                    for i, (s, n) in enumerate(plan, 1)],
        "qualification": "Static pages only. Document metadata, bookmarks, tags and "
                         "page labels are not preserved. Source and page numbers start at 1.",
    }


def main():
    require(type(verify) is bool and type(intent) is dict)
    require(1 <= len(inputs) <= 12 and all(0 < os.path.getsize(p) <= 16 * MIB for p in inputs))
    require(sum(map(os.path.getsize, inputs)) <= 24 * MIB)
    if intent.get("action") == "extract_pdf":
        require(not verify and not outputs and len(inputs) == 1)
        return extract(inputs[0])
    require(intent.get("action") == "merge_pdf")
    paths = inputs[:-1] if verify else inputs
    require(1 <= len(paths) <= 11 and len(outputs) == (0 if verify else 1))
    return merge(paths)


try:
    result = main()
except Exception:
    raise ValueError("PDF operation refused or verification failed") from None
