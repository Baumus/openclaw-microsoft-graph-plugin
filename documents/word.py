"""Fixed offline DOCX routine. Executed with inputs, outputs, intent, verify."""
import io
import re
import zipfile
from xml.etree import ElementTree as ET
from xml.parsers import expat
from xml.sax.saxutils import escape

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
SPACE = "http://www.w3.org/XML/1998/namespace}space"
MAIN = "word/document.xml"
MIB = 1024 * 1024
QUALIFICATION = (
    "Only direct body paragraphs or direct table-cell paragraphs in the selected "
    "scope. Headers and footers excluded. Split matches inherit the first run's "
    "formatting. No visual or pagination verification."
)


class WordRefusal(ValueError):
    """Known preflight failure; never expose arbitrary exception text."""


def require(ok, message="Invalid DOCX or routine request", *, refusal=None):
    if not ok:
        if refusal and not verify:
            raise WordRefusal(refusal)
        raise ValueError(message)


def validate():
    require(type(verify) is bool and type(inputs) is list and type(outputs) is list)
    require(len(inputs) == 1 + verify and len(outputs) <= int(not verify))
    require(type(intent) is dict and not intent.keys() - {
        "action", "scope", "find", "replacement", "expectedCount"})
    require(intent["action"] == "replace_text" and intent["scope"] in ("body", "tables"))
    for value in (intent["find"], intent["replacement"]):
        require(type(value) is str and len(value) <= 1024 and
                not re.search(r"[\x00-\x1f\ud800-\udfff\ufffe\uffff]", value))
    require(intent["find"])
    if verify or outputs or "expectedCount" in intent:
        n = intent.get("expectedCount")
        require(type(n) is int and 0 <= n <= 10000, "Expected count required or invalid")


def unsupported(*args):
    raise ValueError("Unsupported XML construct")


def parse(data, track=False):
    # Expat gives decoded character data AND byte offsets into the original.
    # No namespace remapping, pretty printing or reserialization of the tree.
    require(len(data) <= 8 * MIB and b"\0" not in data)
    data.decode("utf-8")
    parser = expat.ParserCreate(namespace_separator="}")
    parser.StartDoctypeDeclHandler = parser.ExternalEntityRefHandler = unsupported
    parser.StartCdataSectionHandler = unsupported
    parser.XmlDeclHandler = lambda v, enc, s: require(
        v == "1.0" and (not enc or enc.lower() == "utf-8"))
    builder = ET.TreeBuilder()
    stack, locations = [], {}
    count = 0

    def start(tag, attrs):
        nonlocal count
        count += 1
        require(count <= 120000 and len(stack) < 80, "XML complexity limit", refusal="limit_exceeded")
        node = builder.start(tag, attrs)
        stack.append((node, parser.CurrentByteIndex))

    def end(tag):
        node, left = stack.pop()
        builder.end(tag)
        if track and tag == W + "t":
            require(not len(node) and set(node.attrib) <= {SPACE})
            require(node.get(SPACE) in (None, "preserve", "default"))
            right = parser.CurrentByteIndex
            mid = data.index(b">", left, right)
            require(b"<" not in data[mid + 1:right], "Unsupported markup inside text", refusal="unsupported_structure")
            locations[node] = (left, mid, right)

    parser.StartElementHandler, parser.EndElementHandler = start, end
    parser.CharacterDataHandler = builder.data
    parser.Parse(data, True)
    return builder.close(), locations


def package(path):
    with open(path, "rb") as stream:
        raw = stream.read(16 * MIB + 1)
    require(len(raw) <= 16 * MIB)
    parts = {}
    seen = set()
    with zipfile.ZipFile(io.BytesIO(raw)) as archive:
        entries = archive.infolist()
        require(len(entries) <= 1024 and sum(e.file_size for e in entries) <= 32 * MIB)
        for e in entries:
            name = e.filename
            key = name.casefold()
            require(name == e.orig_filename and key not in seen and
                    not key.startswith("/") and "\\" not in key and
                    not set(key.split("/")) & {".", ".."})
            seen.add(key)
            require(e.compress_type in (zipfile.ZIP_STORED, zipfile.ZIP_DEFLATED))
            require(not any(s in key for s in ("vbaproject", "_xmlsignatures", "vbadata")),
                    "Macros and signed packages unsupported", refusal="unsupported_fidelity")
            parts[name] = archive.read(e)
    types, _ = parse(parts["[Content_Types].xml"])
    main_types = []
    for node in types:
        mime = node.get("ContentType", "").lower()
        require(not any(s in mime for s in ("macroenabled", "vbaproject", "digital-signature")),
                "Macros and signed packages unsupported", refusal="unsupported_fidelity")
        if node.get("PartName") == "/" + MAIN:
            main_types.append(mime)
    require(main_types == ["application/vnd.openxmlformats-officedocument."
                           "wordprocessingml.document.main+xml"])
    rels, _ = parse(parts["_rels/.rels"])
    office = [r for r in rels if r.get("Type", "").endswith("/officeDocument")]
    require(len(office) == 1 and office[0].get("Target") in (MAIN, "/" + MAIN)
            and office[0].get("TargetMode", "Internal") == "Internal")
    if "word/settings.xml" in parts:
        settings, _ = parse(parts["word/settings.xml"])
        require(not any(n.tag in (W + "documentProtection", W + "trackRevisions",
                                  W + "writeProtection") for n in settings.iter()),
                "Protection and revision tracking unsupported", refusal="protected_or_tracked")
    return raw, parts


def children(node, names):
    allowed = {W + name for name in names.split()}
    require(all(child.tag in allowed for child in node),
            "Unsupported DOCX structure, non-text run or inline markup", refusal="unsupported_structure")


def named(node, name):
    return (child for child in node if child.tag == W + name)


def paragraphs(root):
    require(root.tag == W + "document" and len(root) == 1 and root[0].tag == W + "body")
    body = root[0]
    # Field boundaries and revision ranges can span paragraphs, including
    # paragraphs outside the selected scope. Refuse rather than infer state.
    forbidden = {W + t for t in (
        "fldSimple fldChar instrText delText ins del moveFrom moveTo "
        "cellIns cellDel cellMerge numberingChange altChunk subDoc"
    ).split()}
    for n in body.iter():
        require(n.tag not in forbidden and not n.tag.endswith(("Change", "RangeStart", "RangeEnd")),
                "Fields, revisions and range markup unsupported", refusal="fields_or_revisions")
    children(body, "p tbl sectPr")
    for item in body:
        if item.tag == W + "p" and intent["scope"] == "body":
            yield item
        elif item.tag == W + "tbl" and intent["scope"] == "tables":
            children(item, "tblPr tblGrid tr")
            for row in named(item, "tr"):
                children(row, "trPr tblPrEx tc")
                for cell in named(row, "tc"):
                    children(cell, "tcPr p")
                    yield from named(cell, "p")


def plan(root):
    # Each tuple is a non-overlapping source slice within one w:t. The
    # replacement belongs only to the node containing the first character.
    count = 0
    edits = {}
    needle, replacement = intent["find"], intent["replacement"]
    growth = 0
    for p in paragraphs(root):
        children(p, "pPr r")
        nodes = []
        for run in named(p, "r"):
            children(run, "rPr t")
            nodes.extend(t for t in named(run, "t") if t.text)
        for t in nodes:
            require(t.get(SPACE) == "preserve" or t.text == t.text.strip(" \t\r\n"),
                    "Ambiguous whitespace in selected scope", refusal="ambiguous_whitespace")
        source = "".join(t.text for t in nodes)
        cursor = base = index = 0
        while (pos := source.find(needle, cursor)) != -1:
            count += 1
            require(count <= 10000, "Match count limit", refusal="limit_exceeded")
            cursor = pos + len(needle)
            if needle == replacement:
                continue
            growth += len(escape(replacement).encode())
            require(growth <= 8 * MIB, "Replacement expansion limit", refusal="limit_exceeded")
            while base < cursor:
                t = nodes[index]
                stop = base + len(t.text)
                if stop > pos:
                    edits.setdefault(t, []).append((
                        max(pos - base, 0), min(cursor, stop) - base,
                        replacement if pos >= base else ""))
                if stop > cursor:
                    break
                index += 1
                base = stop
    if "expectedCount" in intent:
        require(count == intent["expectedCount"], "DOCX match count mismatch", refusal="count_mismatch")
    return count, edits


def opening(data, left, mid, t, value):
    head = data[left:mid]
    if value != value.strip(" \t\r\n") and t.get(SPACE) != "preserve":
        if SPACE in t.attrib:
            head, n = re.subn(rb"""xml:space\s*=\s*['"]default['"]""",
                              b'xml:space="preserve"', head)
            require(n == 1)
        else:
            head += b' xml:space="preserve"'
    return head + b">"


def render(data, locations, edits):
    stream = io.BytesIO()
    previous = 0
    for t, (left, mid, right) in locations.items():
        if t not in edits:
            continue
        chunks = []
        cursor = 0
        for start, stop, insert in edits[t]:
            chunks.extend((t.text[cursor:start], insert))
            cursor = stop
        value = "".join(chunks) + t.text[cursor:]
        stream.write(data[previous:left])
        stream.write(opening(data, left, mid, t, value))
        stream.write(escape(value).replace("\r", "&#13;").encode())
        previous = right
    stream.write(data[previous:])
    require(stream.tell() <= 8 * MIB, "Main document size limit", refusal="limit_exceeded")
    return stream.getvalue()


def check(parts, locations, edits):
    # Reopen, never call render, and independently walk candidate text nodes.
    # Compare every intervening byte (including closing tags and run properties).
    _, actual = package(inputs[1])
    message = "DOCX candidate differs outside permitted changes"
    require(parts.keys() == actual.keys() and all(
        parts[k] == actual[k] for k in parts if k != MAIN), message)
    old, new = parts[MAIN], actual[MAIN]
    _, candidate = parse(new, True)
    require(len(locations) == len(candidate), message)
    a = b = 0
    for t, other in zip(locations, candidate):
        if t not in edits:
            continue
        left, mid, right = locations[t]
        start, sep, stop = candidate[other]
        require(old[a:left] == new[b:start], message)
        # Reconstruct from the right, with untouched source offsets.
        pieces = []
        last = len(t.text)
        for lo, hi, insert in reversed(edits[t]):
            pieces.extend((t.text[hi:last], insert))
            last = lo
        expected = t.text[:last] + "".join(reversed(pieces))
        require((other.text or "") == expected and
                new[start:sep + 1] == opening(old, left, mid, t, expected), message)
        a, b = right, stop
    require(old[a:] == new[b:], message)
    return {"verified": True}


def read_body(root, selection):
    import json
    def direct(node, name):
        return [n for n in node if n.tag == W + name]

    def property_node(node, name):
        return next((n for props in direct(node, "pPr") for n in direct(props, name)), None)

    bodies = direct(root, "body")
    require(root.tag == W + "document" and len(bodies) == 1)
    blocks, hierarchy = [], []
    unsupported_content = False

    def text(node):
        return "".join((n.text or "") if n.tag == W + "t" else
                       "\u2011" if n.tag == W + "noBreakHyphen" else "\u00ad" if n.tag == W + "softHyphen" else
                       "\t" if n.tag == W + "tab" else "\n" if n.tag in (W+"br", W+"cr") else ""
                       for n in node.iter())

    revisions = tuple(W+x for x in ("moveFrom", "moveTo", "customXmlMoveFrom", "customXmlMoveTo"))
    for pos, node in enumerate(bodies[0], 1):
        if any(n.tag.startswith(revisions) for n in node.iter()):
            unsupported_content = True
            blocks.append({"position": pos, "kind": "unsupported"})
            continue
        block = {"position": pos}
        if node.tag == W + "sectPr":
            continue
        if any(n.tag in {W+x for x in ("drawing", "object", "ins", "del", "sdt", "fldChar",
                                       "fldSimple", "pict", "altChunk", "sym", "footnoteReference")}
               or not n.tag.startswith(W) for n in node.iter()):
            unsupported_content = True
        if node.tag == W + "p":
            block.update(kind="paragraph", text=text(node))
            style = property_node(node, "pStyle")
            outline = property_node(node, "outlineLvl")
            match = re.fullmatch(r"Heading ?([1-9])", style.get(W+"val", ""), re.I) if style is not None else None
            if outline is not None:
                value = outline.get(W+"val", "")
                require(re.fullmatch("[0-9]", value))
                level = int(value)+1
            else:
                level = int(match[1]) if match else 10
            if level < 10:
                while hierarchy and hierarchy[-1][0] >= level:
                    hierarchy.pop()
                block.update(kind="heading", level=level, ancestors=[x[1] for x in hierarchy])
                hierarchy.append((level, pos))
        elif node.tag == W+"tbl":
            rows = [["\n".join(text(p) for p in direct(c, "p")) for c in direct(r, "tc")]
                    for r in direct(node, "tr")]
            if len(list(node.iter(W+"tbl"))) != 1 or any(n.tag in (W+"vMerge", W+"gridSpan") for n in node.iter()):
                unsupported_content = True
            block.update(kind="table", rows=rows)
        else:
            unsupported_content = True
            block.update(kind="unsupported")
        blocks.append(block)

    action = selection["action"]
    if action == "outline":
        blocks = [b for b in blocks if b["kind"] == "heading"]
    elif action == "read_section":
        start = next((i for i,b in enumerate(blocks) if b["kind"] == "heading"
                      and b["position"] == selection["position"]), None)
        require(start is not None)
        end = next((j for j in range(start+1, len(blocks))
                    if blocks[j].get("level", 10) <= blocks[start]["level"]), len(blocks))
        blocks = blocks[start:end]
    else:
        require(action == "read_body")
    offset, limit = selection.get("offset", 0), selection.get("limit", 30)
    require(type(offset) is int and 0 <= offset <= len(blocks) and type(limit) is int and 1 <= limit <= 100)
    page, size = [], 0
    for b in blocks[offset:offset+limit]:
        length = len(json.dumps(b)) + 2
        if length > 12000:
            b = {k:v for k,v in b.items() if k not in ("text","rows")}
            b["omitted"] = "block_size_limit"
            length = len(json.dumps(b))+2
        if size + length > 12000:
            break
        size += length
        page.append(b)
    following = offset + len(page)
    return {"blocks": page, "truncated": following < len(blocks),
            "nextOffset": following if following < len(blocks) else None,
            "incomplete": unsupported_content or any("omitted" in b for b in page),
            "coverage": "Direct body only; explicit outline levels and Heading1-9 styles; no layout or linked content."}


def main():
    if intent.get("action") in ("read_body", "read_section", "outline"):
        require(not outputs and not verify and len(inputs) == 1)
        _, parts = package(inputs[0])
        return read_body(parse(parts[MAIN])[0], intent)
    validate()
    raw, parts = package(inputs[0])
    root, locations = parse(parts[MAIN], True)
    count, edits = plan(root)
    if verify:
        return check(parts, locations, edits)
    if outputs:
        if edits:
            parts[MAIN] = render(parts[MAIN], locations, edits)
            buffer = io.BytesIO()
            with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as archive:
                for name, content in parts.items():
                    archive.writestr(name, content)
            raw = buffer.getvalue()
            require(len(raw) <= 16 * MIB, "DOCX output size limit", refusal="limit_exceeded")
        with open(outputs[0], "wb") as stream:
            stream.write(raw)
    return {"scope": intent["scope"], "matchCount": count,
            "changed": bool(outputs and edits), "qualification": QUALIFICATION}


try:
    result = main()
except WordRefusal as refusal:
    # A declared output is mandatory. The collector checks and discards it.
    if outputs:
        import shutil
        shutil.copyfile(inputs[0], outputs[0])
    result = {"wordRefusal": refusal.args[0]}
except (KeyError, OSError, UnicodeError, expat.ExpatError, zipfile.BadZipFile):
    raise ValueError("Invalid DOCX package or request") from None
