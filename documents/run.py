"""One-shot document protocol. Isolation is the caller's container, not exec()."""
import base64
import csv
import hashlib
import io
import json
import math
import os
from pathlib import Path
import re
import resource
import stat
import subprocess
import sys
import tempfile
import zipfile

MIB = 1024 * 1024
MAX_FILE = 16 * MIB
NAME = re.compile(r"[A-Za-z0-9][A-Za-z0-9_-]{0,62}\.[a-z0-9]{1,6}")


def require(condition):
    if not condition:
        raise ValueError()


def check_limits():
    require(sys.flags.isolated)
    require(os.getuid() == os.getgid() == 1000)
    require(os.environ["HOME"] == "/tmp" and os.environ["OPENBLAS_NUM_THREADS"] == "1")
    require(os.statvfs("/").f_flag & os.ST_RDONLY)
    require(os.listdir("/sys/class/net") == ["lo"])
    status = dict(line.split(":", 1) for line in Path("/proc/self/status").read_text().splitlines())
    require(int(status["NoNewPrivs"]) == 1 and int(status["Seccomp"]) == 2)
    require(all(int(status[k], 16) == 0 for k in ("CapEff", "CapPrm", "CapInh", "CapBnd", "CapAmb")))
    require(resource.getrlimit(resource.RLIMIT_FSIZE) == (32 * MIB, 32 * MIB))
    tmp = os.statvfs("/tmp")
    require(tmp.f_blocks * tmp.f_frsize == 256 * MIB)
    require(stat.S_IMODE(os.stat("/tmp").st_mode) == 0o1777)
    mounts = [line.split() for line in Path("/proc/mounts").read_text().splitlines()]
    require(any(m[1:3] == ["/tmp", "tmpfs"] and
                {"rw", "nodev", "noexec", "nosuid"} <= set(m[3].split(",")) for m in mounts))
    cg = Path("/sys/fs/cgroup")
    require(int((cg / "pids.max").read_text()) == 96)
    require(int((cg / "memory.max").read_text()) == 1024 * MIB)
    require(int((cg / "memory.swap.max").read_text()) == 0)
    quota, period = map(int, (cg / "cpu.max").read_text().split())
    require(quota == period > 0)


def unique(pairs):
    obj = dict(pairs)
    require(len(obj) == len(pairs))
    return obj


def number(s):
    n = float(s)
    require(math.isfinite(n))
    return n


def parse(data):
    return json.loads(data, object_pairs_hook=unique, parse_float=number, parse_constant=number)


def serialize(value):
    return json.dumps(value, separators=(",", ":"), ensure_ascii=False, allow_nan=False).encode()


def paths(items, root, limit):
    require(type(items) is list and len(items) <= limit)
    root.mkdir()
    names = [entry["name"] for entry in items]
    require(len(set(names)) == len(names) and all(NAME.fullmatch(n) for n in names))
    return [str(root / name) for name in names]


def materialize(files, names):
    require(type(files) is list and len(files) == len(names))
    size = 0
    for encoded, path in zip(files, names):
        data = base64.b64decode(encoded, validate=True)
        size += len(data)
        require(len(data) <= MAX_FILE and size <= 24 * MIB)
        require(base64.b64encode(data).decode() == encoded)
        Path(path).write_bytes(data)


def collect(names):
    files = []
    size = 0
    for name in names:
        with os.fdopen(os.open(name, os.O_RDONLY | os.O_NONBLOCK | os.O_NOFOLLOW), "rb") as f:
            info = os.fstat(f.fileno())
            require(stat.S_ISREG(info.st_mode) and info.st_nlink == 1)
            data = f.read(MAX_FILE + 1)
        size += len(data)
        require(len(data) <= MAX_FILE and size <= 24 * MIB)
        files.append(base64.b64encode(data).decode())
    return files


def office(source, fmt):
    """Convert to a private intermediate. Never use an existing office profile."""
    root = Path(tempfile.mkdtemp(dir="/tmp"))
    profile = root / "profile"
    (profile / "user").mkdir(parents=True)
    (profile / "user/registrymodifications.xcu").write_text("""
<oor:items xmlns:oor="http://openoffice.org/2001/registry">
<item oor:path="/org.openoffice.Office.Common/Security/Scripting">
<prop oor:name="DisableMacrosExecution" oor:op="fuse"><value>true</value></prop>
<prop oor:name="MacroSecurityLevel" oor:op="fuse"><value>3</value></prop>
<prop oor:name="BlockUntrustedRefererLinks" oor:op="fuse"><value>true</value></prop>
</item>
<item oor:path="/org.openoffice.Office.Calc/Content/Update">
<prop oor:name="Link" oor:op="fuse"><value>1</value></prop>
</item>
<item oor:path="/org.openoffice.Office.Writer/Content/Update">
<prop oor:name="Link" oor:op="fuse"><value>0</value></prop>
<prop oor:name="Field" oor:op="fuse"><value>false</value></prop>
<prop oor:name="Chart" oor:op="fuse"><value>false</value></prop>
</item></oor:items>""")
    subprocess.run(["/usr/bin/libreoffice", "-env:UserInstallation=" + profile.as_uri(),
                    "--headless", "--norestore", "--nodefault", "--nofirststartwizard",
                    "--convert-to", fmt, "--outdir", str(root), str(Path(source).absolute())],
                   stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                   check=True, timeout=30)
    path = root / (Path(source).stem + "." + fmt.split(":")[0])
    require(path.is_file() and path.stat().st_size > 0)
    return str(path)


def xml(data):
    from defusedxml.ElementTree import fromstring
    return fromstring(data, forbid_dtd=True)


MAIN = {"xl": "xl/workbook.xml", "word": "word/document.xml", "ppt": "ppt/presentation.xml"}
OOXML = {}
for group, kind, regular, macro in (
    ("xl", "spreadsheetml", "xlsx xltx", "xlsm xltm"),
    ("word", "wordprocessingml", "docx dotx", "docm dotm"),
    ("ppt", "presentationml", "pptx potx ppsx", "pptm potm ppsm"),
):
    names = {"xl": "sheet", "word": "document", "ppt": "presentation"}
    for index, (normal, enabled) in enumerate(zip(regular.split(), macro.split())):
        label = (names[group], "template", "slideshow")[index]
        prefix = "application/vnd."
        OOXML[normal] = (group, prefix + "openxmlformats-officedocument." + kind + "." + label + ".main+xml")
        suffix = ".macroEnabledTemplate.main+xml" if enabled == "dotm" else ".macroEnabled.main+xml"
        OOXML[enabled] = (group, prefix + "ms-" + group.replace("xl", "excel").replace("ppt", "powerpoint")
                          + "." + label + suffix)

ODF = {"ods": "spreadsheet", "odt": "text", "odp": "presentation", "odg": "graphics",
       "ots": "spreadsheet-template", "ott": "text-template", "otp": "presentation-template",
       "otg": "graphics-template"}
LEGACY = {"xls": "Workbook", "xlt": "Workbook", "doc": "WordDocument", "dot": "WordDocument",
          "ppt": "PowerPoint Document", "pot": "PowerPoint Document", "pps": "PowerPoint Document"}
IMAGES = {"jpg": "JPEG", "jpeg": "JPEG", "png": "PNG", "webp": "WEBP", "gif": "GIF",
          "tif": "TIFF", "tiff": "TIFF", "bmp": "BMP"}
SHEET = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
WORD = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
DRAW = "{http://schemas.openxmlformats.org/drawingml/2006/main}"


def package(path):
    archive = zipfile.ZipFile(path)
    entries = archive.infolist()
    require(len(entries) <= 4096 and sum(e.file_size for e in entries) <= 96 * MIB)
    require(len({e.filename.casefold() for e in entries}) == len(entries))
    for e in entries:
        require(not e.filename.startswith("/") and "\\" not in e.filename and
                ".." not in e.filename.split("/") and e.file_size <= 48 * MIB)
        data = archive.read(e)
        if e.filename.lower().endswith((".xml", ".rels")):
            xml(data)
    return archive


def reopen_ooxml(z, ext):
    group, expected = OOXML[ext]
    ct = xml(z.read("[Content_Types].xml"))
    root = MAIN[group]
    require([e.get("ContentType") for e in ct if e.get("PartName") == "/" + root] == [expected])
    rels = xml(z.read("_rels/.rels"))
    require([e.get("Target", "").lstrip("/") for e in rels
             if e.get("Type", "").endswith("/officeDocument")] == [root])
    if any("vba" in name.lower() for name in z.namelist()):
        require(ext.endswith("m"))
    if group == "xl":
        from openpyxl import load_workbook
        wb = load_workbook(z.filename, data_only=False)
        require(wb.sheetnames)
        wb.close()
    else:
        # python-docx / python-pptx gate on the ordinary main content type.
        # Change only that declaration in a disposable copy for templates/macros.
        import xml.etree.ElementTree as ET
        normal = "docx" if group == "word" else "pptx"
        for e in ct:
            if e.get("PartName") == "/" + root:
                e.set("ContentType", OOXML[normal][1])
        tmp = io.BytesIO()
        with zipfile.ZipFile(tmp, "w") as copy:
            for name in z.namelist():
                copy.writestr(name, ET.tostring(ct) if name == "[Content_Types].xml" else z.read(name))
        tmp.seek(0)
        if group == "word":
            import docx
            require(docx.Document(tmp).element.body is not None)
        else:
            import pptx
            for slide in pptx.Presentation(tmp).slides:
                len(slide.shapes)


def fingerprint(z, ext):
    """Permit changes to existing scalar values/text only; retain the rest."""
    from lxml import etree

    # Preflight already rejected DTDs. Preserve namespace bindings, comments
    # and processing instructions when comparing editable XML parts.
    parser = etree.XMLParser(resolve_entities=False, no_network=True)
    parts = {}
    for name in z.namelist():
        data = z.read(name)
        if name == "docProps/core.xml":
            tree = etree.fromstring(data, parser)
            for node in tree.findall("{http://purl.org/dc/terms/}modified"):
                node.text = None
            data = etree.tostring(tree)
        elif re.fullmatch(r"xl/worksheets/sheet[0-9]+\.xml", name) and OOXML[ext][0] == "xl":
            tree = etree.fromstring(data, parser)
            for cell in tree.iter(SHEET + "c"):
                if cell.find(SHEET + "f") is None:
                    if cell.get("t", "n") in ("n", "d", "b", "str"):
                        value = cell.find(SHEET + "v")
                        if value is not None and value.text:
                            value.text = "#"
                    for text in cell.findall(SHEET + "is/" + SHEET + "t"):
                        if text.text:
                            text.text = "#"
            data = etree.tostring(tree)
        elif name == "word/document.xml" or re.fullmatch(r"ppt/slides/slide[0-9]+\.xml", name):
            tree = etree.fromstring(data, parser)
            for text in tree.iter((WORD if name.startswith("word/") else DRAW) + "t"):
                if text.text:
                    text.text = "#"
            data = etree.tostring(tree)
        parts[name] = hashlib.sha256(data).digest()
    return parts


def validate(path, original=None):
    ext = path.suffix[1:]
    if original is not None:
        require(original.suffix == path.suffix and ext in OOXML)
    if ext in OOXML:
        with package(path) as z:
            reopen_ooxml(z, ext)
            if original is not None:
                with package(original) as before:
                    reopen_ooxml(before, ext)
                    require(fingerprint(z, ext) == fingerprint(before, ext))
                    if any("signature" in name.lower() for name in z.namelist()):
                        require(path.read_bytes() == original.read_bytes())
            else:
                require(not any("vba" in n.lower() for n in z.namelist()))
                require(b"vbaproject" not in z.read("[Content_Types].xml").lower())
    elif ext in ODF:
        with package(path) as z:
            require(z.read("mimetype").decode() == "application/vnd.oasis.opendocument." + ODF[ext])
            ns = "{urn:oasis:names:tc:opendocument:xmlns:office:1.0}"
            content = xml(z.read("content.xml"))
            kind = ODF[ext].split("-")[0].replace("graphics", "drawing")
            require(content.tag == ns + "document-content" and
                    content.find(ns + "body/" + ns + kind) is not None)
            require("META-INF/manifest.xml" in z.namelist())
    elif ext in LEGACY:
        import olefile
        with olefile.OleFileIO(str(path)) as ole:
            require(ole.exists(LEGACY[ext]))
            require(not any("vba" in part.lower() for stream in ole.listdir() for part in stream))
        validate(Path(office(path, "pdf")))
    elif ext == "pdf":
        import pikepdf
        with pikepdf.open(path, attempt_recovery=False) as doc:
            require(not doc.is_encrypted and len(doc.pages) and not doc.check())
    elif ext in IMAGES:
        from PIL import Image
        with Image.open(path, formats=[IMAGES[ext]]) as image:
            image.verify()
        with Image.open(path, formats=[IMAGES[ext]]) as image:
            pixels = 0
            for index in range(image.n_frames if hasattr(image, "n_frames") else 1):
                image.seek(index)
                pixels += image.width * image.height
                require(pixels <= 40_000_000)
                image.load()
    elif ext == "xml":
        xml(path.read_bytes())
    else:
        require(ext in ("txt", "json", "csv", "tsv"))
        text = path.read_bytes().decode("utf-8-sig")
        require("\0" not in text)
        if ext == "json":
            parse(text)
        if ext in ("csv", "tsv"):
            rows = csv.reader(io.StringIO(text, newline=""), delimiter="," if ext == "csv" else "\t",
                              strict=True)
            width = len(next(rows))
            require(width > 0 and all(len(row) == width for row in rows))


def main():
    check_limits()
    mode, = sys.argv[1:]
    require(mode in ("run", "validate"))
    raw = sys.stdin.buffer.read(66 * MIB + 1)
    require(len(raw) <= 66 * MIB)
    request = parse(raw.decode("utf-8"))
    del raw
    require(set(request) == {"inputs", "outputs", "code" if mode == "run" else "files"})
    root = Path(tempfile.mkdtemp(dir="/tmp"))
    inputs = paths(request["inputs"], root / "in", 12)
    outputs = paths(request["outputs"], root / "out", 8)
    require(all(set(i) == {"name", "data"} for i in request["inputs"]))
    materialize([i["data"] for i in request.pop("inputs")], inputs)
    for item in request["outputs"]:
        require(set(item) <= {"name", "preserveFrom"})
        if "preserveFrom" in item:
            i = item["preserveFrom"]
            require(type(i) is int and 0 <= i < len(inputs))
    if mode == "run":
        code = request["code"]
        require(type(code) is str and len(code.encode()) <= 32768)
        scope = {"inputs": inputs.copy(), "outputs": outputs.copy(), "result": None,
                 "office": office, "__name__": "__main__"}
        exec(code, scope)
        require(len(serialize(scope["result"])) <= 16384)
        return {"files": collect(outputs), "result": scope["result"]}
    materialize(request.pop("files"), outputs)
    digests = []
    for item, name in zip(request["outputs"], outputs):
        original = Path(inputs[item["preserveFrom"]]) if "preserveFrom" in item else None
        validate(Path(name), original)
        digests.append(hashlib.sha256(Path(name).read_bytes()).hexdigest())
    return {"ok": True, "sha256": digests}


if __name__ == "__main__":
    channel = os.dup(1)
    with open(os.devnull, "wb") as null:
        os.dup2(null.fileno(), 1)
        os.dup2(null.fileno(), 2)
    try:
        with os.fdopen(channel, "wb") as stream:
            stream.write(serialize(main()))
    except BaseException:
        os._exit(1)
