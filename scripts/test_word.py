"""Synthetic fixtures only. Run python3 -B scripts/test_word.py from repo root."""
import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from zipfile import ZipFile, ZIP_DEFLATED

ROOT = Path(__file__).resolve().parents[1]
SCRIPT = ROOT / "documents/word.py"
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PR = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
MAIN = "word/document.xml"
BODY = ('<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>prefix{{</w:t></w:r>'
        '<w:r><w:rPr><w:i/></w:rPr><w:t>x}}tail</w:t></w:r></w:p>')
TABLE = ('<w:tbl><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr>'
         '<w:tc><w:p><w:r><w:t>{{x}}{{x}}</w:t></w:r></w:p></w:tc></w:tr></w:tbl>')
REQUEST = dict(action="replace_text", scope="body", find="{{x}}", replacement=" &<é> ",
               expectedCount=1)


def pack(path, parts):
    with ZipFile(path, "w", ZIP_DEFLATED) as z:
        for name, value in parts.items():
            z.writestr(name, value)


def unpack(path):
    with ZipFile(path) as z:
        return {name: z.read(name) for name in z.namelist()}


def fixture(path, body=BODY):
    parts = {MAIN: f'<w:document xmlns:w="{W}" xmlns:r="{R}"><w:body>' + body + TABLE +
             '<w:sectPr><w:headerReference w:type="default" r:id="header"/>'
             '<w:footerReference w:type="default" r:id="footer"/></w:sectPr>'
             '</w:body></w:document>',
             "_rels/.rels": f'<Relationships xmlns="{PR}"><Relationship Id="doc" '
             f'Type="{R}/officeDocument" Target="{MAIN}"/></Relationships>',
             "word/styles.xml": f'<w:styles xmlns:w="{W}"/>'}
    rels = f'<Relationships xmlns="{PR}">'
    types = (f'<Types xmlns="{CT}"><Default Extension="rels" '
             'ContentType="application/vnd.openxmlformats-package.relationships+xml"/>')
    for kind, tag in (("header", "hdr"), ("footer", "ftr")):
        parts[f"word/{kind}.xml"] = f'<w:{tag} xmlns:w="{W}">{BODY}</w:{tag}>'
    for kind in ("header", "footer", "styles", "document"):
        if kind != "document":
            rels += f'<Relationship Id="{kind}" Type="{R}/{kind}" Target="{kind}.xml"/>'
        suffix = kind if kind != "document" else "document.main"
        types += (f'<Override PartName="/word/{kind}.xml" ContentType="application/vnd.'
                  f'openxmlformats-officedocument.wordprocessingml.{suffix}+xml"/>')
    parts["word/_rels/document.xml.rels"] = rels + "</Relationships>"
    parts["[Content_Types].xml"] = types + "</Types>"
    pack(path, parts)


class Word(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory(dir=ROOT / "scripts")
        self.addCleanup(tmp.cleanup)
        self.src, self.out = (Path(tmp.name) / n for n in ("in.docx", "out.docx"))
        fixture(self.src)
        self.initial = self.src.read_bytes()

    def invoke(self, mode="write", req=REQUEST, error=None):
        data = dict(inputs=[str(self.src)] + ([str(self.out)] if mode == "verify" else []),
                    outputs=[str(self.out)] if mode == "write" else [],
                    intent=req, verify=mode == "verify")
        code = ("import json,sys; scope=json.load(sys.stdin); "
                "exec(open(sys.argv[1], encoding='utf8').read(),scope); "
                "print(json.dumps(scope['result']))")
        p = subprocess.run([sys.executable, "-IB", "-c", code, SCRIPT],
                           input=json.dumps(data), text=True, capture_output=True, timeout=10)
        if error:
            self.assertNotEqual(p.returncode, 0)
            self.assertIn(error, p.stderr)
            self.assertNotIn("prefix", p.stderr)
            return
        self.assertEqual(p.returncode, 0, p.stderr)
        self.assertLess(len(p.stdout.encode()), 16384)
        return json.loads(p.stdout)

    def test_split_body(self):
        read = self.invoke("read", {k: v for k, v in REQUEST.items() if k != "expectedCount"})
        self.assertEqual((read["scope"], read["matchCount"], read["changed"]), ("body", 1, False))
        self.assertFalse(self.out.exists())
        self.assertTrue(self.invoke()["changed"])
        expected = unpack(self.src)
        expected[MAIN] = expected[MAIN].replace(
            b"<w:t>prefix{{", '<w:t xml:space="preserve">prefix &amp;&lt;é&gt; '.encode()
        ).replace(b"x}}tail", b"tail")
        self.assertEqual(unpack(self.out), expected)
        self.assertEqual(self.invoke("verify"), {"verified": True})
        self.assertEqual(self.src.read_bytes(), self.initial)

    def test_tables_multiple_and_deletion(self):
        req = dict(REQUEST, scope="tables", expectedCount=2, replacement="")
        self.assertEqual(self.invoke(req=req)["matchCount"], 2)
        expected = unpack(self.src)
        expected[MAIN] = expected[MAIN].replace(b"{{x}}{{x}}", b"")
        self.assertEqual(unpack(self.out), expected)
        self.assertTrue(self.invoke("verify", req)["verified"])

    def test_noop(self):
        for req in (dict(REQUEST, find="absent", expectedCount=0),
                    dict(REQUEST, replacement="{{x}}")):
            self.assertFalse(self.invoke(req=req)["changed"])
            self.assertEqual(self.out.read_bytes(), self.initial)
            self.assertTrue(self.invoke("verify", req)["verified"])

    def test_reject_before_output(self):
        for patch in (dict(scope="all"), dict(expectedCount=False), dict(find=""),
                      dict(action="read"), dict(extra=True),
                      dict(replacement="\n"), dict(expectedCount=None)):
            self.invoke(req=dict(REQUEST, **patch), error="ValueError")
            self.assertFalse(self.out.exists())
        self.assertEqual(self.src.read_bytes(), self.initial)

    def refusal(self, code, req=REQUEST):
        before = self.src.read_bytes()
        self.assertEqual(self.invoke(req=req), {"wordRefusal": code})
        self.assertEqual(self.out.read_bytes(), before)
        self.assertEqual(self.src.read_bytes(), before)
        self.out.unlink()

    def test_refusals(self):
        self.refusal("count_mismatch", dict(REQUEST, expectedCount=2))
        self.refusal("count_mismatch", dict(REQUEST, find="private"))
        fixture(self.src, BODY.replace("prefix", " prefix"))
        self.refusal("ambiguous_whitespace")
        fixture(self.src, BODY.replace("prefix", "x" * 10001))
        self.refusal("limit_exceeded", dict(REQUEST, find="x"))

    def test_unsupported(self):
        for mark in ("fldChar", "ins", "del", "fldSimple", "instrText", "rPrChange",
                     "tab", "drawing"):
            fixture(self.src, BODY.replace("<w:r>", f"<w:r><w:{mark}/>"))
            code = "unsupported_structure" if mark in ("tab", "drawing") else "fields_or_revisions"
            self.refusal(code)
            req = {k: v for k, v in REQUEST.items() if k != "expectedCount"}
            self.assertEqual(self.invoke("read", req), {"wordRefusal": code})
            self.assertFalse(self.out.exists())

    def test_boundaries_and_empty_middle_run(self):
        fragment = ('<w:p><w:r><w:t>{{</w:t><w:t/></w:r><w:r><w:t>x</w:t></w:r>'
                    '<w:r><w:t>}}{{x}}</w:t></w:r></w:p>')
        # First match spans three runs, second starts in the last run.
        # Another occurrence across a paragraph boundary is not a match.
        boundary = '<w:p><w:r><w:t>{{</w:t></w:r></w:p><w:p><w:r><w:t>x}}</w:t></w:r></w:p>'
        fixture(self.src, fragment + boundary)
        req = dict(REQUEST, expectedCount=2, replacement="Z")
        self.invoke(req=req)
        expected = unpack(self.src)
        changed = ('<w:p><w:r><w:t>Z</w:t><w:t/></w:r><w:r><w:t></w:t></w:r>'
                   '<w:r><w:t>Z</w:t></w:r></w:p>')
        expected[MAIN] = expected[MAIN].replace(fragment.encode(), changed.encode())
        self.assertEqual(unpack(self.out), expected)
        self.assertTrue(self.invoke("verify", req)["verified"])

    def test_package_guards(self):
        initial = unpack(self.src)
        for key, value in (("word/vbaProject.bin", b"fixture"),
                           ("_xmlsignatures/sig1.xml", b"fixture"),
                           (MAIN, b'<!DOCTYPE document>' + initial[MAIN]),
                           ("word/settings.xml", f'<w:settings xmlns:w="{W}">'
                            '<w:trackRevisions/></w:settings>')):
            pack(self.src, {**initial, key: value})
            if key != MAIN:
                self.refusal("protected_or_tracked" if key == "word/settings.xml" else "unsupported_fidelity")
                continue
            self.invoke(error="ValueError")
            self.assertFalse(self.out.exists())

    def test_tampering(self):
        self.invoke()
        original = unpack(self.out)
        for key, before, after in (
            (MAIN, b"tail", b"oops"), (MAIN, b"&amp;", b"oops"),
            (MAIN, b"w:b/", b"w:i/"), (MAIN, b"3000", b"2000"),
            ("word/styles.xml", b"/>", b" />"),
            ("word/header.xml", b"tail", b"oops"),
            ("word/_rels/document.xml.rels", b"footer.xml", b"header.xml"),
        ):
            parts = original.copy()
            self.assertIn(before, parts[key])
            parts[key] = parts[key].replace(before, after)
            pack(self.out, parts)
            self.invoke("verify", error="ValueError")
        pack(self.out, original)
        self.invoke("verify", dict(REQUEST, expectedCount=0), error="count mismatch")


if __name__ == "__main__":
    unittest.main()
