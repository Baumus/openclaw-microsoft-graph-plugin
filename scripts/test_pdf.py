"""Synthetic fixtures only. Run python3 -B scripts/test_pdf.py."""
import json
from pathlib import Path
import runpy
import subprocess
import sys
import tempfile
import unittest
from unittest.mock import patch


ROOT = Path(__file__).resolve().parents[1]


def stream(data, attrs=b""):
    return b"<< " + attrs + b" /Length %d >>\nstream\n" % len(data) + data + b"\nendstream"


def fixture(path, pages, extra=b"", pixels=b"\0\xff\xff\0", side=2):
    kids = " ".join(f"{5 + i * 2} 0 R" for i in range(len(pages))).encode()
    objects = [
        b"<< /Type /Catalog /Pages 2 0 R " + extra + b" >>",
        b"<< /Type /Pages /Count %d /Kids [" % len(pages) + kids + b"] /MediaBox [0 0 300 300] >>",
        b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
        stream(pixels, b"/Type /XObject /Subtype /Image /ColorSpace /DeviceGray "
               b"/BitsPerComponent 8 /Width %d /Height %d" % (side, side)),
    ]
    for content, rotation in pages:
        image = b"/XObject << /Im 4 0 R >>" if b"/Im" in content else b""
        contents = b"/Contents %d 0 R" % (len(objects) + 2) if content else b""
        objects += [
            b"<< /Type /Page /Parent 2 0 R /Rotate %d " % rotation + contents
            + b" /Resources << /Font << /F 3 0 R >> " + image + b" >> >>",
            stream(content),
        ]
    pdf = b"%PDF-1.4\n"
    offsets = []
    for i, obj in enumerate(objects, 1):
        offsets.append(len(pdf))
        pdf += b"%d 0 obj\n" % i + obj + b"\nendobj\n"
    xref = len(pdf)
    size = len(objects) + 1
    pdf += b"xref\n0 %d\n0000000000 65535 f \n" % size
    pdf += b"".join(b"%010d 00000 n \n" % pos for pos in offsets)
    path.write_bytes(pdf + b"trailer\n<< /Size %d /Root 1 0 R >>\nstartxref\n%d\n%%%%EOF\n" % (size, xref))


def call(intent, paths, output=None, verify=False):
    scope = dict(inputs=list(map(str, paths)), outputs=[str(output)] if output else [],
                 intent=intent, verify=verify)
    return runpy.run_path(str(ROOT / "documents/pdf.py"), init_globals=scope)["result"]


READ = {"action": "extract_pdf"}
MERGE = {"action": "merge_pdf", "parts": [{"source": 2}, {"source": 1}]}
A = b"BT /F 12 Tf 10 260 Td (Alpha) Tj ET"
B = A.replace(b"Alpha", b"Bravo")
SCAN = b"q 300 0 0 300 0 0 cm /Im Do Q"


def mixed_fixture(path):
    # Rasterize first, then rebuild without any embedded text on the scan.
    fixture(path, [(b"BT /F 28 Tf 40 150 Td (ALPHA BRAVO) Tj ET", 0)])
    pgm = subprocess.check_output(["pdftoppm", "-singlefile", "-scale-to", "900", "-gray", path])
    pixels = pgm.split(b"\n", 3)[3]
    assert len(pixels) == 900 * 900
    fixture(path, [(A, 0), (SCAN, 0), (b"q Q", 0)], pixels=pixels, side=900)


class PdfTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory(dir=ROOT)
        self.addCleanup(tmp.cleanup)
        self.a, self.b, self.out = [Path(tmp.name, n + ".pdf") for n in "abo"]
        fixture(self.a, [(A, 0)])
        fixture(self.b, [(B, 90)])

    def test_mixed(self):
        columns = A + b" BT /F 12 Tf 200 260 Td (Right) Tj ET"
        table = columns + b" 0 245 300 40 re S 150 245 m 150 285 l S"
        fixture(self.a, [(c, 0) for c in [A, SCAN, b"q Q", table, columns, b"0 0 50 50 re f"]])
        before = self.a.read_bytes()
        original = subprocess.Popen

        def no_ocr(args, **kw):
            if args[0] == "tesseract":
                raise FileNotFoundError()
            self.assertIn(args[0], ("pdftotext", "qpdf", "pdftoppm"))
            return original(args, **kw)

        with patch("subprocess.Popen", no_ocr):
            answer = call(READ, [self.a])
        rows = answer["pages"]
        self.assertEqual([r["status"] for r in rows],
                         ["text", "possible_scan", "blank", "text", "text", "unresolved"])
        self.assertIn("unavailable", rows[1]["gap"])
        self.assertEqual(rows[0]["text"], "Alpha")
        self.assertIn("table structure", answer["qualification"])
        self.assertIn("columns", answer["qualification"])
        self.assertEqual(answer["coverage"], dict(selected=6, withText=3, blank=1, partial=True))
        self.assertEqual(self.a.read_bytes(), before)
        self.assertEqual(len(list(self.a.parent.iterdir())), 2)
        selected = call(dict(READ, ranges=[dict(start=2, end=3)]), [self.a])
        self.assertEqual([r["page"] for r in selected["pages"]], [2, 3])
        self.assertEqual(selected["pages"][0]["method"], "local_ocr")

    def test_legible_scan(self):
        mixed_fixture(self.a)
        embedded = subprocess.check_output(["pdftotext", "-f", "2", "-l", "2", self.a, "-"])
        self.assertFalse(embedded.strip())
        answer = call(READ, [self.a])
        scan = answer["pages"][1]
        self.assertEqual(scan["method"], "local_ocr")
        self.assertEqual(scan["status"], "possible_scan")
        self.assertEqual(scan["gap"], "ocr_uncertain")
        self.assertIn("ALPHA BRAVO", " ".join(scan["text"].upper().split()))
        self.assertEqual(answer["coverage"], dict(selected=3, withText=2, blank=1, partial=True))

    def test_truncation(self):
        fixture(self.a, [(A, 0)] * 32)
        original = subprocess.Popen

        def large(args, **kw):
            if args[0] == "pdftotext":
                return original(["printf", "%s", "ä" * 10000], **kw)
            return original(args, **kw)

        with patch("subprocess.Popen", large):
            answer = call(READ, [self.a])
        self.assertTrue(answer["coverage"]["partial"])
        self.assertTrue(all(r["truncated"] for r in answer["pages"]))
        self.assertLessEqual(len(json.dumps(answer, ensure_ascii=False, separators=(",", ":")).encode()), 16384)

    def test_verified_order(self):
        paths = [self.a, self.b]
        originals = [p.read_bytes() for p in paths]
        answer = call(MERGE, paths, self.out)
        self.assertTrue(answer["changed"])
        self.assertEqual(answer["pageMap"], [dict(source=2, page=1, output=1),
                                              dict(source=1, page=1, output=2)])
        scope = dict(intent=MERGE, inputs=list(map(str, paths + [self.out])), outputs=[], verify=True)
        check = subprocess.check_output(
            [sys.executable, "-IB", "-c",
             "import json,runpy,sys; print(json.dumps(runpy.run_path("
             "'documents/pdf.py', init_globals=json.load(sys.stdin))['result']))"],
            input=json.dumps(scope).encode(), cwd=ROOT)
        self.assertEqual(json.loads(check), {"verified": True})
        self.assertEqual([p.read_bytes() for p in paths], originals)
        text = subprocess.check_output(["pdftotext", str(self.out), "-"]).split()
        self.assertEqual(text, [b"Bravo", b"Alpha"])
        for pages in [[(B, 0), (A, 0)], [(B, 90)], [(A, 90), (B, 0)]]:
            fixture(self.out, pages)
            with self.assertRaises(ValueError):
                call(MERGE, paths + [self.out], verify=True)

    def test_equal_length_and_repeated_interval(self):
        fixture(self.b, [(B, 0)])
        self.assertEqual(self.a.stat().st_size, self.b.stat().st_size)
        call(MERGE, [self.a, self.b], self.out)
        with self.assertRaises(ValueError):
            call(MERGE, [self.b, self.a, self.out], verify=True)
        self.out.unlink()
        fixture(self.a, [(A, 0), (B, 0)])
        part = dict(source=1, start=2, end=2)
        plan = dict(MERGE, parts=[part, part])
        call(plan, [self.a], self.out)
        self.assertTrue(call(plan, [self.a, self.out], verify=True)["verified"])

    def test_render_difference(self):
        paths = [self.a, self.b]
        call(MERGE, paths, self.out)
        self.assertTrue(call(MERGE, paths + [self.out], verify=True)["verified"])
        original = subprocess.Popen
        substituted = []

        def different_pixels(args, **kw):
            # Leave qpdf's graph unchanged; render Alpha instead of rotated Bravo.
            if args[0] == "pdftoppm" and args[-1] == str(self.out):
                substituted.append(args[args.index("-f") + 1])
                args = [*args[:-1], str(self.a)]
            return original(args, **kw)

        with patch("subprocess.Popen", different_pixels), self.assertRaises(ValueError):
            call(MERGE, paths + [self.out], verify=True)
        self.assertEqual(substituted, ["1"])

    def test_hidden_difference(self):
        # Same pixels, changed content stream. Rendering alone would accept.
        fixture(self.a, [(A + b"\n%original", 0)])
        fixture(self.b, [(B, 0)])
        call(MERGE, [self.a, self.b], self.out)
        fixture(self.a, [(A + b"\n%modified", 0)])
        with self.assertRaises(ValueError):
            call(MERGE, [self.a, self.b, self.out], verify=True)

    def test_refusals(self):
        for start, end in [(0, 1), (1, 2), (True, 1), (2, 1)]:
            with self.assertRaises(ValueError):
                call(dict(READ, ranges=[dict(start=start, end=end)]), [self.a])
        for extra in [b"/AcroForm << /Fields [] >>", b"/Perms << /DocMDP << /Type /Sig >> >>"]:
            fixture(self.b, [(B, 0)], extra)
            with self.assertRaises(ValueError):
                call(MERGE, [self.a, self.b], self.out)
        subprocess.run(["qpdf", "--encrypt", "", "owner", "256", "--", self.a, self.b], check=True)
        with self.assertRaises(ValueError):
            call(MERGE, [self.a, self.b], self.out)
        fixture(self.b, [(B, 0)] * 128)
        with self.assertRaises(ValueError):
            call(MERGE, [self.a, self.b], self.out)
        self.assertFalse(self.out.exists())
        fixture(self.b, [(B, 0)])
        self.out.write_bytes(b"occupied")
        with self.assertRaises(ValueError):
            call(MERGE, [self.a, self.b], self.out)
        self.assertEqual(self.out.read_bytes(), b"occupied")


if __name__ == "__main__":
    unittest.main()
