"""T08: readable XLSX candidates are not proof of a safe edit."""
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory

import test_excel as x


class Preservation(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.source = Path(tmp.name) / "source.xlsx"
        self.output = Path(tmp.name) / "candidate.xlsx"
        x.save(self.source, x.fixture())
        self.run_excel(x.SET, [self.source], [self.output])
        self.assertEqual(self.verify(), {"verified": True})
        self.parts = x.load(self.output)

    @staticmethod
    def run_excel(intent, inputs, outputs, verify=False):
        scope = dict(intent=intent, inputs=list(map(str, inputs)),
                     outputs=list(map(str, outputs)), verify=verify)
        exec(x.CODE, scope)
        return scope["result"]

    def verify(self):
        return self.run_excel(x.SET, [self.source, self.output], [], True)

    def reject(self, reason, status="Paid"):
        x.save(self.output, self.parts)
        # Reopen through the actual reader before exercising the pre-upload gate.
        read = self.run_excel(x.READ, [self.output], [])
        self.assertEqual(read["cells"][0]["value"], status)
        with self.assertRaisesRegex(ValueError, reason):
            self.verify()

    def test_wrong_record(self):
        self.parts[x.SH] = self.parts[x.SH].replace(b"Paid", b"Open").replace(b"Closed", b"Paid")
        self.reject("wrong cell value", "Open")

    def test_lost_formula_with_cached_value_intact(self):
        self.parts[x.OTHER] = self.parts[x.OTHER].replace(b"<f>1+1</f>", b"")
        self.reject("unrelated package change")

    def test_changed_number_format(self):
        styles = "xl/styles.xml"
        self.parts[styles] = self.parts[styles].replace(b'numFmtId="14"', b'numFmtId="10"')
        self.reject("unrelated package change")

    def test_missing_sheet_without_dangling_references(self):
        del self.parts[x.OTHER]
        self.parts[x.BOOK] = self.parts[x.BOOK].replace(b'<sheet name="Notes" sheetId="1" r:id="r1"/>', b"")
        rel = "xl/_rels/workbook.xml.rels"
        self.parts[rel] = self.parts[rel].replace(
            f'<Relationship Id="r1" Type="{x.R}/worksheet" Target="worksheets/sheet1.xml"/>'.encode(), b"")
        types = "[Content_Types].xml"
        self.parts[types] = self.parts[types].replace(
            b'<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>', b"")
        self.reject("package parts differ")

    def test_missing_drawing(self):
        # A lossy writer stripped the drawing. The original is readable but
        # unqualified for writes, even when the candidate has the correct edit.
        source = x.fixture()
        source[x.OTHER] = source[x.OTHER].replace(
            "</worksheet>", f'<drawing xmlns:r="{x.R}" r:id="r1"/></worksheet>')
        source["xl/worksheets/_rels/sheet1.xml.rels"] = x.rels(("drawing", "../drawings/drawing1.xml"))
        source["xl/drawings/drawing1.xml"] = '<wsDr xmlns="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"/>'
        source["[Content_Types].xml"] = source["[Content_Types].xml"].replace(
            "</Types>", '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>')
        x.save(self.source, source)
        self.assertEqual(self.run_excel(x.READ, [self.source], [])["cells"][0]["value"], "Open")
        self.reject("active or unsupported workbook content")


if __name__ == "__main__":
    unittest.main()
