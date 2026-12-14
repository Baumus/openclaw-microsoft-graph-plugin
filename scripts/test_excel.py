"""Synthetic XLSX contract tests. No network, provider, or installation required."""
from pathlib import Path
from tempfile import TemporaryDirectory
import json
import unittest
import xml.etree.ElementTree as ET
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parents[1]
SCRIPT = (ROOT / "documents/excel.py").read_bytes()
CODE = compile(SCRIPT, "documents/excel.py", "exec")
NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
S = "{" + NS + "}"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
SH = "xl/worksheets/sheet2.xml"
TAB = "xl/tables/table1.xml"
BOOK = "xl/workbook.xml"
OTHER = "xl/worksheets/sheet1.xml"


def rels(*items):
    return '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + ''.join(
        f'<Relationship Id="r{i}" Type="{R}/{kind}" Target="{path}"/>'
        for i, (kind, path) in enumerate(items, 1)) + '</Relationships>'


def text(s):
    return dict(type="text", value=s)


def inline(address, value):
    return f'<c r="{address}" t="inlineStr"><is><t>{value}</t></is></c>'


def fixture(reverse=False, epoch=False):
    names = ["Status", "ID"] if reverse else ["ID", "Status"]
    records = [["0017", "Open"], ["0018", "Closed"]]
    if reverse:
        records = [row[::-1] for row in records[::-1]]
    rows = ""
    for i, record in zip([1, 2, 4], [names, *records]):
        attrs = ' hidden="1"' if "0017" in record else ""
        rows += f'<row r="{i}"{attrs}>' + ''.join(inline(c+str(i), v) for c,v in zip("AB", record)) + '</row>'
    sheets = ['<sheet name="Notes" sheetId="1" r:id="r1"/>', '<sheet name="Sales" sheetId="2" r:id="r2"/>']
    if reverse:
        sheets.reverse()
    types = {BOOK:"sheet.main", OTHER:"worksheet", SH:"worksheet", TAB:"table", "xl/styles.xml":"styles"}
    return {
        "[Content_Types].xml": '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>' + ''.join(
            f'<Override PartName="/{p}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.{t}+xml"/>'
            for p,t in types.items()) + '</Types>',
        "_rels/.rels": rels(("officeDocument", BOOK)),
        BOOK: f'<workbook xmlns="{NS}" xmlns:r="{R}"><workbookPr date1904="{int(epoch)}"/>'
              f'<sheets>{"".join(sheets)}</sheets></workbook>',
        "xl/_rels/workbook.xml.rels": rels(("worksheet", OTHER[3:]), ("worksheet", SH[3:]), ("styles","styles.xml")),
        "xl/styles.xml": f'<styleSheet xmlns="{NS}"><cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="14"/>'
                         '</cellXfs></styleSheet>',
        OTHER: f'<worksheet xmlns="{NS}"><sheetData><row r="1">'
               '<c r="A1"><v>0</v></c><c r="B1" t="b"><v>0</v></c><c r="C1" t="e"><v>#N/A</v></c>'
               '<c r="D1"><f>1+1</f><v>9</v></c><c r="E1"><f>2+2</f></c>'
               '<c r="F1" s="1"><v>61</v></c>' + inline("G1","") + '</row></sheetData></worksheet>',
        SH: f'<worksheet xmlns="{NS}" xmlns:r="{R}"><dimension ref="A1:G99"/><sheetData>{rows}'
            '<row r="99"><c r="G99" s="1"/></row></sheetData>'
            '<tableParts count="1"><tablePart r:id="r1"/></tableParts></worksheet>',
        "xl/worksheets/_rels/sheet2.xml.rels": rels(("table","../tables/table1.xml")),
        TAB: f'<table xmlns="{NS}" id="1" displayName="Orders" name="Orders" ref="A1:B4" totalsRowShown="0">'
             '<autoFilter ref="A1:B4"><filterColumn colId="0"><filters><filter val="Closed"/></filters>'
             '</filterColumn></autoFilter><tableColumns count="2">' + ''.join(
                 f'<tableColumn id="{i}" name="{name}"/>' for i,name in enumerate(names,1)) +
             '</tableColumns></table>'
    }


def save(path, data):
    with ZipFile(path,"w") as archive:
        for name,value in data.items():
            archive.writestr(name,value)


def load(path):
    with ZipFile(path) as archive:
        return {name:archive.read(name) for name in archive.namelist()}


KEY = dict(table="Orders", key=dict(column="ID",value=text("0017")), columns=["Status"])
READ = dict(action="read_range", **KEY)
SET = dict(action="set_values", **KEY, values=[[text("Paid")]], expected=[[text("Open")]])
APP = dict(action="append_rows", table="Orders", columns=["Status","ID"], uniqueKey="ID",
           rows=[[text("Done"),text("0019")],[text("New"),text("0020")]])


class Routine(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory(dir=ROOT / "scripts")
        self.addCleanup(tmp.cleanup)
        self.src, self.out = [Path(tmp.name)/n for n in ("in.xlsx", "out.xlsx")]
        save(self.src, fixture())

    def call(self, intent, verify=False):
        scope = dict(inputs=[str(self.src)] + ([str(self.out)] if verify else []),
                     outputs=[] if verify or intent["action"] == "read_range" else [str(self.out)],
                     verify=verify, intent=intent)
        exec(CODE, scope)
        self.assertLessEqual(len(json.dumps(scope["result"])),16384)
        return scope["result"]

    def verified(self, request):
        result = self.call(request)
        self.assertEqual(self.call(request,True), {"verified":True})
        return result

    def test_key(self):
        for rev, address in [(False,"B2"), (True,"A4")]:
            save(self.src, fixture(rev))
            got = self.call(READ)
            self.assertTrue(got["filtersPresent"] and got["keyHidden"])
            self.assertEqual(got["cells"], [dict(address=address, hidden=True, type="text",value="Open")])
            self.assertEqual(self.verified(SET)["count"], 1)
            doc = ET.fromstring(load(self.out)[SH])
            self.assertEqual(doc.find(f'.//{S}c[@r="{address}"]/{S}is/{S}t').text,"Paid")
            self.src.write_bytes(self.out.read_bytes())
            self.assertFalse(self.verified({k:v for k,v in SET.items() if k!="expected"})["changed"])
            self.assertEqual(self.src.read_bytes(), self.out.read_bytes())

    def test_disambiguate(self):
        for req in [dict(READ, key=dict(column="ID", value=dict(type="number",value=17))),
                    dict(READ,table="Other"),dict(READ,columns=["missing"]),dict(READ,action="other")]:
            with self.assertRaises(ValueError):
                self.call(req)
        data = fixture()
        data[SH] = data[SH].replace("0018","0017")
        save(self.src,data)
        for req in [SET, READ, APP]:
            with self.assertRaisesRegex(ValueError,"duplicate"):
                self.call(req)
        self.assertFalse(self.out.exists())

    def test_types(self):
        for epoch, iso in [(False,"1900-03-01"),(True,"1904-03-02")]:
            save(self.src,fixture(epoch=epoch))
            row = self.call(dict(action="read_range",sheet="Notes",range="A1:H1"))["cells"]
            self.assertEqual([x.get("type") for x in row],["number","boolean","error",None,None,"number","text","empty"])
            # Python compares False equal to 0; check the scalar types separately.
            self.assertIn(type(row[0]["value"]), (int, float))
            self.assertEqual(row[0]["value"], 0)
            self.assertIs(row[1]["value"], False)
            self.assertEqual(row[2]["value"], "#N/A")
            self.assertEqual(row[3]["cached"]["value"],9)
            self.assertEqual(row[3]["freshness"],"unknown")
            self.assertIsNone(row[4]["cached"])
            self.assertEqual(row[5]["interpreted"],("date",iso))
            self.assertEqual(row[6]["value"],"")
        self.assertFalse(self.out.exists())

    def test_bounds(self):
        self.assertLess(len(SCRIPT),26*1024)
        req = dict(action="read_range",sheet="Notes",range="A1:H512")
        got = self.call(req)
        self.assertFalse(got["complete"])
        self.assertTrue(got["nextAddress"])
        with self.assertRaises(ValueError):
            self.call(dict(req,range="A1:H513"))

    def test_matrix(self):
        req = dict(action="set_values",sheet="Notes",range="A1:B2",
                   values=[[{"type":"clear"},text("=1+1")],[dict(type="date",value="2024-02-29"),text("001234567890123456789")]])
        for bad in [dict(req,range="A1"),dict(req,range="D1:E2"),dict(req,expected=req["values"]),
                    dict(req,values=[req["values"][0],[text("x"),dict(type="date",value="03/04/05")]])]:
            with self.assertRaises(ValueError):
                self.call(bad)
            self.assertFalse(self.out.exists())
        self.assertEqual(self.verified(req)["count"],4)
        doc = ET.fromstring(load(self.out)[OTHER])
        self.assertEqual(len(doc.find(f'.//{S}c[@r="A1"]')),0)
        self.assertEqual(doc.find(f'.//{S}c[@r="B1"]').get("t"),"inlineStr")
        self.assertEqual([x.text for x in doc.iter(S+"t")],["=1+1", None, "001234567890123456789"])
        self.assertEqual([f.text for f in doc.iter(S+"f")],["1+1","2+2"])

    def test_append(self):
        for rev in [False,True]:
            save(self.src, fixture(rev))
            got = self.verified(APP)
            self.assertEqual((got["range"], got["count"]),("A5:B6",2))
            parts = load(self.out)
            table = ET.fromstring(parts[TAB])
            self.assertEqual([n.get("ref") for n in [table,table.find(S+"autoFilter")]],["A1:B6"]*2)
            self.assertEqual(table.find(".//"+S+"filter").get("val"),"Closed")
            doc = ET.fromstring(parts[SH])
            vals = [x.text for x in doc.iter(S+"t")][-4:]
            self.assertEqual(vals,["Done","0019","New","0020"] if rev else ["0019","Done","0020","New"])
            self.assertEqual(doc.find(f'.//{S}c[@r="G99"]').get("s"),"1")
            parts[SH] = parts[SH].replace(b"0020",b"0021")
            save(self.out,parts)
            with self.assertRaises(ValueError):
                self.call(APP,True)

    def test_atomic(self):
        for bad in [dict(APP,columns=["ID","ID"]),dict(APP,columns=["Other","ID"]),
                    dict(APP,columns=["ID"]),dict(APP,rows=APP["rows"][:1]*2),
                    dict(APP,rows=[APP["rows"][0],[text("x")]]),
                    dict(APP,rows=[APP["rows"][0],[text("x"),text("0017")]])]:
            with self.assertRaises(ValueError):
                self.call(bad)
            self.assertFalse(self.out.exists())
        for part, old, new in [(SH,'<row r="99">','<row r="5"><c r="B5"><v>0</v></c></row><row r="99">'),
                               (TAB,'totalsRowShown="0"','totalsRowShown="1"'),
                               (TAB,'name="ID"/>','name="ID"><calculatedColumnFormula>1</calculatedColumnFormula></tableColumn>'),
                               (SH,'</sheetData>','</sheetData><sheetProtection sheet="1"/>'),
                               (SH,'</sheetData>','</sheetData><mergeCells><mergeCell ref="A5:B5"/></mergeCells>')]:
            data = fixture()
            data[part] = data[part].replace(old,new)
            save(self.src,data)
            with self.assertRaises(ValueError):
                self.call(APP)
            self.assertFalse(self.out.exists())

    def test_reject_tampering(self):
        self.verified(SET)
        original = load(self.out)
        for part, old, new in [(SH,b'B2"',b'C2"'),(SH,b's="1"',b's="0"'),(OTHER,b'<f>1+1</f>',b''),
                               (BOOK,b"Sales",b"Else"),(SH,b"Paid",b"Lost")]:
            data = original.copy()
            data[part] = data[part].replace(old,new)
            save(self.out,data)
            with self.assertRaises((ValueError, KeyError)):
                self.call(SET,True)
        save(self.out,{k:v for k,v in original.items() if k!=OTHER})
        with self.assertRaises(ValueError):
            self.call(SET,True)
        save(self.src,{**fixture(),"xl/drawings/drawing1.xml":"<drawing/>"})
        with self.assertRaisesRegex(ValueError,"drawing"):
            self.call(SET)


if __name__ == "__main__":
    unittest.main()
