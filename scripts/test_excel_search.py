from test_excel import CODE, fixture, save, SH, inline, text
import unittest, tempfile
from pathlib import Path


class Search(unittest.TestCase):
    def run_read(self, data=None, **intent):
        with tempfile.TemporaryDirectory() as folder:
            path=Path(folder)/"test.xlsx"
            save(path,data or fixture())
            before=path.read_bytes()
            scope=dict(intent=intent,verify=False,inputs=[str(path)],outputs=[])
            exec(CODE,scope)
            self.assertEqual(before,path.read_bytes())
            self.assertEqual(list(path.parent.iterdir()),[path])
            return scope["result"]

    def test_types(self):
        for attrs,xml,kind,value in [
            ('s="1"','61','date','1900-03-01'),('t="d"','2024-01-01T00:00:00Z','date','2024-01-01'),
            ('t="b"','1','boolean',True),('','42','number',42)]:
            data=fixture()
            data["xl/styles.xml"]=data["xl/styles.xml"].replace('numFmtId="14"','numFmtId="164"').replace('<cellXfs','<numFmts><numFmt numFmtId="164" formatCode="yyyy-mm-dd;@"/></numFmts><cellXfs')
            data[SH]=data[SH].replace(inline("B2","Open"),f'<c r="B2" {attrs}><v>{xml}</v></c>')
            args=dict(action="find_rows",table="Orders",criteria=[dict(column="Status",equals=dict(type=kind,value=value))])
            self.assertEqual(self.run_read(data,**args)["items"][0]["row"],2)
            if attrs=='s="1"':
                data["xl/styles.xml"]=data["xl/styles.xml"].replace("yyyy-mm-dd;@","[$-409]d-mmm-yy")
                self.assertFalse(self.run_read(data,**args)["complete"])

    def test_range_pages(self):
        args=dict(action="read_range",sheet="Notes",range="A1:H1",limit=3)
        seen=[]
        while True:
            page=self.run_read(**args)
            seen.extend(c["address"] for c in page["cells"])
            if page["complete"]:
                break
            self.assertGreater(page["nextOffset"],args.get("offset",0))
            args["offset"]=page["nextOffset"]
        self.assertEqual(seen,[c+"1" for c in "ABCDEFGH"])

    def test_size_pages(self):
        for length in (8000,16000):
            data=fixture()
            data[SH]=data[SH].replace("Open","x"*length).replace("Closed","x"*length)
            args=dict(action="find_rows",table="Orders",criteria=[dict(column="Status",contains="x")])
            first=self.run_read(data,**args)
            if length==8000:
                self.assertEqual(self.run_read(data,offset=first["nextOffset"],**args)["items"][0]["row"],4)
            else:
                self.assertTrue(first["incomplete"])
                self.assertIsNone(first["nextOffset"])

    def test_inventory(self):
        page=self.run_read(action="discover_workbook",limit=2)
        self.assertEqual([x["sheet"] for x in page["items"]],["Notes","Sales"])
        last=self.run_read(action="discover_workbook",offset=page["nextOffset"])
        self.assertEqual(last["items"][0]["columns"],["ID","Status"])

    def test_sparse(self):
        args=dict(action="find_rows",sheet="Sales",range="A1:B600",criteria=[dict(column="ID",blank=True)])
        self.assertEqual(self.run_read(**args)["items"][0]["row"],3)
        args["criteria"]=[dict(column="ID",equals=text("missing"))]
        page=self.run_read(**args)
        self.assertEqual(page["nextOffset"],256)
        self.assertFalse(page["complete"])

    def test_duplicate_unicode(self):
        data=fixture()
        data[SH]=data[SH].replace("0018","0017").replace("Closed","Grüße")
        args=dict(action="find_rows",table="Orders",limit=1,criteria=[dict(column="ID",equals=text("0017"))])
        first=self.run_read(data,**args)
        second=self.run_read(data,offset=first["nextOffset"],**args)
        self.assertEqual([x["items"][0]["row"] for x in (first,second)],[2,4])
        args["criteria"].append(dict(column="Status",contains="üß"))
        self.assertEqual(self.run_read(data,**args)["items"][0]["cells"][1]["address"],"B4")
        data[SH]=data[SH].replace(">Status<",">id<")
        with self.assertRaises(ValueError):
            self.run_read(data,**args)

    def test_cache(self):
        data=fixture()
        data[SH]=data[SH].replace(inline("B2","Open"),'<c r="B2"><f>1+1</f></c>')
        args=dict(action="find_rows",table="Orders",criteria=[dict(column="Status",blank=True)])
        page=self.run_read(data,**args)
        self.assertTrue(page["incomplete"])
        self.assertEqual([x["row"] for x in page["items"]],[3])


if __name__=="__main__":
    unittest.main()
