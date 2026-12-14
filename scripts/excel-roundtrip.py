"""Offline preservation probe for #193; only opens self-generated workbooks."""
import hashlib
import json
import platform
import xml.etree.ElementTree as ET
from datetime import datetime
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile

import openpyxl
import xlsxwriter

WORKER = Path(__file__).resolve().parents[1] / "documents/excel.py"
S = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
SALES = "xl/worksheets/sheet1.xml"
NOTES = "xl/worksheets/sheet2.xml"
TABLE = "xl/tables/table1.xml"
HEADERS = ["ID", "Status", "Amount"]


def require(ok, label):
    if not ok:
        raise ValueError(label)


def fixture(path):
    with xlsxwriter.Workbook(path) as book:
        book.set_properties({"created": datetime(2025, 1, 1)})
        sales = book.add_worksheet("Sales")
        sales.freeze_panes(1, 0)
        sales.set_row(2, None, None, {"hidden": True})
        money = book.add_format({"num_format": "#,##0.00"})
        sales.add_table("A1:C3", {
            "name": "Orders",
            "columns": [{"header": h} for h in HEADERS],
            "data": [["0017", "Open", 12], ["0018", "Closed", 30]],
        })
        sales.write_number("C2", 12, money)
        sales.write_number("C3", 30, money)
        sales.data_validation("B2:B20", {"validate": "list", "source": ["Open", "Closed", "Paid"]})
        sales.write_formula("E2", "=SUM(C2:C3)", None, 42)
        notes = book.add_worksheet("Notes")
        notes.hide()
        notes.write_rich_string("A1", "Batch ", book.add_format({"bold": True}), "Q1")
        notes.write_formula("B1", "=Sales!E2", None, 42)
        book.define_name("BatchTotal", "=Sales!$E$2")


def targeted(src, dst, append):
    intent = (dict(action="append_rows", table="Orders", columns=HEADERS, uniqueKey="ID",
                   rows=[[dict(type="text", value="0019"), dict(type="text", value="Open"),
                          dict(type="number", value=15)]]) if append else
              dict(action="set_values", sheet="Sales", range="B2",
                   values=[[dict(type="text", value="Paid")]]))
    code = compile(WORKER.read_bytes(), str(WORKER), "exec")
    for verify in (False, True):
        scope = dict(intent=intent, verify=verify, inputs=[src, dst] if verify else [src],
                     outputs=[] if verify else [dst])
        exec(code, scope)
        require(scope["result"]["verified" if verify else "changed"], "worker receipt")


def baseline(src, dst, append):
    book = openpyxl.load_workbook(src)
    sales = book["Sales"]
    if append:
        sales.append(["0019", "Open", 15])
        table = sales.tables["Orders"]
        table.ref = table.autoFilter.ref = "A1:C4"
    else:
        sales["B2"] = "Paid"
    book.save(dst)
    book.close()


def parts(path):
    with ZipFile(path) as archive:
        data = {n: archive.read(n) for n in archive.namelist()}
        require(len(data) == len(archive.namelist()), "duplicate part")
        return data


def tree(node):
    return node.tag, node.attrib, node.text, node.tail, [tree(c) for c in node]


def exact_delta(before, after, append):
    """Build the allowed tree from source XML, not worker output or receipts."""
    expected = ET.fromstring(before[SALES])
    if append:
        expected.find(S+"dimension").set("ref", "A1:E4")
        row = ET.SubElement(expected.find(S+"sheetData"), S+"row", r="4")
        texts = [(ET.SubElement(row, S+"c", r="A4"), "0019"),
                 (ET.SubElement(row, S+"c", r="B4"), "Open")]
        number = ET.SubElement(row, S+"c", r="C4", t="n")
        ET.SubElement(number, S+"v").text = "15"
        table = ET.fromstring(before[TABLE])
        table.set("ref", "A1:C4")
        table.find(S+"autoFilter").set("ref", "A1:C4")
        require(tree(table) == tree(ET.fromstring(after[TABLE])), "unexpected table delta")
    else:
        cell = expected.find(f".//{S}c[@r='B2']")
        cell.remove(cell.find(S+"v"))
        texts = [(cell, "Paid")]
    for cell, value in texts:
        cell.set("t", "inlineStr")
        text = ET.SubElement(ET.SubElement(cell, S+"is"), S+"t")
        text.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        text.text = value
    require(tree(expected) == tree(ET.fromstring(after[SALES])), "unexpected worksheet delta")


def inspect(data, case):
    """Fixture-specific, independent of both workbook APIs; normalize string storage."""
    docs = {name: ET.fromstring(raw) for name, raw in data.items()}
    strings = docs.get("xl/sharedStrings.xml", [])
    cells, caches = {}, {}
    for part, sheet in [(SALES, "Sales"), (NOTES, "Notes")]:
        for c in docs[part].iter(S+"c"):
            key = sheet + "!" + c.attrib["r"]
            require(key not in cells, "duplicate address")
            value = c.findtext(S+"v")
            kind = c.get("t", "n")
            if c.find(S+"f") is not None:
                caches[key] = value
                cells[key] = "=" + c.findtext(S+"f")
            elif kind in ("s", "inlineStr"):
                item = strings[int(value)] if kind == "s" else c.find(S+"is")
                cells[key] = "".join(t.text for t in item.iter(S+"t"))
                if key == "Notes!A1":
                    bold = item.find(f"{S}r[{S}t='Q1']/{S}rPr/{S}b") is not None
            else:
                require(kind == "n", "unexpected type")
                cells[key] = int(value)
    expected = {"Sales!A1": "ID", "Sales!B1": "Status", "Sales!C1": "Amount",
                "Sales!A2": "0017", "Sales!B2": "Paid" if case == "set" else "Open",
                "Sales!C2": 12, "Sales!A3": "0018", "Sales!B3": "Closed", "Sales!C3": 30,
                "Sales!E2": "=SUM(C2:C3)", "Notes!A1": "Batch Q1", "Notes!B1": "=Sales!E2"}
    if case == "append":
        expected.update({"Sales!A4": "0019", "Sales!B4": "Open", "Sales!C4": 15})
    require(cells == expected, f"{case}: cell mismatch {cells}")
    table = docs[TABLE]
    end = "4" if case == "append" else "3"
    require(table.get("displayName") == "Orders" and
            table.get("ref") == table.find(S+"autoFilter").get("ref") == "A1:C"+end,
            "table or filter")
    return {"formulaCaches": caches, "boldQ1": bold}


def main():
    report = dict(python=platform.python_version(), openpyxl=openpyxl.__version__,
                  xlsxwriter=xlsxwriter.__version__)
    with TemporaryDirectory() as tmp:
        src = Path(tmp) / "source.xlsx"
        fixture(src)
        original = src.read_bytes()
        before = parts(src)
        report.update(sourceSHA256=hashlib.sha256(original).hexdigest(), members=len(before))
        control = inspect(before, "source")
        require(control == {"formulaCaches": {"Sales!E2": "42", "Notes!B1": "42"},
                            "boldQ1": True}, "missing source sentinels")
        report["source"] = control
        for case in ("set", "append"):
            for writer in (targeted, baseline):
                label = case + "-" + writer.__name__
                dst = Path(tmp) / (label + ".xlsx")
                writer(src, dst, case == "append")
                require(src.read_bytes() == original, "source mutated")
                after = parts(dst)
                changed = sorted(k for k in before.keys() | after.keys() if before.get(k) != after.get(k))
                observed = inspect(after, case)
                if writer is targeted:
                    require(set(changed) == ({SALES, TABLE} if case == "append" else {SALES}), changed)
                    exact_delta(before, after, case == "append")
                    require(observed == control, "sentinel loss")
                report[label] = dict(observed, changed=changed, removed=sorted(before.keys()-after.keys()),
                                     added=sorted(after.keys()-before.keys()))
    print(json.dumps(report, indent=2, sort_keys=True))


if __name__ == "__main__":
    main()
