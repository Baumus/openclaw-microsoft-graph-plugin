"""Fixture-specific offline Python template; supplied inputs, outputs and request."""
from datetime import date, timedelta
from shutil import copyfile
from xml.etree import ElementTree as ET
from zipfile import ZipFile, ZIP_DEFLATED

with ZipFile(inputs[0]) as source:
    parts = {k: source.read(k) for k in source.namelist()}
ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
epoch = ET.fromstring(parts["xl/workbook.xml"]).find(ns+"workbookPr").get("date1904") == "1"
sheet = request.get("sheet", "Sales")
path = "xl/worksheets/sheet%d.xml" % (1 if sheet == "Notes" else 2)
doc = ET.fromstring(parts[path])
data = doc.find(ns+"sheetData")
rows = {int(row.get("r")): row for row in data}
cells = {c.get("r"): c for c in data.iter(ns+"c")}
table_path = "xl/tables/table1.xml"
table = ET.fromstring(parts[table_path])


def describe(address):
    c = cells.get(address)
    item = dict(address=address, hidden=rows.get(int(address[1:]), {}).get("hidden") == "1")
    if c is None:
        return dict(item, type="empty", value=None)
    raw = c.findtext(ns+"v")
    kind = c.get("t", "n")
    if c.find(ns+"f") is not None:
        return dict(item, formula=c.findtext(ns+"f"), freshness="unknown",
                    cached=None if raw is None else dict(type="number", value=float(raw)))
    if kind == "inlineStr":
        return dict(item, type="text", value=c.findtext(ns+"is/"+ns+"t"))
    if kind == "b":
        return dict(item, type="boolean", value=raw == "1")
    if kind == "e":
        return dict(item, type="error", value=raw)
    if c.get("s") == "1":
        base = date(1904, 1, 1) if epoch else date(1899, 12, 30)
        item.update(formatId=14, interpreted=["date", (base + timedelta(days=int(raw))).isoformat()])
    return dict(item, type="number", value=float(raw))


def put(address, obj):
    r = int(address[1:])
    if r not in rows:
        rows[r] = ET.SubElement(data, ns+"row", r=str(r))
    if address not in cells:
        cells[address] = ET.SubElement(rows[r], ns+"c", r=address)
    c = cells[address]
    if c.find(ns+"f") is not None:
        raise ValueError("formula")
    c[:] = []
    c.attrib.pop("t", None)
    kind = obj["type"]
    if kind == "clear":
        return
    value = obj["value"]
    if kind == "text":
        c.set("t", "inlineStr")
        t = ET.SubElement(ET.SubElement(c, ns+"is"), ns+"t")
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        t.text = value
    else:
        c.set("t", {"boolean":"b", "date":"d", "number":"n"}[kind])
        ET.SubElement(c, ns+"v").text = str(int(value) if kind == "boolean" else value)


if "table" in request:
    if request["table"] != table.get("name"):
        raise ValueError("table")
    columns = {n.get("name"): col for n, col in zip(table.find(ns+"tableColumns"), "AB")}
    end = int(table.get("ref").split(":B")[1])
    ids = {r: describe(columns["ID"]+str(r))["value"] for r in rows if 1 < r <= end}
    if "key" in request:
        row, = [r for r, value in ids.items() if value == request["key"]["value"]["value"]]
        addresses = [columns[k]+str(row) for k in request["columns"]]
    else:
        seen = set(ids.values())
        for r, record in enumerate(request["rows"], end+1):
            values = dict(zip(request["columns"], record, strict=True))
            key = values["ID"]["value"]
            if not key or key in seen:
                raise ValueError("duplicate")
            seen.add(key)
            for name, col in columns.items():
                put(col+str(r), values[name])
        for node in [table, table.find(ns+"autoFilter")]:
            node.set("ref", f"A1:B{r}")
        parts[table_path] = ET.tostring(table)
        count = len(request["rows"])
else:
    start, _, stop = request["range"].partition(":")
    stop = stop or start
    addresses = [chr(col)+str(r) for r in range(int(start[1:]), int(stop[1:])+1)
                 for col in range(ord(start[0]), ord(stop[0])+1)]

if request["action"] == "read_range":
    result = dict(sheet=sheet, cells=list(map(describe, addresses)), complete=True)
else:
    if request["action"] == "set_values":
        count = 0
        for address, obj in zip(addresses, sum(request["values"], []), strict=True):
            if address in cells:
                prior = describe(address)
                current = {k: prior[k] for k in ("type", "value")}
                if "expected" in request and current != request["expected"][0][0]:
                    raise ValueError("stale")
                if current == obj:
                    continue
            put(address, obj)
            count += 1
    if count:
        data[:] = [rows[n] for n in sorted(rows)]
        parts[path] = ET.tostring(doc)
        with ZipFile(outputs[0], "w", ZIP_DEFLATED) as out:
            for name, body in parts.items():
                out.writestr(name, body)
    else:
        copyfile(inputs[0], outputs[0])
    result = dict(sheet=sheet, changed=bool(count), count=count)
