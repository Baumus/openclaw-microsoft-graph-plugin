"""Fixed, offline XLSX transaction. Caller supplies intent, verify, inputs and outputs."""
import json
import math
import posixpath as posix
import re
import shutil
import xml.etree.ElementTree as ET
from datetime import date, timedelta
from decimal import Decimal
from zipfile import ZipFile, ZIP_DEFLATED

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
S = "{" + NS + "}"
RID = "{" + REL + "}id"
ET.register_namespace("", NS)
ET.register_namespace("r", REL)
action = intent["action"]
append = action == "append_rows"
writing = action in ("set_values", "append_rows")


def check(ok, reason="invalid request or unsupported XLSX"):
    if not ok:
        raise ValueError(reason)


def flag(node, attr):
    return node is not None and node.get(attr) in ("1", "true")


def size(obj):
    return len(json.dumps(obj, allow_nan=False))


def package(path):
    with ZipFile(path) as z:
        names = z.namelist()
        check(len(names) <= 4096 and len(set(n.lower() for n in names)) == len(names))
        check(sum(i.file_size for i in z.infolist()) <= 96 << 20)
        return {n: z.read(n) for n in names}


def xml(data):
    check(b"\0" not in data and b"<!" not in data, "unsupported XML declarations")
    source = data.decode("utf-8-sig")
    check("<?" not in re.sub(r"^<\?xml\s[^?]*\?>", "", source), "processing instruction")
    return ET.fromstring(source)


def links(parts, path, kind):
    folder, file = posix.split(path)
    name = posix.join(folder, "_rels", file + ".rels")
    links = {}
    if name in parts:
        for rel in xml(parts[name]):
            if rel.get("Type") == REL + "/" + kind:
                rid = rel.attrib["Id"]
                check(rid not in links and "TargetMode" not in rel.attrib)
                links[rid] = posix.normpath(posix.join(folder, rel.attrib["Target"])).lstrip("/")
    return links


def point(ref):
    m = re.fullmatch("([A-Z]{1,3})([1-9][0-9]{0,6})", ref)
    check(m, "use bounded uppercase A1")
    col = 0
    for char in m[1]:
        col = col * 26 + ord(char) - 64
    row = int(m[2])
    check(row <= 1048576 and col <= 16384)
    return row, col


def addr(row, col):
    letters = ""
    while col:
        col, rem = divmod(col - 1, 26)
        letters = chr(65 + rem) + letters
    return letters + str(row)


def box(ref):
    start, _, end = ref.partition(":")
    a, b = point(start)
    c, d = point(end if _ else start)
    check(a <= c and b <= d)
    return a, b, c, d


def overlaps(x, y):
    a, b, c, d = x
    e, f, g, h = y
    return a <= g and b <= h and e <= c and f <= d


def string(node):
    value = "".join(t.text or "" for t in node.findall(S+"t") + node.findall(S+"r/"+S+"t"))
    check(not re.search(r"_x[\da-f]{4}_", value, re.I), "escaped Excel text ambiguous")
    return value


def named(name):
    check(type(name) is str and 0 < len(name) <= 255)
    return name


def headers(names):
    check(type(names) is list and names and len(set(named(n).casefold() for n in names)) == len(names),
          "need unique column names")
    return names


def index(sheet):
    rows, cells = {}, {}
    last = 0
    for row in sheet.find(S+"sheetData"):
        r = int(row.attrib["r"])
        check(row.tag == S+"row" and last < r <= 1048576)
        rows[r] = row
        last, col = r, 0
        for cell in row:
            i, j = point(cell.attrib["r"])
            check(cell.tag == S+"c" and i == r and j > col)
            cells[i, j] = cell
            col = j
    return rows, cells


def locate(parts):
    book = xml(parts["xl/workbook.xml"])
    refs = links(parts, "xl/workbook.xml", "worksheet")
    sheets, tables = {}, {}
    if writing:
        types = xml(parts["[Content_Types].xml"])
        check(not any(re.search("macro|signature|vba|pivot|drawing|connection", e.get("ContentType", ""), re.I)
                      for e in types), "active or unsupported workbook content")
        for n in parts:
            check(re.fullmatch(r"(\[Content_Types\].xml|_rels/.rels|docProps/\w+.xml|xl/"
                               r"(workbook.xml|styles.xml|sharedStrings.xml|_rels/workbook.xml.rels|"
                               r"theme/theme\d+.xml|worksheets/(_rels/sheet\d+.xml.rels|sheet\d+.xml)|"
                               r"tables/table\d+.xml))".replace(".", r"\."), n),
                  "unsupported part (drawing, pivot, signature, macro, connection or other)")
            if n.endswith(".rels"):
                check(not any(e.get("TargetMode") == "External" for e in xml(parts[n])),
                      "external relationship")
        check(book.find(S+"workbookProtection") is None, "protected workbook")
    for item in book.find(S+"sheets"):
        name = named(item.attrib["name"])
        path = refs[item.attrib[RID]]
        sheet = xml(parts[path])
        check(name not in sheets and sheet.tag == S+"worksheet")
        if writing:
            check(sheet.find(S+"drawing") is None,
                  "drawing not qualified")
        sheets[name] = path, sheet, item.get("state", "visible")
        targets = links(parts, path, "table")
        for el in sheet.findall(S+"tableParts/"+S+"tablePart"):
            file = targets[el.attrib[RID]]
            table = xml(parts[file])
            label = named(table.attrib["displayName"])
            check(label not in tables and table.tag == S+"table", "ambiguous table")
            tables[label] = name, file, table, box(table.attrib["ref"])
    check(len(set(p for p, *_ in sheets.values())) == len(sheets))
    check(len(set(p for _, p, *_ in tables.values())) == len(tables))
    if writing:
        check({p for p in parts if p.startswith("xl/tables/")} == {t[1] for t in tables.values()})
    return flag(book.find(S+"workbookPr"), "date1904"), sheets, tables


def typed(obj, key=False):
    t = obj["type"]
    if t == "clear":
        check(not key and len(obj) == 1)
        return ("empty", None)
    val = obj["value"]
    check(len(obj) == 2)
    if t == "number":
        check(type(val) in (float, int) and math.isfinite(val) and
              (val == 0 or 2.23e-308 <= abs(val) <= 9.99e307) and
              len(Decimal(str(val)).normalize().as_tuple().digits) <= 15,
              "use text for precise identifiers")
    elif t == "text":
        check(type(val) is str and (not key or val) and len(val.encode("utf-16-le")) <= 65534
              and not re.search(r"[\x00-\x08\x0b-\x1f\r\ufffe\uffff]|_x[\da-f]{4}_", val, re.I))
    elif t == "boolean":
        check(type(val) is bool)
    else:
        check(t == "date" and date.fromisoformat(val).isoformat() == val and val >= "1900-01-01")
    return t, val


def raw(cell):
    if cell is None:
        return "empty", None
    t = cell.get("t", "n")
    v = cell.findtext(S+"v")
    if t == "inlineStr":
        node = cell.find(S+"is")
        return ("text", string(node)) if node is not None else ("empty", None)
    if v is None or (v == "" and t != "str"):
        return "empty", None
    if t == "s":
        check(0 <= int(v) < len(strings))
        return "text", strings[int(v)]
    if t == "b":
        check(v in ("0", "1"))
        return "boolean", v == "1"
    if t == "n":
        n = float(v)
        check(math.isfinite(n))
        if Decimal(v) != Decimal(str(n)) or abs(n) > 9007199254740991:
            return "numericLiteral", v
        return "number", n
    return {"d": "date", "str": "text", "e": "error"}[t], v


def fmt(cell):
    return formats[int(cell.get("s", 0))] if cell is not None and formats else 0


def semantic(cell):
    kind, v = raw(cell)
    if kind == "number" and fmt(cell) in day_formats:
        if v.is_integer() and 0 <= v < 2958466 and (epoch or v not in (0, 60)):
            start = date(1904, 1, 1) if epoch else date(1899, 12, 31)
            return "date", (start + timedelta(days=v - int(not epoch and v > 60))).isoformat()
        return "ambiguousDateSerial", v
    if kind == "date" and v.endswith("T00:00:00"):
        return "date", v[:10]
    return kind, v


def describe(pos):
    cell = cells.get(pos)
    kind, v = raw(cell)
    detail = dict(type=kind, value=v)
    f = None if cell is None else cell.find(S+"f")
    if fmt(cell):
        detail["formatId"] = fmt(cell)
    if semantic(cell)[0] != kind:
        detail["interpreted"] = semantic(cell)
    if f is not None:
        detail = dict(formula=f.text, cached=None if kind == "empty" else detail, freshness="unknown")
    return dict(address=addr(*pos), hidden=hidden(pos), **detail)


def key_at(pos):
    c = cells.get(pos)
    check(c is None or c.find(S+"f") is None, "formula key cannot establish uniqueness")
    k = semantic(c)
    check(k[0] in ("empty", "date", "number", "text", "boolean"), "ambiguous key")
    return k


def hidden(pos):
    r, c = pos
    return state != "visible" or flag(rows.get(r), "hidden") or any(
        flag(x, "hidden") and int(x.get("min")) <= c <= int(x.get("max"))
        for x in sheet.findall(S+"cols/"+S+"col"))


def matrix(values):
    check(type(values) is list and len(values) == len(rr), "row count mismatch")
    check(all(type(row) is list and len(row) == len(cc) for row in values), "column count mismatch")
    return [typed(item) for row in values for item in row]


def select():
    if not keyed:
        a, b, c, d = box(intent["range"])
        return range(a, c+1), range(b, d+1)
    a, b, c, d = bounds
    check(table.get("headerRowCount", "1") == "1" and not flag(table, "totalsRowShown")
          and not int(table.get("totalsRowCount", 0)), "requires simple header without totals")
    names = headers([e.attrib["name"] for e in table.find(S+"tableColumns")])
    check(len(names) == d-b+1 and all(raw(cells.get((a, b+i))) == ("text", n)
                                      for i, n in enumerate(names)), "header mismatch")
    mapping = {n: b+i for i, n in enumerate(names)}
    chosen = headers(intent["columns"])
    check(set(chosen) <= set(names), "unknown column")
    cols = [mapping[n] for n in chosen]
    if append:
        check(len(cols) == len(names), "missing columns")
        check(type(intent["rows"]) is list and intent["rows"] and c + len(intent["rows"]) <= 1048576)
        return range(c+1, c+1+len(intent["rows"])), cols
    key = intent["key"]
    check(set(key) == {"column", "value"} and key["column"] in mapping, "unknown key column")
    wanted = typed(key["value"], True)
    matches = [r for r in range(a+1, c+1) if key_at((r, mapping[key["column"]])) == wanted]
    check(matches, "no exact match")
    check(len(matches) == 1, "duplicate key; need unique discriminator")
    return matches, cols


def validate_targets():
    check(sheet.find(S+"sheetProtection") is None, "protected sheet")
    for e in sheet.findall(S+"mergeCells/"+S+"mergeCell"):
        check(not overlaps(area, box(e.attrib["ref"])), "merged target")
    for f in sheet.iter(S+"f"):
        if "ref" in f.attrib:
            check(not overlaps(area, box(f.get("ref"))), "array/shared formula range")
    for name, file, obj, (a, b, c, d) in tables.values():
        if name != tab:
            continue
        if overlaps(area, (a, b, c, d)):
            check(not append, "overlapping table")
            check(area[0] > a and not flag(obj, "totalsRowShown") and not int(obj.get("totalsRowCount", 0)),
                  "table header or totals")
        elif not append or file != table_path:
            continue
        check(obj.find(".//"+S+"calculatedColumnFormula") is None, "calculated column")
    if append:
        check(sheet.find(S+"autoFilter") is None and table.find(".//"+S+"sortState") is None,
              "sheet filter or sorted table")
        af = table.find(S+"autoFilter")
        check(af is None or af.get("ref") == table.get("ref"), "nonstandard filter range")
        if "uniqueKey" in intent:
            col = intent["columns"].index(intent["uniqueKey"])
            seen = set()
            for r in range(bounds[0]+1, bounds[2]+1):
                k = key_at((r, cc[col]))
                if k[0] != "empty":
                    check(k not in seen, "existing duplicate key")
                    seen.add(k)
            for record in intent["rows"]:
                k = typed(record[col], True)
                check(k not in seen, "key conflict")
                seen.add(k)


def plan():
    wanted = matrix(intent["rows" if append else "values"])
    prior = matrix(intent["expected"]) if "expected" in intent else None
    validate_targets()
    delta = {}
    for i, pos in enumerate(positions):
        cell = cells.get(pos)
        if cell is not None:
            check(cell.find(S+"f") is None, "formula overwrite")
            check(set(cell.attrib) <= {"r", "s", "t"} and
                  all(x.tag in (S+"v", S+"is") for x in cell), "cell metadata")
        old = semantic(cell)
        check(not append or old[0] == "empty", "occupied append range")
        check(prior is None or old == prior[i], "prior value mismatch")
        if wanted[i] != old:
            check(not (wanted[i][0] == "number" and fmt(cell) in day_formats), "date-formatted number")
            delta[pos] = wanted[i]
    return delta


def extent():
    dim = sheet.find(S+"dimension")
    if dim is None:
        return None
    a, b, c, d = box(dim.get("ref"))
    for (r, col), (kind, _) in delta.items():
        if kind != "empty":
            a, b, c, d = min(a, r), min(b, col), max(c, r), max(d, col)
    if append:
        c, d = max(c, area[2]), max(d, area[3])
    return addr(a, b) + (":" + addr(c, d) if (a, b) != (c, d) else "")


def assign(cell, kind, value):
    for child in list(cell):
        cell.remove(child)
    cell.attrib.pop("t", None)
    if kind == "text":
        cell.set("t", "inlineStr")
        text = ET.SubElement(ET.SubElement(cell, S+"is"), S+"t")
        text.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        text.text = value
    elif kind != "empty":
        cell.set("t", {"date":"d", "boolean":"b", "number":"n"}[kind])
        ET.SubElement(cell, S+"v").text = str(int(value) if kind == "boolean" else value)


def serialize_part(path, root):
    check(b"Ignorable" not in parts[path] and b"<?" not in parts[path].lstrip()[6:]
          and all(n.tag.startswith(S) for n in root.iter()), "unsupported XML extension")
    parts[path] = ET.tostring(root, encoding="utf-8", xml_declaration=True)


def write_file():
    if not changed:
        shutil.copyfile(inputs[0], outputs[0])
        return
    data = sheet.find(S+"sheetData")
    for (r, c), value in sorted(delta.items()):
        if r not in rows:
            rows[r] = ET.SubElement(data, S+"row", r=str(r))
        cell = cells.get((r, c))
        if cell is None:
            cell = ET.SubElement(rows[r], S+"c", r=addr(r, c))
        assign(cell, *value)
    for r in {r for r, _ in delta}:
        rows[r][:] = sorted(rows[r], key=lambda x: point(x.get("r")))
    data[:] = [rows[r] for r in sorted(rows)]
    if dimension:
        sheet.find(S+"dimension").set("ref", dimension)
    serialize_part(sheet_path, sheet)
    if append:
        table.set("ref", expanded)
        af = table.find(S+"autoFilter")
        if af is not None:
            af.set("ref", expanded)
        serialize_part(table_path, table)
    with ZipFile(outputs[0], "w", ZIP_DEFLATED) as out:
        for path, data in parts.items():
            out.writestr(path, data)


def same(a, b):
    check(ET.tostring(a) == ET.tostring(b), "unrequested XML change")


def validate_candidate():
    # Reverse only the authorized changes on a separate parse. Do not call writer.
    candidate = package(inputs[1])
    check(candidate.keys() == parts.keys(), "package parts differ")
    allowed = {sheet_path} if changed else set()
    if append:
        allowed.add(table_path)
    for path in parts.keys() - allowed:
        check(candidate[path] == parts[path], "unrelated package change")
    if not changed:
        return
    for name in allowed:
        check(b"Ignorable" not in parts[name] and b"Ignorable" not in candidate[name],
              "unsupported XML extension")
    if append:
        after = xml(candidate[table_path])
        for node in [after] + after.findall(S+"autoFilter"):
            check(node.get("ref") == expanded, "table or filter extent")
            node.set("ref", table.get("ref"))
        same(table, after)
    after = xml(candidate[sheet_path])
    if dimension:
        dim = after.find(S+"dimension")
        check(dim.get("ref") == dimension, "sheet extent")
        dim.set("ref", sheet.find(S+"dimension").get("ref"))
    newrows, newcells = index(after)
    for pos, value in delta.items():
        got = newcells[pos]
        check(semantic(got) == value, "wrong cell value")
        before = cells.get(pos)
        attrs = {"r": addr(*pos)} if before is None else dict(before.attrib)
        attrs["t"] = {"empty":None, "text":"inlineStr", "number":"n",
                      "date":"d", "boolean":"b"}[value[0]]
        if attrs["t"] is None:
            del attrs["t"]
        check(attrs == got.attrib, "cell style or type")
        tags = [x.tag for x in got.iter()][1:]
        check(not (got.text or "").strip() and not (got.tail or "").strip(), "cell text")
        for e in list(got.iter())[1:]:
            check(not e.attrib or (e.tag == S+"t" and e.attrib == {
                "{http://www.w3.org/XML/1998/namespace}space":"preserve"}), "unexpected metadata")
            check(not (e.tail or "").strip() and (e.tag != S+"is" or not e.text))
        check(tags == {"text":[S+"is", S+"t"], "empty":[]}.get(value[0], [S+"v"]),
              "unexpected cell content")
        row = newrows[pos[0]]
        if before is None:
            row.remove(got)
        else:
            row[list(row).index(got)] = before
    for r in newrows.keys() - rows.keys():
        check(r in {i for i, _ in delta} and not len(newrows[r]) and newrows[r].attrib == {"r":str(r)})
        after.find(S+"sheetData").remove(newrows[r])
    same(sheet, after)


def report():
    info = dict(sheet=tab, sheetState=state, dateSystem="1904" if epoch else "1900",
                display="unavailable", filtersPresent=any(True for _ in sheet.iter(S+"autoFilter"))
                or any(name == tab and obj.find(S+"autoFilter") is not None
                       for name, _, obj, _ in tables.values()))
    if keyed:
        info.update(table=intent["table"], columns=intent["columns"])
        if not append:
            keypos = (rr[0], bounds[1] + [e.get("name") for e in table.find(S+"tableColumns")]
                      .index(intent["key"]["column"]))
            info.update(keyAddress=addr(*keypos), keyHidden=hidden(keypos))
    if not writing:
        if size(info) > 14000:
            info.pop("columns", None)
            info["columnOrder"] = "as requested"
        info.update(cells=[], requested=len(positions), complete=True)
        start=intent.get("offset",0)
        check(0<=start<len(positions))
        for i,pos in enumerate(positions[start:],start):
            item=describe(pos)
            if size(info)+size(item)>15500 or len(info["cells"])>=intent.get("limit",4096):
                info.update(complete=False,nextAddress=addr(*pos))
                if not info["cells"]:
                    info["incomplete"]=True
                    i+=1
                if i<len(positions):
                    info["nextOffset"]=i
                break
            info["cells"].append(item)
        info["returned"] = len(info["cells"])
        return info
    info.update(changed=changed, count=len(rr) if append else len(delta),
                range=addr(*area[:2])+":"+addr(*area[2:]) if append else intent.get("range"),
                hidden=any(hidden(p) for p in positions), differences=[],
                warnings=["No recalculation; dependent caches and filter visibility may be stale."])
    if size(info) > 11500:
        info.pop("columns", None)
        info["columnOrder"] = "as requested"
    if keyed and not append:
        info["addresses"] = [addr(*p) for p in positions]
    if append and "uniqueKey" not in intent:
        info["warnings"].append("No deduplication key.")
    for p, val in delta.items():
        diff = dict(before=describe(p), after=dict(type=val[0], value=val[1]))
        if size(info)+size(diff) > 15500:
            info["differencesTruncated"] = True
            break
        info["differences"].append(diff)
    return info


def lookup():
    global tab, rows, cells, sheet, state
    discover=action=="discover_workbook"
    offset, limit = intent.get("offset",0), intent.get("limit",30)
    check(type(offset) is int and offset >= 0 and type(limit) is int and 1 <= limit <= 100)
    info = dict(items=[], incomplete=False, scanned=0)
    if action == "discover_workbook":
        inventory = [dict(sheet=n,state=v[2]) for n,v in sheets.items()]
        for label,(n,_,obj,rect) in tables.items():
            cols = headers([e.attrib["name"] for e in obj.find(S+"tableColumns")])
            check(len(cols)==rect[3]-rect[1]+1,"header mismatch")
            inventory.append(dict(sheet=n,table=label,range=obj.attrib["ref"],columns=cols))
        total = len(inventory)
    else:
        if keyed:
            check(intent["table"] in tables,"table not found")
            tab,_,obj,(a,b,c,d)=tables[intent["table"]]
            check(obj.get("headerRowCount","1")=="1" and not flag(obj,"totalsRowShown")
                  and not int(obj.get("totalsRowCount",0)))
        else:
            tab=intent["sheet"]
            a,b,c,d=box(intent["range"])
        check(tab in sheets,"sheet not found")
        _,sheet,state=sheets[tab]
        rows,cells=index(sheet)
        check(d-b<256,"narrow selection")
        names=[]
        for j in range(b,d+1):
            cell=cells.get((a,j))
            check(cell is not None and cell.find(S+"f") is None and raw(cell)[0]=="text","header mismatch")
            names.append(raw(cell)[1])
        headers(names)
        if keyed:
            check(names==[e.attrib["name"] for e in obj.find(S+"tableColumns")],"header mismatch")
        tests=[]
        for f in intent["criteria"]:
            check(f["column"] in names,"unknown column")
            wanted = typed(f["equals"]) if "equals" in f else None
            tests.append((b+names.index(f["column"]),wanted,f.get("contains")))
        check(1<=len(tests)<=16)
        info.update(sheet=tab,sheetState=state,formulaPolicy="cached only; freshness unknown")
        total=c-a
    check(offset<=total)
    cursor=offset
    while cursor<total and len(info["items"])<limit and info["scanned"]<256:
        if discover:
            item=inventory[cursor]
        else:
            r=a+1+cursor
            item=dict(row=r,cells=[])
            match=True
            for j,wanted,needle in tests:
                cell=cells.get((r,j))
                kind,val=semantic(cell)
                if kind=="date":
                    val=re.sub(r"T00:00:00(?:[.]0+)?(?:Z|[+]00:00)?$","",val)
                    check(date.fromisoformat(val).isoformat()==val)
                if kind=="number" and fmt(cell)>13 and wanted and wanted[0]=="date":
                    kind="ambiguousDateSerial"
                if (cell is not None and cell.find(S+"f") is not None and kind=="empty") or kind in ("error","ambiguousDateSerial","numericLiteral"):
                    info["incomplete"]=True
                    match=False
                    break
                if not ((kind,val)==wanted if wanted else
                        kind=="text" and needle in val if needle is not None else kind=="empty"):
                    match=False
                    break
                item["cells"].append(describe((r,j)))
            if not match:
                cursor+=1
                info["scanned"]+=1
                continue
        if size(item)>11500:
            item=dict(omitted=True,position=cursor)
            info["incomplete"]=True
        if size(info)+size(item)>15000:
            break
        info["items"].append(item)
        cursor+=1
        info["scanned"]+=1
    info.update(nextOffset=cursor if cursor<total else None, complete=cursor==total and not info["incomplete"])
    return info


check(action in ("discover_workbook","find_rows","read_range", "set_values", "append_rows"))
check(len(inputs) == 1 + int(verify) and len(outputs) == int(writing and not verify))
check(not verify or writing)
keyed = "table" in intent
fields = {"action", "table", "key", "columns"} if keyed else {"action", "sheet", "range"}
if action=="read_range":
    fields |= {"offset","limit"} & intent.keys()
if append:
    fields = {"action", "table", "columns", "rows"} | ({"uniqueKey"} & intent.keys())
elif writing:
    fields |= {"values"} | ({"expected"} & intent.keys())
lookup_mode=action in ("discover_workbook","find_rows")
check(lookup_mode or fields==intent.keys())
parts = package(inputs[0])
epoch, sheets, tables = locate(parts)
strings = [string(i) for i in xml(parts["xl/sharedStrings.xml"])] if "xl/sharedStrings.xml" in parts else []
formats, day_formats = [], {14, 15, 16, 17, 22}
if "xl/styles.xml" in parts:
    styles = xml(parts["xl/styles.xml"])
    formats = [int(x.get("numFmtId", 0)) for x in styles.findall(S+"cellXfs/"+S+"xf")]
    for x in styles.findall(S+"numFmts/"+S+"numFmt"):
        code=x.get("formatCode","")
        if action in ("find_rows","read_range"):
            code=code.removesuffix(";@")
        if re.fullmatch(r"[dmy /.-]+",code,re.I) and re.search("[dy]",code,re.I):
            day_formats.add(int(x.get("numFmtId")))
if lookup_mode:
    result=lookup()
else:
    if keyed:
        check(named(intent["table"]) in tables, "table not found")
        tab, table_path, table, bounds = tables[intent["table"]]
    else:
        tab = named(intent["sheet"])
    check(tab in sheets, "sheet not found")
    sheet_path, sheet, state = sheets[tab]
    rows, cells = index(sheet)
    rr, cc = select()
    check(len(rr)*len(cc) <= (256 if writing else 4096), "narrow selection")
    positions = [(i,j) for i in rr for j in cc]
    area = min(rr), min(cc), max(rr), max(cc)
    if writing:
        delta = plan()
        changed = append or bool(delta)
        dimension = extent()
        if append:
            expanded = addr(*bounds[:2])+":"+addr(*area[2:])
    if verify:
        validate_candidate()
        result = {"verified":True}
    else:
        result = report()
        check(size(result) <= 16384, "narrow selection")
        if writing:
            write_file()
