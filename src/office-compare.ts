// Fixed worker source bundled with the plugin. Never interpolate document data.
export const comparisonProgram = String.raw`
import difflib, json, re, zipfile, posixpath
from xml.etree import ElementTree as ET
from xml.parsers import expat

def require(test):
    if not test:
        raise ValueError("unsupported comparison")

def xml(z, name):
    data = z.read(name)
    parser = expat.ParserCreate()
    parser.StartDoctypeDeclHandler = lambda *args: require(False)
    parser.Parse(data, True)
    return ET.fromstring(data)

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
S = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"

def word(z):
    body = xml(z, "word/document.xml").find(W+"body")
    require(body is not None)
    section = 0
    items = []
    controls = {W+"noBreakHyphen":"\u2011", W+"softHyphen":"\u00ad",
                W+"tab":"\t", W+"br":"\n", W+"cr":"\n"}
    def paragraph(p):
        return "".join((t.text or "") if t.tag==W+"t" else controls.get(t.tag,"")
                       for r in p.findall(W+"r") for t in r)
    for pos, node in enumerate(body, 1):
        if node.tag == W+"p":
            style = node.find(W+"pPr/"+W+"pStyle")
            if style is not None and re.fullmatch("Heading[1-9]", style.get(W+"val",""), re.I):
                section = pos
            items.append(("paragraph", paragraph(node), dict(section=section, position=pos)))
        elif node.tag == W+"tbl":
            for row, tr in enumerate(node.findall(W+"tr"), 1):
                for col, tc in enumerate(tr.findall(W+"tc"), 1):
                    value = [paragraph(p) for p in tc.findall(W+"p")]
                    items.append(("cell", tuple(value), dict(section=section, position=pos,row=row,column=col)))
    require(len(items)<=2000)
    return items

def doc_changes(a,b):
    keys = [[i[:2] for i in seq] for seq in (a,b)]
    ambiguous = any(len(set(k)) != len(k) for k in keys)
    changes = []
    def view(x):
        return dict(kind=x[0],text=x[1],**x[2])
    for op,i,j,k,l in difflib.SequenceMatcher(None,*keys,autojunk=False).get_opcodes():
        if op == "equal":
            continue
        if op == "replace" and j-i == l-k and all(x[0]==y[0] for x,y in zip(a[i:j],b[k:l])):
            ambiguous |= j-i>1
            changes.extend(dict(change="modified",before=view(x),after=view(y)) for x,y in zip(a[i:j],b[k:l]))
        else:
            ambiguous |= op=="replace"
            changes.extend(dict(change="deleted",before=view(x)) for x in a[i:j])
            changes.extend(dict(change="added",after=view(y)) for y in b[k:l])
    return changes, ambiguous

def workbook(z):
    book = xml(z,"xl/workbook.xml")
    rels = {}
    for link in xml(z,"xl/_rels/workbook.xml.rels"):
        require(link.get("Id") not in rels)
        rels[link.get("Id")] = link
    def string(node):
        return "".join(t.text or "" for t in node.findall(S+"t")+node.findall(S+"r/"+S+"t"))
    strings = [string(i) for i in xml(z,"xl/sharedStrings.xml").findall(S+"si")] if "xl/sharedStrings.xml" in z.namelist() else []
    cells = {}
    for sheet in book.findall(S+"sheets/"+S+"sheet"):
        name = sheet.attrib["name"]
        require(name and len(name)<=31 and (name,"") not in cells)
        cells[name,""] = {"type":"sheet"}
        rel = rels[sheet.attrib[R]]
        require(rel.get("TargetMode","Internal")=="Internal" and rel.attrib["Type"].endswith("/worksheet"))
        path = posixpath.normpath(posixpath.join("xl",rel.attrib["Target"])).lstrip("/")
        require(path.startswith("xl/worksheets/"))
        data = xml(z,path).find(S+"sheetData")
        require(data is not None)
        for c in data.iter(S+"c"):
            addr = c.attrib["r"]
            require(re.fullmatch("[A-Z]{1,3}[1-9][0-9]{0,6}",addr) and (name,addr) not in cells)
            v = c.findtext(S+"v")
            t = c.get("t","n")
            f = c.find(S+"f")
            if f is not None:
                require(f.get("t","normal")=="normal" and f.text)
                item = dict(type="formula",formula=f.text,cache=dict(type=t,value=v))
            else:
                if t=="s":
                    require(v and v.isdigit() and int(v)<len(strings))
                    t,v = "text",strings[int(v)]
                elif t=="inlineStr":
                    t,v = "text",string(c.find(S+"is"))
                item = dict(type=t,value=v)
            cells[name,addr] = item
            require(len(cells)<=50000)
    require(cells)
    return cells

def excel_changes(a,b):
    changes = []
    for sheet,addr in sorted(a.keys() | b.keys()):
        x,y = a.get((sheet,addr)),b.get((sheet,addr))
        if x!=y:
            fields = [k for k in ("type","value","formula","cache") if (x or {}).get(k)!=(y or {}).get(k)]
            changes.append(dict(sheet=sheet,address=addr or None,fields=fields,before=x,after=y,
                                change="added" if x is None else "deleted" if y is None else "modified"))
    return changes,False

doc = intent["action"]=="compare_docx"
def read(path):
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        require(len(names)==len(set(names))<=2048 and sum(i.file_size for i in z.infolist())<=24*1024*1024)
        require(not any("vbaproject" in n.lower() for n in names))
        return (word if doc else workbook)(z)

changes, ambiguous = (doc_changes if doc else excel_changes)(*map(read,inputs))
start = intent.get("offset",0)
require(start<=len(changes))
page = []
used = 0
for index in range(start,min(len(changes),start+intent.get("limit",25))):
    item = changes[index]
    size = len(json.dumps(item))
    if size>11000:
        item = dict(index=index,omitted=True,reason="oversized change")
        size = len(json.dumps(item))
    if used+size>12000:
        break
    page.append(item)
    used += size
end = start+len(page)
result = dict(changes=page, totalChanges=len(changes), ambiguousAlignment=ambiguous,
              coverage="Direct body run text and direct table cells; section is nearest Heading1-9 position or 0. Alignment heuristic; no formatting, headers or nested content." if doc else "Stored worksheet cells, raw values/types, ordinary formulas and caches only; no formatting, date interpretation or recalculation.",
              complete=end==len(changes), incomplete=any(i.get("omitted") for i in page))
if end<len(changes):
    result["nextOffset"]=end
`;
