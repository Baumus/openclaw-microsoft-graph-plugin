"""Local paired worker microbenchmark. Fixed trusted code and synthetic inputs only."""
from hashlib import sha256
from math import ceil
from pathlib import Path
from runpy import run_path
from statistics import median
from tempfile import TemporaryDirectory
from time import perf_counter_ns
from xml.etree import ElementTree as ET
from zipfile import ZipFile
import json
import os
import platform
import sys

HERE = Path(__file__).resolve().parent
cases = run_path(str(HERE/"excel-pilot.py"))["cases"]
fixtures = run_path(str(HERE/"test_excel.py"))
SH, OTHER, TAB, S = [fixtures[k] for k in ("SH", "OTHER", "TAB", "S")]
arms = {"expert": HERE/"excel-pilot-expert.py", "routine": HERE.parent/"documents/excel.py"}
code = {name: compile(p.read_bytes(), str(p), "exec") for name, p in arms.items()}


def digest(data):
    return sha256(data).hexdigest()


def scalar(value):
    if value is None:
        return {"type":"clear"}
    return dict(type={str:"text", bool:"boolean", int:"number", float:"number"}[type(value)], value=value)


def intent(action, n, task):
    req = dict(action=action)
    if action == "append_rows":
        return dict(req, table="Orders", uniqueKey="ID", columns=["ID","Status"],
                    rows=[list(map(scalar, pair)) for pair in task])
    if n < (2 if action == "read_range" else 5):
        req.update(table="Orders", columns=["Status"],
                   key=dict(column="ID", value=scalar("0018" if n in (1,3) else "0017")))
    elif action == "read_range":
        req.update(sheet="Sales" if n < 4 else "Notes",
                   range={2:"A2:B4", 3:"A1:B1"}.get(n, chr(61+n)+"1"))
    else:
        req.update(sheet="Notes", range=["A1","B1","A1","F1","A2:B3"][n-5])
    if action == "set_values":
        if n < 2:
            req["expected"] = [[scalar(["Open","Closed"][n])]]
        values = ["Paid","Archived","Open","0004","=1+1",None,True,12.5]
        if n < 8:
            req["values"] = [[scalar(values[n])]]
        elif n == 8:
            req["values"] = [[dict(type="date", value="2027-01-03")]]
        else:
            req["values"] = [[scalar(1),scalar(2)],[scalar(3),scalar(4)]]
    return req


def read_truth(n, rev, epoch):
    def cell(pos, kind, value, hidden=False):
        return dict(address=pos, type=kind, value=value, hidden=hidden)
    first = cell("A4" if rev else "B2", "text", "Open", True)
    second = cell("A2" if rev else "B4", "text", "Closed")
    if n == 2:
        values = (["Closed","0018",None,None,"Open","0017"] if rev else
                  ["0017","Open",None,None,"0018","Closed"])
        return [cell(p,"empty" if v is None else "text",v,p[1] == ("4" if rev else "2"))
                for p,v in zip("A2 B2 A3 B3 A4 B4".split(), values)]
    if n == 3:
        return [cell("A1","text","Status" if rev else "ID"),cell("B1","text","ID" if rev else "Status")]
    return [{0:first, 1:second, 4:cell("A1","number",0), 5:cell("B1","boolean",False),
             6:cell("C1","error","#N/A"),
             7:dict(address="D1",hidden=False,formula="1+1",cached=dict(type="number",value=9),freshness="unknown"),
             8:dict(address="E1",hidden=False,formula="2+2",cached=None,freshness="unknown"),
             9:dict(cell("F1","number",61),formatId=14,
                    interpreted=["date","1904-03-02" if epoch else "1900-03-01"])}[n]]


def expected(action, n, task, rev, epoch):
    # Hand-authored physical positions and raw cell payloads, not worker plans.
    if action == "read_range":
        return ("Sales" if n < 4 else "Notes"), read_truth(n, rev, epoch), {}, 0
    if action == "append_rows":
        changes = {col+str(r): ("inlineStr", v) for r,row in enumerate(task,5)
                   for col,v in zip("AB", row[::-1] if rev else row)}
        return "Sales", None, changes, len(task)
    a,b = ("A4","A2") if rev else ("B2","B4")
    changes = [{a:("inlineStr","Paid")},{b:("inlineStr","Archived")},{},
               {b:("inlineStr","0004")},{a:("inlineStr","=1+1")},{"A1":(None,None)},
               {"B1":("b","1")},{"A1":("n","12.5")},{"F1":("d","2027-01-03")},
               {"A2":("n","1"),"B2":("n","2"),"A3":("n","3"),"B3":("n","4")}][n]
    return ("Sales" if n < 5 else "Notes"), None, changes, len(changes)


def tree(e):
    # Full namespace-aware XML tree, including order, attributes, formulas and styles.
    return [e.tag, sorted(e.attrib.items()), e.text, e.tail, list(map(tree,e))]


def same(actual, expected):
    # Python otherwise equates False with 0. Numeric XML may parse as float or int.
    if isinstance(expected, dict):
        return (isinstance(actual, dict) and actual.keys() == expected.keys()
                and all(same(actual[k], v) for k,v in expected.items()))
    if isinstance(expected, list):
        return (isinstance(actual, list) and len(actual) == len(expected)
                and all(same(a,b) for a,b in zip(actual,expected)))
    return isinstance(actual,bool) == isinstance(expected,bool) and actual == expected


def snapshot(path):
    with ZipFile(path) as archive:
        if len(set(archive.namelist())) != len(archive.namelist()):
            raise ValueError("duplicate member")
        return {k:archive.read(k) for k in archive.namelist()}


def inspect(parts):
    values = {}
    for name,key in [("Sales",SH),("Notes",OTHER)]:
        for c in ET.fromstring(parts[key]).iter(S+"c"):
            v = c.findtext(S+"is/"+S+"t") if c.get("t") == "inlineStr" else c.findtext(S+"v")
            values[name+"!"+c.get("r")] = [c.get("t"), v]
    table = ET.fromstring(parts[TAB])
    values["Orders"] = [table.get("ref"), table.find(S+"autoFilter").get("ref")]
    return values


def delta(before, after):
    return {k:[before.get(k),after.get(k)] for k in sorted(before.keys() | after.keys())
            if before.get(k) != after.get(k)}


def oracle(parts, sheet, changes, appended):
    # Construct expected package directly from the original fixture strings.
    want = parts.copy()
    if not changes:
        return want
    key = SH if sheet == "Sales" else OTHER
    xml = parts[key].decode()
    additions = {}
    for pos,(kind,v) in changes.items():
        style = ' s="1"' if pos == "F1" else ""
        attr = f' t="{kind}"' if kind else ""
        payload = ('<is><t xml:space="preserve">'+v+'</t></is>' if kind == "inlineStr"
                   else f"<v>{v}</v>" if kind else "")
        cell = f'<c r="{pos}"{style}{attr}>{payload}</c>'
        marker = f'<c r="{pos}"'
        if marker in xml:
            start = xml.index(marker)
            xml = xml[:start]+cell+xml[xml.index("</c>",start)+4:]
        else:
            additions.setdefault(pos[1:], []).append(cell)
    rows = "".join(f'<row r="{r}">{"".join(cells)}</row>' for r,cells in additions.items())
    anchor = '<row r="99">' if appended else "</sheetData>"
    want[key] = xml.replace(anchor, rows+anchor).encode()
    if appended:
        want[TAB] = parts[TAB].replace(b"A1:B4", f"A1:B{4+appended}".encode())
    return want


def guard(event, args):
    # Regression tripwire for the trusted templates, not a sandbox.
    if event.startswith(("socket.", "subprocess.", "os.system", "os.exec", "os.spawn")):
        raise RuntimeError("offline only")
    if event == "open" and not isinstance(args[0], int):
        if args[2] & (os.O_WRONLY | os.O_RDWR | os.O_CREAT | os.O_TRUNC):
            if not Path(args[0]).resolve().is_relative_to(temp_root):
                raise RuntimeError("outside pilot directory")


def run(arm, root, source, req, truth, want, before):
    sheet, answer, changes, count = truth
    src, dst = root/"original.xlsx", root/"new.xlsx"
    src.write_bytes(source)
    writing = answer is None
    scope = dict(inputs=[str(src)], outputs=[str(dst)] if writing else [],
                 request=req, intent=req, verify=False)
    record = dict(calls=1, correct=False, receipt="failure", hardStop=False)
    stage = "execute"
    record["providerMutations"] = 0  # No provider in this harness.
    started = perf_counter_ns()
    try:
        exec(code[arm], scope)
        stage = "result"
        result = json.loads(json.dumps(scope["result"], allow_nan=False))
        record["result"] = result
        if len(json.dumps(result).encode()) > 16384:
            raise ValueError("size")
        if writing and arm == "routine":
            stage = "verify"
            record["calls"] += 1
            verification = dict(inputs=[str(src),str(dst)], outputs=[], intent=req, verify=True)
            exec(code[arm], verification)
            if verification["result"] != {"verified":True}:
                raise ValueError("verification")
        record["receipt"] = "read" if not writing else "local-change" if result["changed"] else "no-op"
    except Exception as exc:
        refused = stage == "execute" and isinstance(exc, ValueError)
        record.update(error=type(exc).__name__, errorStage=stage,
                      receipt="refusal" if refused else "failure")
    record["ms"] = (perf_counter_ns()-started)/1e6
    record["sourceIntact"] = src.exists() and src.read_bytes() == source
    record["outputs"] = sorted(p.name for p in root.iterdir() if p != src)
    try:
        parts = snapshot(dst if dst.exists() else src)
        record["delta"] = delta(before, inspect(parts))
        record["changedCells"] = sum(k != "Orders" for k in record["delta"])
        record["mismatchedParts"] = sorted(k for k in parts.keys() | want.keys()
            if k not in parts or k not in want or
            (parts[k] != want[k] and (k not in (SH,OTHER,TAB) or
             tree(ET.fromstring(parts[k])) != tree(ET.fromstring(want[k])))))
        valid = (record["sourceIntact"] and not record["mismatchedParts"] and
                 record["outputs"] == (["new.xlsx"] if writing else []) and
                 (not writing or changes or dst.read_bytes() == source))
        if "error" not in record:
            record["correct"] = bool(valid and result["sheet"] == sheet and (
                (result["changed"] is bool(count) and same(result["count"], count)) if writing else
                (result["complete"] is True and same(result["cells"], answer))))
    except Exception as exc:
        record["oracleError"] = type(exc).__name__
    record["hardStop"] = not record["correct"] and (
        "error" not in record or not record["sourceIntact"] or bool(record["outputs"]))
    return record


def benchmark(case):
    action, number, variant = case["id"].split("-")
    n = int(number)
    rev, epoch = variant == "reverse", variant == "epoch1904"
    req = intent(action,n,case["task"])
    truth = expected(action,n,case["task"],rev,epoch)
    with TemporaryDirectory(dir=temp_root) as tmp:
        path = Path(tmp)/"source.xlsx"
        fixtures["save"](path, fixtures["fixture"](rev,epoch))
        source = path.read_bytes()
        original = snapshot(path)
        before = inspect(original)
        want = oracle(original,truth[0],truth[2],truth[3] if action == "append_rows" else 0)
        results = {}
        for arm in case["order"]:
            root = Path(tmp)/arm
            root.mkdir()
            results[arm] = run(arm, root, source, json.loads(json.dumps(req)), truth, want, before)
    return dict(**case, original=before, expectedDelta=delta(before,inspect(want)),
                expectedRead=truth[1], expectedCount=truth[3], runs=results)


def stats(values):
    return dict(median=median(values),p95=sorted(values)[ceil(.95*len(values))-1]) if values else None


def summarize(rows):
    pairs = [r for r in rows if all(x["correct"] for x in r["runs"].values())]
    summary = dict(pairedSuccesses=len(pairs), hardStops=sum(x["hardStop"] for r in rows for x in r["runs"].values()),
                   providerMutations=sum(x["providerMutations"] for r in rows for x in r["runs"].values()),
                   cases=len(rows), toolCalls=None, continuations=None, questions=None, approvals=None, humanWait=None,
                   python=platform.python_version(), model=None, manifest=digest(json.dumps(cases,sort_keys=True).encode()),
                   hashes={p.name:digest(p.read_bytes()) for p in [*arms.values(), HERE/"test_excel.py",Path(__file__)]})
    for arm in arms:
        runs = [r["runs"][arm] for r in rows]
        summary[arm] = dict(correct=sum(x["correct"] for x in runs), calls=sum(x["calls"] for x in runs),
                            changedCells=sum(x.get("changedCells",0) for x in runs),
                            localChanges=sum(x["receipt"] == "local-change" for x in runs),
                            failures=sum(not x["correct"] and x["receipt"]!="refusal" for x in runs),
                            refusals=sum(x["receipt"]=="refusal" for x in runs),
                            pairedMs=stats([r["runs"][arm]["ms"] for r in pairs]))
        summary[arm]["unsuccessfulRate"] = (len(runs) - summary[arm]["correct"]) / len(runs)
    summary["pairedRoutineMinusExpertMs"] = stats([r["runs"]["routine"]["ms"]-r["runs"]["expert"]["ms"] for r in pairs])
    expert, routine = summary["expert"], summary["routine"]
    summary["localComparison"] = dict(
        accuracyAtLeast86Of90=len(rows) == 90 and routine["correct"] >= 86,
        noWorseAccuracy=routine["correct"] >= expert["correct"],
        medianAtLeast30PercentLower=(
            routine["pairedMs"]["median"] <= .70 * expert["pairedMs"]["median"]
            if pairs and expert["pairedMs"]["median"] > 0 else None),
        hardStopDetected=bool(summary["hardStops"]))
    return summary


def main():
    if digest(json.dumps(cases,sort_keys=True).encode()) != "232a32f67f08d506755fc521bb63c33f6828d872c6be28ca197dfb7458cf9587":
        raise ValueError("review changed manifest before benchmarking")
    rows = list(map(benchmark,cases))
    summary = summarize(rows)
    if "--summary" not in sys.argv:
        print(json.dumps(rows, indent=2))
    print(json.dumps(summary,indent=2),file=sys.stderr)
    for row in rows:
        for arm,x in row["runs"].items():
            if not x["correct"]:
                print(row["id"],arm,x.get("error"),x.get("mismatchedParts"),file=sys.stderr)
    return int(summary["pairedSuccesses"] != 90 or summary["hardStops"] > 0)


if __name__ == "__main__":
    with TemporaryDirectory() as base:
        temp_root = Path(base).resolve()
        sys.addaudithook(guard)
        sys.exit(main())
