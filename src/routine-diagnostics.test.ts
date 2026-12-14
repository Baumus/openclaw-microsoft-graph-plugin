import { execFileSync } from "node:child_process";
import { expect, it } from "vitest";
import { excelRefusal, routineProgram } from "./routine-schema.js";

// Reuse the worker's synthetic fixtures, never a downloaded document.
const run = `
import json,sys,runpy,tempfile,pathlib
f=runpy.run_path("scripts/test_excel.py")
code,mode,write=json.load(sys.stdin)
parts=f["fixture"]()
if mode=="duplicate":
    parts[f["SH"]]=parts[f["SH"]].replace("0018","0017")
if mode=="drawing":
    parts["xl/drawings/private.xml"]="<drawing/>"
if mode=="broken":
    parts[f["SH"]]="<broken"
with tempfile.TemporaryDirectory() as d:
    src=pathlib.Path(d)/"private.xlsx"
    out=pathlib.Path(d)/"candidate.xlsx"
    f["save"](src,parts)
    before=src.read_bytes()
    scope=dict(inputs=[str(src)],outputs=[str(out)] if write else [])
    try:
        exec(code,scope)
    except Exception:
        if mode!="broken": raise
        print("null")
    else:
        assert src.read_bytes()==before
        assert out.read_bytes()==before if write else not out.exists()
        print(json.dumps(scope["result"]))
`;

const read = {action:"read_range", table:"Orders", columns:["Status"],
  key:{column:"ID", value:{type:"text", value:"0017"}}};
const edit = {...read, action:"set_values", values:[[{type:"text", value:"private"}]]};

async function execute(intent: object, mode: string, write: boolean) {
  const code = await routineProgram(intent, false);
  return JSON.parse(execFileSync("python3", ["-I", "-S", "-B", "-c", run], {
    input: JSON.stringify([code, mode, write]), encoding:"utf8",
  }));
}

it.each([
  {intent:read, mode:"duplicate", write:false, code:"key_ambiguous", hint:"unique"},
  {intent:edit, mode:"duplicate", write:true, code:"key_ambiguous", hint:"hidden"},
  {intent:edit, mode:"drawing", write:true, code:"unsupported_fidelity", hint:"Excel"},
  {intent:{...read, table:"private"}, mode:"missing", write:false, code:"target_missing", hint:"exact"},
])("returns a closed refusal for $mode (write=$write)", async ({intent, mode, write, code, hint}) => {
  const reply = await execute(intent, mode, write);
  expect(reply).toEqual({excelRefusal:code});
  const result = excelRefusal(reply);
  expect(result).toEqual({ok:false, error:"excel_"+code, writeAttempted:false, safeToRetry:false,
    guidance:expect.stringContaining(hint)});
  expect(JSON.stringify(result)).not.toMatch(/private|Orders|0017|Status|Traceback/);
});

it("leaves unclassified worker errors and legacy results alone", async () => {
  expect(await execute(read, "broken", false)).toBeNull();
  expect(excelRefusal({changed:false})).toBeUndefined();
});

it("rejects unknown codes, inherited names, and extra fields without echoing them", () => {
  for (const result of [{excelRefusal:"private"}, {excelRefusal:"__proto__"}, {excelRefusal:"constructor"},
    {excelRefusal:["key_missing"]}, {excelRefusal:"key_missing", detail:"private"}]) {
    expect(() => excelRefusal(result)).toThrow(/^invalid_document_request$/);
  }
});
