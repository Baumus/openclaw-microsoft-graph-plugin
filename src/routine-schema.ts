import { comparisonProgram } from "./office-compare.js";
import { Type as T, type TProperties } from "typebox";
import { gzipSync } from "node:zlib";
import { readFile } from "node:fs/promises";
import { compileToolParameterCheck } from "./tool-parameter-validation.js";

const guidance: Record<string,string> = {
  pairVersion:"For continuation only: return the original result.pairVersion with both original inputs in order.",
  position: "Heading position from outline on this same documentId, not the page index.",
  criteria:"All conditions must match the same row. The range starts with unique text headers.",
  equals:"Exact typed value, including ISO date; formulas use only cached results.",
  contains:"Case-sensitive literal substring of a text cell.", blank:"Match absent or empty cells only.",
  offset:"Zero-based scan position. Resume at nextOffset on the same documentId and unchanged criteria.",
  limit:"Maximum items per page; a scan can stop before this limit.",
  intent: "Choose exactly one fixed document operation.",
  replaceOriginal: "Only for explicitly requested in-place XLSX edits. Requires one-time update approval; never combine with copy.",
  copy: "Explicit create-only destination. Omit for read or preview.",
  rootLabel: "Exact authorized destination root from capabilities.",
  relativePath: "New filename directly under that root.",
  sheet: "Exact worksheet name.", range: "Uppercase A1 cell or rectangle.",
  table: "Exact structured table name.", key: "Match exactly one record by typed value.",
  column: "Exact key column header.", columns: "Unique headers in requested order.",
  type: "Explicit scalar type or clear.", value: "Literal typed value; dates use YYYY-MM-DD.",
  values: "Rectangular matrix matching the target exactly.", expected: "Required prior values in target order.",
  rows: "Complete ordered batch in columns order.", uniqueKey: "Column to check for existing and incoming duplicates.",
  scope: "Limit matching to body paragraphs or table cells.", find: "Exact literal placeholder.",
  replacement: "Literal replacement text.", expectedCount: "Required match count; mismatch stops the change.",
  ranges: "Inclusive PDF page intervals.", start: "First page, counting from one.", end: "Last page inclusive.",
  parts: "Ordered PDF input selections.", source: "One-based index in inputs."
};
const object = <P extends TProperties>(fields:P) => {
  for (const [key, schema] of Object.entries(fields)) {
    const description = key === "action" ? "Fixed operation: " + Reflect.get(schema,"const") : guidance[key];
    Object.assign(fields, { [key]: Object.assign(Object.create(Object.getPrototypeOf(schema), Object.getOwnPropertyDescriptors(schema)), { description }) });
  }
  return T.Object(fields,{additionalProperties:false});
};
const name=T.String({minLength:1,maxLength:255});
const scalar=T.Union([
  object({type:T.Literal("text"),value:T.String({maxLength:4096})}),
  object({type:T.Literal("number"),value:T.Number()}),
  object({type:T.Literal("boolean"),value:T.Boolean()}),
  object({type:T.Literal("date"),value:T.String({pattern:"^[0-9]{4}-[0-9]{2}-[0-9]{2}$"})}),
]);
const bounded={minItems:1,maxItems:256};
const columns=T.Array(name,bounded);
const matrix=T.Array(T.Array(T.Union([scalar,object({type:T.Literal("clear")})]),bounded),bounded);
const targets:TProperties[]=[
  {sheet:name,range:T.String({pattern:"^[A-Z]{1,3}[1-9][0-9]{0,6}(:[A-Z]{1,3}[1-9][0-9]{0,6})?$"})},
  {table:name,key:object({column:name,value:scalar}),columns},
];
const page=T.Integer({minimum:1,maximum:1000000});
const pages={minItems:1,maxItems:32};
const source=T.Integer({minimum:1,maximum:11});
const lookupPage={offset:T.Optional(T.Integer({minimum:0,maximum:1048576})),limit:T.Optional(T.Integer({minimum:1,maximum:100}))};
const criteria=T.Array(T.Union([
  object({column:name,equals:scalar}),object({column:name,contains:name}),object({column:name,blank:T.Literal(true)})
]),{minItems:1,maxItems:16});
const wordPage={
  limit:T.Optional(T.Integer({minimum:1,maximum:100})),
  offset:T.Optional(T.Integer({minimum:0,maximum:120000})),
};
export const wordReadActions=["read_body","outline","read_section"];
export const routineSchema=object({
  intent:T.Union([
    ...(["compare_docx","compare_xlsx"] as const).map(action=>object({action:T.Literal(action),...lookupPage,pairVersion:T.Optional(T.String({pattern:"^[a-f0-9]{64}$"}))})),
    object({action:T.Literal("read_body"),...wordPage}),
    object({action:T.Literal("outline"),...wordPage}),
    object({action:T.Literal("read_section"),position:T.Integer({minimum:1,maximum:120000}),...wordPage}),
    object({action:T.Literal("discover_workbook"),...lookupPage}),
    object({action:T.Literal("find_rows"),table:name,criteria,...lookupPage}),
    object({action:T.Literal("find_rows"),...targets[0],criteria,...lookupPage}),
    ...targets.flatMap(target=>[
      object({action:T.Literal("read_range"),...target,...lookupPage}),
      object({action:T.Literal("set_values"),...target,values:matrix,expected:T.Optional(matrix)}),
    ]),
    object({action:T.Literal("append_rows"),table:name,columns,rows:matrix,uniqueKey:T.Optional(name)}),
    object({action:T.Literal("replace_text"),scope:T.Union([T.Literal("body"),T.Literal("tables")]),
      find:T.String({minLength:1,maxLength:1024}),replacement:T.String({maxLength:1024}),
      expectedCount:T.Optional(T.Integer({minimum:0,maximum:10000}))}),
    object({action:T.Literal("extract_pdf"),ranges:T.Optional(T.Array(object({start:page,end:page}),pages))}),
    object({action:T.Literal("merge_pdf"),parts:T.Array(T.Union([object({source}),object({source,start:page,end:page})]),pages)}),
  ]),
  replaceOriginal:T.Optional(T.Literal(true)),
  copy:T.Optional(object({rootLabel:name,relativePath:T.String({minLength:1,maxLength:1024,pattern:"^[^/\\\\]+$"})})),
});
Object.assign(routineSchema,{description:"One fixed offline operation on version-bound inputs, instead of code."});
const invalid=compileToolParameterCheck(routineSchema);
function requireValid(value:unknown):asserts value {
  if(!value) throw new Error("invalid_document_request");
}
export function checkRoutine(request:any,count:number){
  requireValid(!invalid(request));
  const {intent:i,copy}=request;
  if (i.action==="compare_docx" || i.action==="compare_xlsx") {
    requireValid(count===2 && !copy && !request.replaceOriginal && (!i.offset || i.pairVersion));
    return {extension:i.action.slice(8),write:false};
  }
  const extension=i.action.endsWith("_pdf")?"pdf":(wordReadActions.includes(i.action)||i.action==="replace_text")?"docx":"xlsx";
  const write=!wordReadActions.includes(i.action) && !["read_range","discover_workbook","find_rows"].includes(i.action) && i.action!=="extract_pdf" && !(i.action==="replace_text" && i.expectedCount===undefined);
  requireValid(!request.replaceOriginal || (!copy && write && extension==="xlsx"));
  requireValid(!copy || (write && copy.relativePath.endsWith("."+extension)));
  requireValid(i.action==="merge_pdf"?count>=1 && count<=11 && new Set(i.parts.map((p:any)=>p.source)).size===count && i.parts.every((p:any)=>p.source<=count):count===1);
  for(const p of i.parts??i.ranges??[]) requireValid(!p.start || p.start<=p.end);
  if(i.columns) requireValid(new Set(i.columns).size===i.columns.length);
  if(i.values || i.rows){
    const values=i.values??i.rows;
    const width=i.columns?.length??values[0].length;
    requireValid(values.length*width<=256 && values.every((row:any[])=>row.length===width));
    if(i.expected) requireValid(i.expected.length===values.length && i.expected.every((row:any[])=>row.length===width));
  }
  return {extension,write};
}

// Translate only known check() failures. Never send exception text or
// workbook-provided labels and advice back to the caller.
const refusals = {
  target_missing: {
    reasons: ["sheet not found", "table not found", "unknown column", "unknown key column", "missing columns"],
    guidance: "Confirm the exact sheet, table and column names. For append, supply every column.",
  },
  target_ambiguous: {
    reasons: ["ambiguous table", "need unique column names", "header mismatch"],
    guidance: "Ask for one table with unique matching headers. Do not guess the target.",
  },
  key_missing: {
    reasons: ["no exact match"],
    guidance: "Confirm the exact key column, value and scalar type. Do not append a replacement row.",
  },
  key_ambiguous: {
    reasons: ["ambiguous key", "formula key cannot establish uniqueness", "duplicate key; need unique discriminator"],
    guidance: "Ask for a non-formula key unique across all rows, including hidden rows. Do not choose the first match.",
  },
  key_conflict: {
    reasons: ["existing duplicate key", "key conflict"],
    guidance: "Reconcile duplicate keys in existing and incoming rows before requesting another append.",
  },
  prior_mismatch: {
    reasons: ["prior value mismatch"],
    guidance: "Read the current target and confirm the intended change. Do not drop the expected values.",
  },
  protected_target: {
    reasons: ["protected workbook", "protected sheet"],
    guidance: "Ask the workbook owner to handle the edit. Do not bypass protection.",
  },
  unsupported_target: {
    reasons: ["merged target", "array/shared formula range", "formula overwrite", "calculated column",
      "overlapping table", "occupied append range", "table header or totals", "requires simple header without totals",
      "sheet filter or sorted table", "nonstandard filter range", "date-formatted number", "cell metadata"],
    guidance: "Confirm a simple editable range or table without formulas, merges or conflicting layout. Otherwise edit in Excel.",
  },
  unsupported_fidelity: {
    reasons: ["active or unsupported workbook content", "external relationship", "drawing not qualified",
      "unsupported part (drawing, pivot, signature, macro, connection or other)", "unsupported XML extension",
      "unsupported XML declarations", "processing instruction", "escaped Excel text ambiguous"],
    guidance: "This routine cannot guarantee workbook fidelity. Use Excel or request a supported workbook; do not strip features automatically.",
  },
};
const reasonCodes = Object.fromEntries(Object.entries(refusals)
  .flatMap(([code, entry]) => entry.reasons.map(reason => [reason, code])));

export function excelRefusal(result: unknown) {
  if (!result || typeof result !== "object" || !Object.hasOwn(result, "excelRefusal")) return;
  const code = Reflect.get(result, "excelRefusal");
  requireValid(Object.keys(result).length === 1 && typeof code === "string" && Object.hasOwn(refusals, code));
  return {
    ok: false, error: "excel_" + code, writeAttempted: false, safeToRetry: false,
    guidance: "No remote write. " + refusals[code as keyof typeof refusals].guidance,
  };
}

const wordGuidance = {
  unsupported_fidelity: "Macros or signatures cannot be safely preserved by this routine. Edit in Word.",
  count_mismatch: "Run a count-only read in the same scope and confirm the intended count before editing.",
  fields_or_revisions: "Fields, revisions or range markup may span paragraphs. Review the document in Word.",
  protected_or_tracked: "Protection or revision tracking is present. Ask the owner to edit in Word.",
  unsupported_structure: "Use simple text runs in body paragraphs or top-level table cells. Edit complex markup in Word.",
  ambiguous_whitespace: "Whitespace in the selected scope is ambiguous. Check the formatting in Word.",
  limit_exceeded: "Document complexity, match count or replacement size exceeds routine limits. Narrow the edit.",
};

export function wordRefusal(result: unknown) {
  if (!result || typeof result !== "object" || !Object.hasOwn(result, "wordRefusal")) return;
  const code = Reflect.get(result, "wordRefusal");
  requireValid(Object.keys(result).length === 1 && typeof code === "string" && Object.hasOwn(wordGuidance, code));
  return {
    ok: false, error: "word_" + code, writeAttempted: false, safeToRetry: false,
    guidance: "No remote write. " + wordGuidance[code as keyof typeof wordGuidance],
  };
}

function excelProgram(script: string) {
  // Compress only the fixed module to preserve room for the original intent.
  const module = gzipSync(script).toString("base64");
  return `import gzip,shutil
try:
    exec(gzip.decompress(base64.b64decode('${module}')))
except ValueError as exc:
    frame=exc.__traceback__
    while frame.tb_next:
        frame=frame.tb_next
    if "check" not in globals() or frame.tb_frame.f_code is not check.__code__:
        raise
    code=${JSON.stringify(reasonCodes)}.get(str(exc))
    if not code:
        raise
    result={"excelRefusal":code}
    if outputs:
        shutil.copyfile(inputs[0],outputs[0])`;
}

export async function routineProgram(intent:any,verify:boolean){
  if (intent.action==="compare_docx" || intent.action==="compare_xlsx") {
    requireValid(!verify);
    return "import json,base64\nintent=json.loads(base64.b64decode('"+Buffer.from(JSON.stringify(intent)).toString("base64")+"'))\n"+comparisonProgram;
  }
  const filename=intent.action.endsWith("_pdf")?"pdf":(wordReadActions.includes(intent.action)||intent.action==="replace_text")?"word":"excel";
  const script=await readFile(new URL("../documents/"+filename+".py",import.meta.url),"utf8");
  // Keep the worker's module prologue intact (including possible future imports).
  const payload=Buffer.from(JSON.stringify(intent)).toString("base64");
  const code=`import json,base64\nintent=json.loads(base64.b64decode('${payload}'))\nverify=${verify?"True":"False"}\n${filename==="excel" ? excelProgram(script) : "exec("+JSON.stringify(script)+")"}`;
  requireValid(Buffer.byteLength(code)<=32768);
  return code;
}
