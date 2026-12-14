import { Type as T, type TProperties } from "typebox";
import { readFile } from "node:fs/promises";
import { compileToolParameterCheck } from "./tool-parameter-validation.js";

const guidance: Record<string,string> = {
  intent: "Choose exactly one fixed document operation.",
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
export const routineSchema=object({
  intent:T.Union([
    ...targets.flatMap(target=>[
      object({action:T.Literal("read_range"),...target}),
      object({action:T.Literal("set_values"),...target,values:matrix,expected:T.Optional(matrix)}),
    ]),
    object({action:T.Literal("append_rows"),table:name,columns,rows:matrix,uniqueKey:T.Optional(name)}),
    object({action:T.Literal("replace_text"),scope:T.Union([T.Literal("body"),T.Literal("tables")]),
      find:T.String({minLength:1,maxLength:1024}),replacement:T.String({maxLength:1024}),
      expectedCount:T.Optional(T.Integer({minimum:0,maximum:10000}))}),
    object({action:T.Literal("extract_pdf"),ranges:T.Optional(T.Array(object({start:page,end:page}),pages))}),
    object({action:T.Literal("merge_pdf"),parts:T.Array(T.Union([object({source}),object({source,start:page,end:page})]),pages)}),
  ]),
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
  const extension=i.action.endsWith("_pdf")?"pdf":i.action==="replace_text"?"docx":"xlsx";
  const write=i.action!=="read_range" && i.action!=="extract_pdf" && !(i.action==="replace_text" && i.expectedCount===undefined);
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

export async function routineProgram(intent:any,verify:boolean){
  const filename=intent.action.endsWith("_pdf")?"pdf":intent.action==="replace_text"?"word":"excel";
  const script=await readFile(new URL("../documents/"+filename+".py",import.meta.url),"utf8");
  // Keep the worker's module prologue intact (including possible future imports).
  const payload=Buffer.from(JSON.stringify(intent)).toString("base64");
  const code=`import json,base64\nintent=json.loads(base64.b64decode('${payload}'))\nverify=${verify?"True":"False"}\nexec(${JSON.stringify(script)})`;
  requireValid(Buffer.byteLength(code)<=32768);
  return code;
}
