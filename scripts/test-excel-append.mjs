import {runJob} from "../documents/runner.mjs";
import assert from "node:assert/strict";
const image=process.env.GRAPH_DOCUMENT_IMAGE;
const seed=await runJob(image,{inputs:[], outputs:[{name:"in.xlsx"}],code:`import openpyxl
w=openpyxl.Workbook()
w.active.title="Grundlagen"
w.active["A1"]="old"
w.active["B65"]="=1+1"
w.save(outputs[0])`});
const job={inputs:[{name:"in.xlsx",data:seed.files[0]}],outputs:[{name:"out.xlsx",preserveFrom:0}],code:`import zipfile,openpyxl
with zipfile.ZipFile(inputs[0]) as z, zipfile.ZipFile(outputs[0],"w") as out:
    for n in z.namelist():
        b=z.read(n)
        if n=="xl/worksheets/sheet1.xml":
            b=b.replace(b'A1:B65',b'A1:B67').replace(b'</sheetData>',b'<row r="67"><c r="A67" t="inlineStr"><is><t>Test</t></is></c></row></sheetData>')
        out.writestr(n,b)
s=openpyxl.load_workbook(outputs[0])["Grundlagen"]
result=[s["A67"].value,s["B65"].value]`};
for (const output of [job.outputs[0],{name:"out.xlsx"}]) {
  assert.deepEqual((await runJob(image,{...job,outputs:[output]})).result,["Test","=1+1"]);
}
await assert.rejects(runJob(image,{...job,code:"open(outputs[0],'wb').write(b'bad')"}),e=>e.validationFailed===true);
console.log("XLSX append with/without source passed; corrupt XLSX refused");
