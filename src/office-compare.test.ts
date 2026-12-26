import {execFileSync} from "node:child_process";
import {expect, test} from "vitest";
import {checkRoutine,routineProgram} from "./routine-schema.js";

async function compare(kind:string,a:string,b:string,offset=0,limit=25) {
  const code=await routineProgram({action:"compare_"+kind,offset,limit},false);
  const worker=`
import io,zipfile,json,sys
def fixture(text):
    f=io.BytesIO()
    with zipfile.ZipFile(f,"w") as z:
        if sys.argv[1]=="docx":
            z.writestr("word/document.xml",'<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>'+text+'</w:body></w:document>')
        else:
            ns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
            z.writestr("xl/workbook.xml",f'<workbook xmlns="{ns}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Test" r:id="r1"/></sheets></workbook>')
            z.writestr("xl/_rels/workbook.xml.rels",'<Relationships><Relationship Id="r1" Target="worksheets/s.xml" Type="x/worksheet"/></Relationships>')
            z.writestr("xl/worksheets/s.xml",f'<worksheet xmlns="{ns}"><sheetData><row>'+text+'</row></sheetData></worksheet>')
    return f
inputs=list(map(fixture,json.load(sys.stdin)))
`;
  return JSON.parse(execFileSync("python3",["-IB","-c",worker+code+"\nprint(json.dumps(result))",kind],{input:JSON.stringify([a,b])}).toString());
}
const p=(s:string)=>'<w:p><w:r><w:t>'+s+'</w:t></w:r></w:p>';
const heading=p("A").replace("<w:p>",'<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>');
const cell=(s:string)=>"<w:tbl><w:tr><w:tc>"+p(s)+"</w:tc></w:tr></w:tbl>";
test("locations, repeated headings, deterministic pages and insert/delete",async()=>{
  const a=heading+p("old")+heading+cell("x"), b=heading+p("new")+heading+cell("y");
  const first=await compare("docx",a,b,0,1);
  expect(first).toMatchObject({nextOffset:1,ambiguousAlignment:true,changes:[{change:"modified",before:{section:1,position:2}}]});
  const second=await compare("docx",a,b,1,1);
  expect(second).toMatchObject({complete:true,changes:[{after:{section:3,position:4,row:1,column:1}}]});
  expect([...first.changes,...second.changes]).toEqual((await compare("docx",a,b)).changes);
  expect((await compare("docx",a,a+p("extra"))).changes[0].change).toBe("added");
  expect((await compare("docx",a+p("extra"),a)).changes[0].change).toBe("deleted");
});
test("oversized differences do not suppress later changes",async()=>{
  const page=await compare("docx",p("x")+cell("a"),p("y".repeat(15000))+cell("b"));
  expect(page).toMatchObject({incomplete:true,changes:[{omitted:true},{change:"modified"}]});
});
test("separates cache, formula, type and raw value",async()=>{
  const row=(f:string,v:string,t:string)=>'<c r="A1"><f>'+f+'</f><v>1</v></c><c r="B1"><f>1</f><v>'+v+'</v></c><c r="C1" t="'+t+'"><v>'+v+'</v></c>';
  const page=await compare("xlsx",row("1","1","n"),row("2","0","b"));
  expect(page.changes.map((i:any)=>[i.sheet,i.address,i.fields])).toEqual([["Test","A1",["formula"]],["Test","B1",["cache"]],["Test","C1",["type","value"]]]);
});
test("no save, wrong count or unbound continuation",()=>{
  const intent={action:"compare_xlsx"};
  expect(()=>checkRoutine({intent},1)).toThrow();
  expect(()=>checkRoutine({intent,replaceOriginal:true},2)).toThrow();
  expect(()=>checkRoutine({intent,copy:{rootLabel:"x",relativePath:"a.xlsx"}},2)).toThrow();
  expect(()=>checkRoutine({intent:{...intent,offset:1}},2)).toThrow();
});
test.each([["noBreakHyphen","‑"],["softHyphen","\u00ad"],["tab","\t"],["br","\n"],["cr","\n"]])("preserves %s in paragraphs and cells",async(tag,value)=>{
  const raw="non</w:t><w:"+tag+"/><w:t>profit";
  const page=await compare("docx",p(raw)+cell(raw),p("nonprofit")+cell("nonprofit"));
  const text="non"+value+"profit";
  expect(page.changes).toMatchObject([{before:{text}},{before:{text:[text]}}]);
});
