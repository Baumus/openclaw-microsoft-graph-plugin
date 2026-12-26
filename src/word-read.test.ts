import {execFileSync} from "node:child_process";
import {expect,it} from "vitest";
import {routineProgram} from "./routine-schema.js";

const harness = `
import json,sys,tempfile,pathlib,zipfile
code,body=json.load(sys.stdin)
with tempfile.TemporaryDirectory() as d:
    src=pathlib.Path(d)/"input.docx"
    with zipfile.ZipFile(src,"w") as z:
        z.writestr("[Content_Types].xml",'<Types><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')
        z.writestr("_rels/.rels",'<Relationships><Relationship Type="urn:test/officeDocument" Target="word/document.xml"/></Relationships>')
        z.writestr("word/document.xml",'<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>'+body+'</w:body></w:document>')
    before=src.read_bytes()
    scope=dict(inputs=[str(src)],outputs=[])
    exec(code,scope)
    assert src.read_bytes()==before and list(src.parent.iterdir())==[src]
    print(json.dumps(scope["result"]))
`;
async function read(body:string,intent:object){
  return JSON.parse(execFileSync("python3",["-I","-c",harness],{
    input:JSON.stringify([await routineProgram(intent,false),body]),encoding:"utf8",timeout:5000
  }));
}
const p=(text:string,n=0)=>'<w:p>'+(n?'<w:pPr><w:pStyle w:val="Heading'+n+'"/></w:pPr>':'')+'<w:r><w:t>'+text+'</w:t></w:r></w:p>';
const table=(s:string)=>'<w:tbl><w:tr><w:tc>'+p(s)+'</w:tc></w:tr></w:tbl>';
it("pages nested sections by position without matching the first duplicate title",async()=>{
  const body=p("before")+p("A",1)+p("B",2)+table("Grüße")+p("A",1)+p("C",1);
  expect((await read(body,{action:"outline"})).blocks.map((b:any)=>[b.position,b.ancestors])).toEqual([[2,[]],[3,[2]],[5,[]],[6,[]]]);
  const first=await read(body,{action:"read_section",position:2,limit:2});
  expect(first).toMatchObject({truncated:true,nextOffset:2,blocks:[{position:2},{position:3}]});
  expect(await read(body,{action:"read_section",position:2,offset:first.nextOffset})).toMatchObject({truncated:false,blocks:[{position:4,rows:[["Grüße"]]}]});
  expect((await read(body,{action:"read_section",position:5})).blocks).toHaveLength(1);
  expect((await read(body,{action:"read_body"})).blocks[0].text).toBe("before");
});
it("flags omitted and unsupported blocks without inventing sections",async()=>{
  expect((await read(p("plain"),{action:"outline"})).blocks).toEqual([]);
  expect(await read(table("a".repeat(15000))+"<w:altChunk/>",{action:"read_body"})).toMatchObject({
    incomplete:true,blocks:[{omitted:"block_size_limit"},{kind:"unsupported"}]
  });
});
it("keeps paragraph boundaries inside cells",async()=>{
  const body="<w:tbl><w:tr><w:tc>"+p("Account")+p("")+p("123")+"</w:tc></w:tr></w:tbl>";
  expect(await read(body,{action:"read_body"})).toMatchObject({incomplete:false,blocks:[{rows:[["Account\n\n123"]]}]});
});
it("does not flatten both halves of a tracked move",async()=>{
  const run="<w:r><w:t>moved</w:t></w:r>";
  const body="<w:p><w:moveFrom>"+run+"</w:moveFrom></w:p><w:p><w:moveTo>"+run+"</w:moveTo></w:p>";
  const result=await read(body,{action:"read_body"});
  expect(result.incomplete).toBe(true);
  expect(result.blocks).toEqual([{position:1,kind:"unsupported"},{position:2,kind:"unsupported"}]);
});
it("resumes at the first unread block after the aggregate size limit",async()=>{
  const body=p("a".repeat(6500))+p("b".repeat(6500));
  const first=await read(body,{action:"read_body"});
  expect(first).toMatchObject({nextOffset:1,truncated:true,blocks:[{position:1}]});
  expect(await read(body,{action:"read_body",offset:first.nextOffset})).toMatchObject({nextOffset:null,truncated:false,blocks:[{position:2}]});
});
it("preserves nonbreaking hyphens in paragraphs and table cells",async()=>{
  const word="non</w:t><w:noBreakHyphen/><w:t>profit";
  expect(await read(p(word)+table(word),{action:"read_body"})).toMatchObject({
    incomplete:false,blocks:[{text:"non‑profit"},{rows:[["non‑profit"]]}]
  });
});
