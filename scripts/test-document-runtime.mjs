#!/usr/bin/env node
// GRAPH_DOCUMENT_IMAGE=<64 hex image id> node --test scripts/test-document-runtime.mjs
import assert from "node:assert/strict";
import test from "node:test";
import { runJob } from "../documents/runner.mjs";

const image = process.env.GRAPH_DOCUMENT_IMAGE;
assert.match(image ?? "", /^[a-fA-F0-9]{64}$/, "Explicit image ID required");
const MiB = 1024 * 1024;
const inp = (name, data) => ({ name, data });
const out = (name, preserveFrom) =>
  preserveFrom === undefined ? { name } : { name, preserveFrom };
const b64 = (s) => Buffer.from(s).toString("base64");

async function invoke(t, request, timeout = 60_000) {
  const controller = new AbortController();
  const abort = () => controller.abort(t.signal.reason);
  t.signal.addEventListener("abort", abort, { once: true });
  if (t.signal.aborted) abort();
  const timer = setTimeout(() => controller.abort(new Error("E2E deadline")), timeout);
  try {
    return await runJob(image, request, controller.signal);
  } finally {
    clearTimeout(timer);
    t.signal.removeEventListener("abort", abort);
  }
}

async function run(t, code, inputs = [], outputs = [], timeout) {
  const response = await invoke(t, { code, inputs, outputs }, timeout);
  assert.ok(response && typeof response === "object");
  assert.ok(Array.isArray(response.files));
  assert.equal(response.files.length, outputs.length);
  let total = 0;
  for (const data of response.files) {
    assert.equal(typeof data, "string");
    const bytes = Buffer.from(data, "base64");
    assert.equal(bytes.toString("base64"), data);
    assert.ok(bytes.length <= 16 * MiB);
    total += bytes.length;
  }
  assert.ok(total <= 24 * MiB);
  const serialized = JSON.stringify(response.result);
  assert.equal(typeof serialized, "string");
  assert.ok(Buffer.byteLength(serialized) <= 16384);
  return response;
}

// A timeout is a test failure, not evidence that malformed input was rejected.
async function reject(t, request, timeout = 20_000) {
  const deadline = AbortSignal.timeout(timeout);
  const signal = AbortSignal.any([t.signal, deadline]);
  await assert.rejects(() => runJob(image, request, signal));
  assert.equal(deadline.aborted, false, "Rejection must precede deadline");
  assert.equal(t.signal.aborted, false);
}

const workbook = `
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.chart import BarChart, Reference
from openpyxl.worksheet.table import Table
w = Workbook()
s = w.active
s.title = 'Sales'
for row in [('Product','Units','Price','Total'),('Alpha',2,3,'=B2*C2'),('Beta',4,5,'=B3*C3')]:
    s.append(row)
s['D2'].font = Font(name='Calibri', bold=True, color='FF123456')
s['D2'].fill = PatternFill('solid', fgColor='FFFFFF00')
s['D2'].alignment = Alignment(horizontal='right')
s['D2'].number_format = '#,##0.00'
s.freeze_panes = 'B2'
s.column_dimensions['A'].width = 28
s.merge_cells('F1:G1')
s['F1'] = 'Keep merged label'
s.add_table(Table(displayName='SalesTable', ref='A1:D3'))
chart = BarChart()
chart.add_data(Reference(s, min_col=2, min_row=1, max_row=3), titles_from_data=True)
s.add_chart(chart, 'I2')
w.create_sheet('Notes')['A1'] = 'Keep notes'
w.save(outputs[0])
result = None
`;

test(
  "synthetic document runtime E2E",
  {
    timeout: 1_200_000,
    concurrency: false,
  },
  async (t) => {
    await t.test(
      "JSON, stdout isolation, fresh container per step",
      {
        timeout: 60_000,
      },
      async (t) => {
        const first = await run(
          t,
          `
from pathlib import Path
Path('/tmp/graph_e2e_marker').write_text('synthetic')
print('Synthetic stdout must not corrupt protocol')
result = {'nested': [None, True, 3, 'Grüße']}
`,
        );
        assert.deepEqual(first.result, { nested: [null, true, 3, "Grüße"] });
        const second = await run(
          t,
          `
from pathlib import Path
result = not Path('/tmp/graph_e2e_marker').exists()
`,
        );
        assert.equal(second.result, true);
      },
    );

    await t.test(
      "Excel edit preserves formulas/styles/table/chart/sheets",
      {
        timeout: 120_000,
      },
      async (t) => {
        const seed = await run(t, workbook, [], [out("source.xlsx")]);
        const edited = await run(
          t,
          `
from openpyxl import load_workbook
w = load_workbook(inputs[0])
assert w['Sales']['B2'].value == 2
# Preserve the original chart XML verbatim instead of reserializing drawings.
from zipfile import ZipFile
with ZipFile(inputs[0]) as src, ZipFile(outputs[0], 'w') as dst:
    for part in src.namelist():
        data = src.read(part)
        if part == 'xl/worksheets/sheet1.xml':
            data = data.replace(b'<v>2</v>', b'<v>7</v>', 1)
        dst.writestr(part, data)
assert load_workbook(outputs[0])['Sales']['B2'].value == 7
result = None
`,
          [inp("source.xlsx", seed.files[0])],
          [out("edited.xlsx", 0)],
        );
        const checked = await run(
          t,
          `
from openpyxl import load_workbook
w = load_workbook(inputs[0], data_only=False)
s = w['Sales']
c = s['D2']
result = {
    'units': s['B2'].value, 'formula': c.value,
    'other_formula': s['D3'].value, 'bold': c.font.bold,
    'font': c.font.name, 'color': c.font.color.rgb,
    'fill': c.fill.fgColor.rgb, 'format': c.number_format,
    'alignment': c.alignment.horizontal, 'freeze': s.freeze_panes,
    'width': s.column_dimensions['A'].width,
    'merges': sorted(str(x) for x in s.merged_cells.ranges),
    'tables': list(s.tables), 'charts': len(s._charts),
    'notes': w['Notes']['A1'].value
}
`,
          [inp("edited.xlsx", edited.files[0])],
        );
        assert.deepEqual(checked.result, {
          units: 7,
          formula: "=B2*C2",
          other_formula: "=B3*C3",
          bold: true,
          font: "Calibri",
          color: "FF123456",
          fill: "FFFFFF00",
          format: "#,##0.00",
          alignment: "right",
          freeze: "B2",
          width: 28,
          merges: ["F1:G1"],
          tables: ["SalesTable"],
          charts: 1,
          notes: "Keep notes",
        });
      },
    );

    await t.test("pandas XLSX merge", { timeout: 120_000 }, async (t) => {
      const seed = await run(
        t,
        `
import pandas as pd
pd.DataFrame({'id':[1,2], 'name':['Alpha','Beta']}).to_excel(outputs[0], index=False)
pd.DataFrame({'id':[2,1], 'amount':[40,20]}).to_excel(outputs[1], index=False)
result = None
`,
        [],
        [out("names.xlsx"), out("amounts.xlsx")],
      );
      const merged = await run(
        t,
        `
import pandas as pd
a, b = [pd.read_excel(p) for p in inputs]
a.merge(b, on='id', validate='one_to_one').sort_values('id').to_excel(outputs[0], index=False)
result = None
`,
        [inp("names.xlsx", seed.files[0]), inp("amounts.xlsx", seed.files[1])],
        [out("merged.xlsx")],
      );
      const checked = await run(
        t,
        `
import pandas as pd
result = pd.read_excel(inputs[0]).to_dict(orient='records')
`,
        [inp("merged.xlsx", merged.files[0])],
      );
      assert.deepEqual(checked.result, [
        { id: 1, name: "Alpha", amount: 20 },
        { id: 2, name: "Beta", amount: 40 },
      ]);
    });

    await t.test(
      "new workbook has real table/chart parts",
      {
        timeout: 90_000,
      },
      async (t) => {
        const seed = await run(t, workbook, [], [out("chart.xlsx")]);
        const checked = await run(
          t,
          `
from openpyxl import load_workbook
from zipfile import ZipFile
w = load_workbook(inputs[0])
with ZipFile(inputs[0]) as z:
    parts = z.namelist()
result = {
    'table': w['Sales'].tables['SalesTable'].ref,
    'charts': len(w['Sales']._charts),
    'chart_xml': 'xl/charts/chart1.xml' in parts,
    'table_xml': 'xl/tables/table1.xml' in parts
}
`,
          [inp("chart.xlsx", seed.files[0])],
        );
        assert.deepEqual(checked.result, {
          table: "A1:D3",
          charts: 1,
          chart_xml: true,
          table_xml: true,
        });
      },
    );

    await t.test(
      "DOCX table edit and LibreOffice PDF conversion",
      {
        timeout: 210_000,
      },
      async (t) => {
        const seed = await run(
          t,
          `
from docx import Document
d = Document()
d.add_heading('Synthetic report', 0)
d.add_paragraph().add_run('Keep bold').bold = True
table = d.add_table(rows=2, cols=2)
for row, values in zip(table.rows, [('Item','Count'),('Alpha','2')]):
    for cell, value in zip(row.cells, values):
        cell.text = value
d.save(outputs[0])
result = None
`,
          [],
          [out("report.docx")],
        );
        const edited = await run(
          t,
          `
from docx import Document
d = Document(inputs[0])
d.tables[0].cell(1,1).text = '12345'
d.save(outputs[0])
result = None
`,
          [inp("report.docx", seed.files[0])],
          [out("edited.docx")],
        );
        const checked = await run(
          t,
          `
from docx import Document
d = Document(inputs[0])
result = {
    'cells': [[c.text for c in r.cells] for r in d.tables[0].rows],
    'title': d.paragraphs[0].text,
    'bold': d.paragraphs[1].runs[0].bold
}
`,
          [inp("edited.docx", edited.files[0])],
        );
        assert.deepEqual(checked.result, {
          cells: [
            ["Item", "Count"],
            ["Alpha", "12345"],
          ],
          title: "Synthetic report",
          bold: true,
        });
        const pdf = await run(
          t,
          `
import subprocess, pathlib, tempfile, shutil
directory = tempfile.mkdtemp(prefix='lo-output-')
profile = pathlib.Path(tempfile.mkdtemp(prefix='lo-profile-')).as_uri()
subprocess.run([
    'libreoffice', '-env:UserInstallation=' + profile,
    '--headless', '--convert-to', 'pdf', '--outdir', directory, inputs[0]
], check=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=90)
files = list(pathlib.Path(directory).glob('*.pdf'))
assert len(files) == 1
shutil.copyfile(files[0], outputs[0])
result = None
`,
          [inp("edited.docx", edited.files[0])],
          [out("report.pdf")],
          110_000,
        );
        const extracted = await run(
          t,
          `
from pypdf import PdfReader
r = PdfReader(inputs[0])
text = '\\n'.join(p.extract_text() for p in r.pages)
result = {'pages': len(r.pages), 'title': 'Synthetic report' in text, 'value': '12345' in text}
`,
          [inp("report.pdf", pdf.files[0])],
        );
        assert.deepEqual(extracted.result, { pages: 1, title: true, value: true });
      },
    );

    await t.test(
      "PPTX edit retains notes/table/formatting/slide count",
      {
        timeout: 120_000,
      },
      async (t) => {
        const seed = await run(
          t,
          `
from pptx import Presentation
from pptx.util import Inches
p = Presentation()
s = p.slides.add_slide(p.slide_layouts[6])
box = s.shapes.add_textbox(Inches(1), Inches(1), Inches(7), Inches(1))
r = box.text_frame.paragraphs[0].add_run()
r.text = 'Original'
r.font.bold = True
s.notes_slide.notes_text_frame.text = 'Keep notes'
table = s.shapes.add_table(2, 2, Inches(1), Inches(3), Inches(5), Inches(2)).table
table.cell(0,0).text = 'Keep table'
p.slides.add_slide(p.slide_layouts[6])
p.save(outputs[0])
result = None
`,
          [],
          [out("slides.pptx")],
        );
        const edited = await run(
          t,
          `
from pptx import Presentation
p = Presentation(inputs[0])
p.slides[0].shapes[0].text_frame.paragraphs[0].runs[0].text = 'Edited'
p.save(outputs[0])
result = None
`,
          [inp("slides.pptx", seed.files[0])],
          [out("edited.pptx")],
        );
        const checked = await run(
          t,
          `
from pptx import Presentation
p = Presentation(inputs[0])
s = p.slides[0]
r = s.shapes[0].text_frame.paragraphs[0].runs[0]
result = {
    'slides': len(p.slides), 'title': r.text, 'bold': r.font.bold,
    'notes': s.notes_slide.notes_text_frame.text,
    'table': s.shapes[1].table.cell(0,0).text
}
`,
          [inp("edited.pptx", edited.files[0])],
        );
        assert.deepEqual(checked.result, {
          slides: 2,
          title: "Edited",
          bold: true,
          notes: "Keep notes",
          table: "Keep table",
        });
      },
    );

    await t.test(
      "ten distinct PDFs analyzed together",
      {
        timeout: 150_000,
      },
      async (t) => {
        const inputs = [];
        // Eight-output cap requires two fixture-generation steps.
        for (const offset of [0, 5]) {
          const seed = await run(
            t,
            `
from reportlab.pdfgen.canvas import Canvas
for i, path in enumerate(outputs):
    c = Canvas(path)
    c.drawString(72, 720, 'Synthetic invoice %d amount %d' % (i + ${offset}, (i + ${offset} + 1) * 10))
    c.save()
result = None
`,
            [],
            Array.from({ length: 5 }, (_, i) => out(`invoice${i + offset}.pdf`)),
          );
          inputs.push(...seed.files.map((data, i) => inp(`invoice${i + offset}.pdf`, data)));
        }
        const checked = await run(
          t,
          `
from pypdf import PdfReader
import re
rows = []
for path in inputs:
    r = PdfReader(path)
    text = ' '.join(p.extract_text() for p in r.pages)
    m = re.search(r'invoice (\\d+) amount (\\d+)', text)
    assert m
    rows.append({'id': int(m[1]), 'amount': int(m[2]), 'pages': len(r.pages)})
result = {'rows': rows, 'total': sum(r['amount'] for r in rows)}
`,
          inputs,
        );
        assert.deepEqual(checked.result, {
          rows: Array.from({ length: 10 }, (_, i) => ({ id: i, amount: (i + 1) * 10, pages: 1 })),
          total: 550,
        });
      },
    );

    await t.test(
      "German and English OCR of synthetic image-only scan",
      {
        timeout: 150_000,
      },
      async (t) => {
        const scan = await run(
          t,
          `
from PIL import Image, ImageDraw, ImageFont
from pathlib import Path
fonts = sorted(Path('/usr/share/fonts').rglob('LiberationSans-Regular.ttf'))
assert fonts, 'LiberationSans-Regular fixture font required'
im = Image.new('RGB', (2400, 1200), 'white')
draw = ImageDraw.Draw(im)
font = ImageFont.truetype(str(fonts[0]), 64)
for y, text in [
    (150, 'Rechnung Nummer 12345'),
    (300, 'Gesamtbetrag 250 Euro'),
    (500, 'English invoice number 67890'),
    (650, 'Payment received thank you')
]:
    draw.text((120,y), text, font=font, fill='black')
im.save(outputs[0], 'PDF', resolution=300)
result = None
`,
          [],
          [out("scan.pdf")],
        );
        const checked = await run(
          t,
          `
import subprocess
langs = subprocess.run(['tesseract','--list-langs'], check=True, capture_output=True, text=True).stdout.split()
assert 'deu' in langs and 'eng' in langs
subprocess.run(['pdftoppm','-singlefile','-r','300','-png',inputs[0],'/tmp/page'], check=True)
r = subprocess.run([
    'tesseract', '/tmp/page.png', 'stdout', '-l', 'deu+eng', '--psm', '6'
], check=True, capture_output=True, text=True, timeout=60)
text = r.stdout.lower()
result = {word: word in text for word in [
    'rechnung', '12345', 'gesamtbetrag', 'english', '67890', 'payment'
]}
`,
          [inp("scan.pdf", scan.files[0])],
          [],
          80_000,
        );
        assert.deepEqual(checked.result, {
          rechnung: true,
          12345: true,
          gesamtbetrag: true,
          english: true,
          67890: true,
          payment: true,
        });
      },
    );

    await t.test(
      "mixed inputs, ordered multiple outputs and reuse",
      {
        timeout: 150_000,
      },
      async (t) => {
        const seed = await run(
          t,
          `
from openpyxl import Workbook
from docx import Document
w = Workbook()
w.active['A1'] = 41
w.save(outputs[0])
d = Document()
d.add_paragraph('Synthetic memo')
d.save(outputs[1])
result = None
`,
          [],
          [out("source.xlsx"), out("source.docx")],
        );
        const edited = await run(
          t,
          `
from openpyxl import load_workbook
from docx import Document
w = load_workbook(inputs[0])
d = Document(inputs[1])
w.active['A1'].value += 1
d.add_paragraph('Answer ' + str(w.active['A1'].value))
d.save(outputs[0])
w.save(outputs[1])
result = {'answer': w.active['A1'].value}
`,
          [inp("source.xlsx", seed.files[0]), inp("source.docx", seed.files[1])],
          [out("answer.docx"), out("answer.xlsx", 0)],
        );
        assert.deepEqual(edited.result, { answer: 42 });
        const checked = await run(
          t,
          `
from openpyxl import load_workbook
from docx import Document
result = {
    'text': Document(inputs[0]).paragraphs[-1].text,
    'cell': load_workbook(inputs[1]).active['A1'].value
}
`,
          [inp("answer.docx", edited.files[0]), inp("answer.xlsx", edited.files[1])],
        );
        assert.deepEqual(checked.result, { text: "Answer 42", cell: 42 });
      },
    );

    await t.test("malformed job rejection", { timeout: 180_000 }, async (t) => {
      const base = { code: "result = None", inputs: [], outputs: [] };
      const cases = [
        ["traversal", { inputs: [inp("../bad.txt", b64("x"))] }],
        ["absolute path", { outputs: [out("/tmp/bad.txt")] }],
        ["uppercase extension", { outputs: [out("bad.XLSX")] }],
        ["newline name", { outputs: [out("bad.txt\n")] }],
        ["long basename", { outputs: [out(`${"x".repeat(64)}.txt`)] }],
        ["duplicate inputs", { inputs: [inp("a.txt", ""), inp("a.txt", "")] }],
        ["duplicate outputs", { outputs: [out("a.txt"), out("a.txt")] }],
        ["13 inputs", { inputs: Array.from({ length: 13 }, (_, i) => inp(`i${i}.txt`, "")) }],
        ["9 outputs", { outputs: Array.from({ length: 9 }, (_, i) => out(`o${i}.txt`)) }],
        ["bad base64", { inputs: [inp("a.txt", "%%%")] }],
        ["non-string code", { code: 7 }],
        ["UTF8 code overflow", { code: "# " + "ü".repeat(16384) }],
        ["negative preservation index", { outputs: [out("a.xlsx", -1)] }],
        ["absent preservation input", { outputs: [out("a.xlsx", 0)] }],
        [
          "fractional preservation index",
          {
            inputs: [inp("a.xlsx", b64("x"))],
            outputs: [out("b.xlsx", 0.5)],
          },
        ],
        [
          "unknown strict-preservation format",
          {
            code: 'open(outputs[0], "wb").write(open(inputs[0], "rb").read())\nresult = None',
            inputs: [inp("a.txt", b64("x"))],
            outputs: [out("b.txt", 0)],
          },
        ],
      ];
      for (const [label, patch] of cases) {
        await t.test(label, { timeout: 12_000 }, async (t) => {
          await reject(t, { ...base, ...patch }, 10_000);
        });
      }
    });

    await t.test("input byte limits", { timeout: 45_000 }, async (t) => {
      const cases = [
        [inp("large.txt", Buffer.alloc(16 * MiB + 1, 120).toString("base64"))],
        ["a", "b", "c"].map((name) =>
          inp(`${name}.txt`, Buffer.alloc(8 * MiB + 1, 120).toString("base64")),
        ),
      ];
      for (const inputs of cases) {
        await reject(t, { code: "result = None", inputs, outputs: [] }, 15_000);
      }
    });

    await t.test(
      "invalid documents, missing output and resource overflow",
      {
        timeout: 240_000,
      },
      async (t) => {
        const cases = [
          ["missing file", "result = None", [out("missing.xlsx")]],
          [
            "invalid XLSX",
            'open(outputs[0], "wb").write(b"not XLSX")\nresult = None',
            [out("bad.xlsx")],
          ],
          [
            "invalid PDF",
            'open(outputs[0], "wb").write(b"not PDF")\nresult = None',
            [out("bad.pdf")],
          ],
          ["unsafe integer", "result = 2**53 + 1", []],
          ["numeric overflow", "result = 10**400", []],
          ["output symlink", 'import os; os.symlink("/etc/hosts",outputs[0])', [out("bad.txt")]],
          ["non-JSON result", "result = {1, 2}", []],
          ["nonfinite result", 'result = float("nan")', []],
          ["result overflow", 'result = "x" * 16385', []],
          [
            "individual output overflow",
            'open(outputs[0], "wb").write(b"x" * (16 * 1024 * 1024 + 1))\nresult = None',
            [out("large.txt")],
          ],
          [
            "aggregate output overflow",
            '[open(p, "wb").write(b"x" * (9 * 1024 * 1024)) for p in outputs]\nresult = None',
            [out("a.txt"), out("b.txt"), out("c.txt")],
          ],
          [
            "file-size resource limit",
            'open(outputs[0], "wb").write(b"x" * (33 * 1024 * 1024))\nresult = None',
            [out("huge.txt")],
          ],
        ];
        for (const [label, code, outputs] of cases) {
          await t.test(label, { timeout: 25_000 }, async (t) => {
            await reject(t, { code, inputs: [], outputs }, 20_000);
          });
        }
      },
    );

    await t.test(
      "agent controls XLSX formula, style, sheet and chart edits",
      {
        timeout: 180_000,
      },
      async (t) => {
        const seed = await run(t, workbook, [], [out("original.xlsx")]);
        const cases = [
          ["formula lost", "w['Sales']['D2'] = 6"],
          [
            "style lost",
            "from copy import copy\nw['Sales']['D2']._style = copy(w['Sales']['A1']._style)",
          ],
          ["sheet lost", "del w['Notes']"],
          ["chart lost", "w['Sales']._charts.clear()"],
        ];
        for (const [label, edit] of cases) {
          await t.test(label, { timeout: 30_000 }, async (t) => {
            await invoke(
              t,
              {
                code: `from openpyxl import load_workbook
w = load_workbook(inputs[0])
${edit}
w.save(outputs[0])
result = None`,
                inputs: [inp("original.xlsx", seed.files[0])],
                outputs: [out("lossy.xlsx", 0)],
              },
              25_000,
            );
          });
        }
      },
    );

    await t.test(
      "resource and filesystem restrictions visible in sandbox",
      {
        timeout: 45_000,
      },
      async (t) => {
        const checked = await run(
          t,
          `
import os, resource
from pathlib import Path
def read(path):
    return Path(path).read_text().strip()
fields = dict(line.split(':',1) for line in read('/proc/self/status').splitlines() if ':' in line)
mounts = [line.split() for line in read('/proc/mounts').splitlines()]
root = next(m for m in mounts if m[1] == '/')
tmp = next(m for m in mounts if m[1] == '/tmp')
result = {
    'uid': os.getuid(), 'caps': int(fields['CapEff'].strip(),16),
    'no_new_privs': fields['NoNewPrivs'].strip(),
    'root_ro': 'ro' in root[3].split(','),
    'tmp_restricted': all(x in tmp[3].split(',') for x in ['noexec','nosuid','nodev']),
    'home': os.environ['HOME'], 'threads': os.environ['OPENBLAS_NUM_THREADS'],
    'fsize': list(resource.getrlimit(resource.RLIMIT_FSIZE)),
    'pids': read('/sys/fs/cgroup/pids.max'),
    'memory': read('/sys/fs/cgroup/memory.max'),
    'swap': read('/sys/fs/cgroup/memory.swap.max'),
    'cpu': read('/sys/fs/cgroup/cpu.max')
}
`,
        );
        const { cpu, ...rest } = checked.result;
        assert.deepEqual(rest, {
          uid: 1000,
          caps: 0,
          no_new_privs: "1",
          root_ro: true,
          tmp_restricted: true,
          home: "/tmp",
          threads: "1",
          fsize: [33554432, 33554432],
          pids: "96",
          memory: String(1024 * MiB),
          swap: "0",
        });
        const [quota, period] = cpu.split(/\s+/).map(Number);
        assert.ok(Number.isFinite(quota) && quota > 0);
        assert.equal(quota / period, 1);
      },
    );

    await t.test(
      "pre-aborted and running cancellation; subsequent job healthy",
      {
        timeout: 45_000,
      },
      async (t) => {
        const pre = new AbortController();
        pre.abort();
        await assert.rejects(() =>
          runJob(
            image,
            {
              code: "result = None",
              inputs: [],
              outputs: [],
            },
            pre.signal,
          ),
        );

        const controller = new AbortController();
        const timer = setTimeout(() => controller.abort(new Error("Synthetic cancellation")), 3000);
        const started = Date.now();
        try {
          await assert.rejects(() =>
            runJob(
              image,
              {
                code: "while True: pass",
                inputs: [],
                outputs: [],
              },
              AbortSignal.any([controller.signal, t.signal]),
            ),
          );
          assert.equal(controller.signal.aborted, true, "Must reach cancellation");
        } finally {
          clearTimeout(timer);
        }
        assert.ok(Date.now() - started < 20_000);
        const recovered = await run(t, 'result = {"healthy": True}', [], [], 15_000);
        assert.deepEqual(recovered.result, { healthy: true });
      },
    );
  },
);
