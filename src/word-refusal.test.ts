import { execFileSync } from "node:child_process";
import { expect, it } from "vitest";
import { routineProgram, wordRefusal } from "./routine-schema.js";

it("keeps the fixed Word worker's count refusal private and byte-identical", async () => {
  const code = await routineProgram({action:"replace_text", scope:"body",
    find:"private", replacement:"secret", expectedCount:1}, false);
  const stdout = execFileSync("python3", ["-ISB", "-c", `
import json,pathlib,runpy,sys,tempfile
with tempfile.TemporaryDirectory() as d:
    src = pathlib.Path(d) / "private.docx"
    out = pathlib.Path(d) / "candidate.docx"
    runpy.run_path("scripts/test_word.py")["fixture"](src)
    before = src.read_bytes()
    scope = dict(inputs=[str(src)], outputs=[str(out)])
    exec(sys.stdin.read(), scope)
    assert src.read_bytes() == before == out.read_bytes()
    print(json.dumps(scope["result"]))
`], {input:code, encoding:"utf8"});
  const result = wordRefusal(JSON.parse(stdout));
  expect(result).toMatchObject({ok:false, error:"word_count_mismatch", writeAttempted:false,
    safeToRetry:false, guidance:expect.stringContaining("count-only")});
  expect(JSON.stringify(result)).not.toMatch(/private|secret|Traceback|candidate|prefix/);
});

it.each(["unsupported_fidelity", "count_mismatch", "fields_or_revisions", "protected_or_tracked",
  "unsupported_structure", "ambiguous_whitespace", "limit_exceeded"])(
  "translates only fixed Word diagnostics: %s", code => {
    expect(wordRefusal({wordRefusal:code})).toEqual({
      ok:false, error:"word_" + code, writeAttempted:false, safeToRetry:false,
      guidance:expect.stringMatching(/^No remote write\. .+/),
    });
  });

it("rejects malformed or augmented refusals without echoing details", () => {
  for (const result of [{wordRefusal:"private"}, {wordRefusal:"__proto__"}, {wordRefusal:"constructor"},
    {wordRefusal:["count_mismatch"]}, {wordRefusal:"count_mismatch", detail:"private"}]) {
    expect(() => wordRefusal(result)).toThrow(/^invalid_document_request$/);
  }
  expect(wordRefusal({changed:false})).toBeUndefined();
});
