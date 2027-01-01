import { expect, it } from "vitest";
import { checkGuidance } from "./check-guidance.mjs";

function check(example) {
  const docs = new Map([
    ["docs/map.md", "# Decisions\n" + example],
    ["README.md", "## Rule owner (#7)\n## Rule owner (#7)\n"],
  ]);
  const cases = new Map([
    ["src/a.test.ts", ["rejects stale input"]],
    ["src/b.test.ts", ["accepts fresh input"]],
    ["src/empty.test.ts", []],
  ]);
  const exists = path => docs.has(path) || cases.has(path) || path === "src/owner.ts";
  return checkGuidance(docs, exists, { test: "vitest run", verify: "never executed" }, cases);
}

it.each([
  ["[root](../README.md)", "[root](../missing.md)", "missing local link"],
  ["[owner](../README.md#rule-owner-7-1)", "[owner](../README.md#gone)", "missing fragment"],
  ["[here](#decisions)", "[here](#elsewhere)", "missing fragment"],
  ["`owner.ts::allow`", "`missing.ts::allow`", "missing repository path"],
  ["| src/owner.ts | a.test.ts |", "| src/lost.ts | a.test.ts |", "missing repository path"],
  ["`npm run verify`", "`npm run missing`", "missing npm script"],
  ["`npm test -- src/a.test.ts`", "`npm test -- src/empty.test.ts`", "zero matching"],
  ["`npx vitest run src/a.test.ts -t 'rejects stale'`", "`npx vitest run src/a.test.ts -t 'old title'`", "zero matching"],
  ["`npm test -- src/{a,b}.test.ts -t 'stale|fresh'`", "`npm test -- src/{a,b}.test.ts -t 'stale|fresh|renamed'`", "zero matching cases for -t renamed"],
  ["`npm test -- src/a.test.ts -t stale`", "`npm test -- src/a.test.ts -t fresh`", "zero matching"],
])("checks %s and diagnoses its broken counterpart", (valid, invalid, reason) => {
  expect(check(valid).errors).toEqual([]);
  expect(check(invalid).errors).toContainEqual(expect.stringContaining("docs/map.md:2: " + reason));
});

it("resolves each concrete stem, not the template", () => {
  const header = "`npm test -- src/<stem>.test.ts`\n| Test stem |\n| --- |\n";
  const valid = check(header + "| `a`, `b` |");
  expect(valid.errors).toEqual([]);
  expect(valid.notes[0]).toContain("placeholder");
  expect(check(header + "| `a`, `gone` |").errors[0]).toContain("src/gone.test.ts");
});

it("excludes only historical sections and resumes at sibling headings", () => {
  const result = check("## Historical\n[old](gone.md)\n### Detail\n`npm run gone`\n## Current\n[bad](lost.md)");
  expect(result.notes[0]).toContain("historical");
  expect(result.errors).toEqual(["docs/map.md:7: missing local link: lost.md"]);
});

it.each(["src/a.test.ts -t fresh|stale", "src/*.test.ts", "$SUITE", "src/<case>.test.ts", "src/a.test.ts && echo ignored", "src/a.test.ts -t '(.*)'"])(
  "reports unsupported syntax instead of expanding %s", args => {
    expect(check("```sh\nnpm test -- " + args + "\n```").errors[0]).toContain("unsupported");
  },
);

it("checks a wrapped benchmark selector against the requested file", () => {
  const prefix = "Run GRAPH_SCOPED_BENCH=1 npm test -- src/b.test.ts\n-t ";
  expect(check(prefix + "'fresh' as one command.").errors).toEqual([]);
  expect(check(prefix + "'stale' as one command.").errors[0]).toContain("zero matching");
});

it.each(["-t", "--testNamePattern"])("matches %s case-sensitively like Vitest", flag => {
  const command = "`npm test -- src/a.test.ts " + flag + " ";
  expect(check(command + "rejects`").errors).toEqual([]);
  expect(check(command + "REJECTS`").errors).toContainEqual(expect.stringContaining("zero matching"));
});

const template = "`npm test -- src/<stem>.test.ts`\n";
const table = "| Test stem |\n| --- |\n";
it.each([
  ["absent", ""],
  ["renamed", "| Tests |\n| --- |\n| `a` |"],
  ["no rows", table],
  ["empty cell", table + "| |"],
  ["unrelated sibling", "## Other\n" + table + "| `a` |"],
  ["historical", "### Historical\n" + table + "| `a` |"],
])("requires concrete Test stem rows: %s", (_, example) => {
  const result = check("## Map\n" + template + example);
  expect(result.errors).toContainEqual(expect.stringContaining("docs/map.md:3: missing validated Test stem"));
  expect(result.notes.join(" ")).not.toContain("checked via");
});

it("accepts validated stems in a child section only after discovery", () => {
  const prefix = "## Map\n" + template + "### Gates\n" + table;
  expect(check(prefix + "| `a` |").errors).toEqual([]);
  expect(check(prefix + "| `empty` |").notes.join(" ")).not.toContain("checked via");
});

it("checks destination fragments from supplied content without auditing destination prose", () => {
  const docs = new Map([["guide.md", "[more](synthetic-destination.md#expected)"]]);
  const run = text => checkGuidance(docs, path => path === "synthetic-destination.md", {}, new Map(),
    new Map([["synthetic-destination.md", text]])).errors;
  expect(run("# Expected\n[not audited](missing.md)")).toEqual([]);
  expect(run("# Other")).toEqual(["guide.md:1: missing fragment: synthetic-destination.md#expected"]);
});
