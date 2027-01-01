import { execFileSync } from "node:child_process";
import { lstatSync, readFileSync } from "node:fs";
import { dirname, join, relative } from "node:path";

const active = [
  "AGENTS.md", "README.md", "CONTRIBUTING.md",
  "docs/ARCHITECTURE.md", "docs/capability-matrix.md", "docs/scoped-search.md",
];

// Keep fenced examples out of heading/link discovery, but check shell examples.
function* lines(markdown) {
  let fence;
  for (const [index, line] of markdown.split(/\r?\n/).entries()) {
    const marker = line.match(/^\s*(`{3,}|~{3,})(\S*)/);
    if (marker) {
      if (!fence) fence = marker;
      else if (marker[1].startsWith(fence[1])) fence = undefined;
    } else if (!fence || /^(bash|sh|shell)$/.test(fence[2])) {
      yield { line, number: index + 1, shell: Boolean(fence) };
    }
  }
}

function headings(markdown) {
  const ids = new Set();
  for (const { line, shell } of lines(markdown)) {
    const title = line.match(/^#{1,6}\s+(.+)/)?.[1];
    if (!title || shell) continue;
    const slug = title.trim().toLowerCase().replace(/[^\p{L}\p{M}\p{N}_ -]/gu, "").replaceAll(" ", "-");
    let id = slug;
    for (let n = 1; ids.has(id); n++) id = slug + "-" + n;
    ids.add(id);
  }
  return ids;
}

function selector(args, cases, report) {
  // Accept only literal alternatives. Never compile prose as a regular expression.
  const parsed = args.match(/^([\w./{}, -]+?)(?:\s+(?:-t|--testNamePattern)\s+(['"]?)([\w :|/-]+)\2)?$/);
  if (!parsed || (!parsed[2] && /[ |]/.test(parsed[3] ?? ""))) return report("unsupported selector or shell syntax");
  const files = [];
  for (const token of parsed[1].split(/\s+/)) {
    const brace = token.match(/^([\w./-]*)\{([\w.-]+(?:,[\w.-]+)+)\}([\w.-]*)$/);
    const paths = brace ? brace[2].split(",").map(key => brace[1] + key + brace[3]) : [token];
    for (const path of paths) {
      if (!/^(src|scripts)\/[\w./-]+\.test\.(ts|mjs)$/.test(path)) return report("unsupported test path or flag");
      files.push(path);
    }
  }
  const terms = parsed[3]?.split("|") ?? [""];
  if (parsed[3] && terms.some(term => !term.trim())) return report("unsupported empty alternative");
  const matched = new Set();
  for (const file of files) {
    const names = cases.get(file) ?? [];
    let found = false;
    for (const term of terms) {
      if (names.some(name => name.includes(term))) {
        found = true;
        matched.add(term);
      }
    }
    if (!found) report("zero matching Vitest cases in " + file);
  }
  for (const term of terms) {
    if (term && !matched.has(term)) report("zero matching cases for -t " + term);
  }
}

export function checkGuidance(documents, exists, scripts, cases, destinations = new Map()) {
  const required = new Set();
  const errors = [], notes = [];
  for (const [file, markdown] of documents) {
    let archiveDepth = 0, stemColumn = -1;
    // A template can refer to tables in its own section or descendants, not siblings.
    const sections = [{ depth: 0, validated: false }];
    const templates = [];
    const rows = [...lines(markdown)];
    for (const [i, { line, number, shell }] of rows.entries()) {
      const report = (message, note = false) => (note ? notes : errors).push(file + ":" + number + ": " + message);
      const heading = !shell && line.match(/^(#{1,6})\s+(.+)/);
      if (heading) {
        const depth = heading[1].length;
        while (sections.at(-1).depth >= depth) sections.pop();
        sections.push({ depth, validated: false });
        stemColumn = -1;
      }
      if (heading && heading[1].length <= archiveDepth) archiveDepth = 0;
      if (heading && /^(?:Archived?|Historical|RC10 synthetic package comparison)\b/i.test(heading[2])) {
        archiveDepth = heading[1].length;
        report("historical section excluded", true);
      }
      if (archiveDepth) continue;

      if (!shell) {
        for (const [, href] of line.matchAll(/\]\(([^)]*)\)/g)) {
          if (/^(?:https?:|mailto:|\/\/)/i.test(href)) continue;
          try {
            const [path, fragment] = href.split("#");
            const target = path ? join(dirname(file), decodeURIComponent(path)) : file;
            if (!href || /[\s<>$?]/.test(href) || path.startsWith("/")) report("unsupported link: " + href);
            else if (!exists(target)) report("missing local link: " + href);
            else if (fragment && !documents.has(target) && !destinations.has(target)) {
              required.add(target);
              report("missing destination content: " + href);
            } else if (fragment && !headings(documents.get(target) ?? destinations.get(target)).has(decodeURIComponent(fragment))) {
              report("missing fragment: " + href);
            }
          } catch {
            report("invalid or unreadable link: " + href);
          }
        }
        if (/^\s*\[.+?\]:|\]\[[^\]]*\]/.test(line)) report("unsupported reference link; use inline links");
      }

      const cells = line.split("|").map(cell => cell.trim());
      if (shell || !line.startsWith("|")) stemColumn = -1;
      else if (cells.includes("Test stem")) stemColumn = cells.indexOf("Test stem");
      else if (stemColumn >= 0 && !/^-+$/.test(cells[stemColumn])) {
        const before = errors.length;
        const stems = cells[stemColumn] ?? "";
        if (!/^`[\w.-]+`(?:,\s*`[\w.-]+`)*$/.test(stems)) report("unsupported Test stem cell");
        for (const [, stem] of stems.matchAll(/`([\w.-]+)`/g)) selector("src/" + stem + ".test.ts", cases, report);
        if (errors.length === before) {
          for (const section of sections) section.validated = true;
        }
      }

      const commands = shell ? [line] : [...line.matchAll(/`([^`]+)`/g)].map(match => match[1]);
      if (!shell && !commands.length && /\b(?:npm (?:test|run)|npx vitest run)\b/.test(line)) {
        const next = rows[i + 1]?.line.trim() ?? "";
        const continuation = next.startsWith("-t ") ? next.split(" as one command")[0] : "";
        commands.push(line + " " + continuation);
      }
      for (const command of commands) {
        const run = command.match(/\bnpm\s+(?:run(?:-script)?|test)\b|\b(?:npx\s+)?vitest\s+run\b/);
        if (!run) continue;
        const args = command.slice(run.index + run[0].length).trim();
        if (/\brun(?:-script)?$/.test(run[0]) && run[0].startsWith("npm")) {
          if (!/^[\w:-]+$/.test(args)) report("unsupported npm script syntax");
          else if (!Object.hasOwn(scripts, args)) report("missing npm script: " + args);
        } else {
          if (run[0].startsWith("npm") && !Object.hasOwn(scripts, "test")) report("missing npm script: test");
          const filter = args.replace(/^--\s+/, "");
          if (filter === "src/<stem>.test.ts") templates.push({ section: sections.at(-1), report });
          else if (args) selector(filter, cases, report);
        }
      }

      // Bare filenames in the decision maps and AGENTS table are relative to src/.
      for (const [, path] of line.matchAll(/(?<![\w./-])((?:(?:src|scripts)\/(?:[\w.-]+\/)*)?[\w-][\w.-]*\.(?:ts|mjs|py))\b/g)) {
        const target = path.includes("/") ? path : "src/" + path;
        if (!exists(target)) report("missing repository path: " + target);
        else if (/\.test\.(?:ts|mjs)$/.test(target) && !cases.get(target)?.length) report("no Vitest cases: " + target);
      }
    }
    for (const { section, report } of templates) {
      if (section.validated) report("placeholder: checked via Test stem rows", true);
      else report("missing validated Test stem rows in this section");
    }
  }
  return { errors, notes, required };
}

if (import.meta.main) {
  // Only fixed developer tools and arguments; neither paths nor commands from Markdown.
  const tracked = new Set(execFileSync("git", ["ls-files", "-z"], { encoding: "utf8" }).split("\0"));
  function isRegular(path) {
    if (!tracked.has(path)) return false;
    let current = "";
    for (const part of path.split("/")) {
      current = join(current, part);
      const stat = lstatSync(current, { throwIfNoEntry: false });
      if (!stat || stat.isSymbolicLink()) return false;
      if (current === path) return stat.isFile();
    }
    return false;
  }
  const files = new Set([...tracked].filter(path => path && isRegular(path)));
  const exists = path => files.has(path);
  const docs = new Map(active.map(file => {
    if (!exists(file)) throw Error("Missing active guide: " + file);
    return [file, readFileSync(file, "utf8")];
  }));
  function list(args, env = process.env) {
    return JSON.parse(execFileSync(process.execPath, [
      "node_modules/vitest/vitest.mjs", "list", "--config", "./vitest.config.ts", ...args, "--json",
    ], { encoding: "utf8", env, maxBuffer: 16 * 1024 * 1024 }));
  }
  // Vitest's static parser omits the conditional runIf benchmark and each expansions.
  const benchmark = "src/onedrive-catalog-search.integration.test.ts";
  const inventory = [
    ...list(["--staticParse"]).filter(test => relative(process.cwd(), test.file) !== benchmark),
    ...list([benchmark, "--no-staticParse"], { ...process.env, GRAPH_SCOPED_BENCH: "1" }),
  ];
  const cases = new Map();
  for (const { file, name } of inventory) {
    const path = relative(process.cwd(), file);
    if (!cases.has(path)) cases.set(path, []);
    cases.get(path).push(name);
  }
  const scripts = JSON.parse(readFileSync("package.json")).scripts;
  // Discover only referenced fragment targets using the same link rules as validation.
  const initial = checkGuidance(docs, exists, scripts, cases);
  const destinations = new Map();
  for (const target of initial.required) destinations.set(target, readFileSync(target, "utf8"));
  const { errors, notes } = destinations.size
    ? checkGuidance(docs, exists, scripts, cases, destinations)
    : initial;
  notes.forEach(note => console.info(note));
  errors.forEach(error => console.error(error));
  console.info(docs.size + " guides, " + inventory.length + " discovered cases, " + errors.length + " errors");
  if (errors.length) process.exitCode = 1;
}
