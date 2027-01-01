import { createRequire, isBuiltin } from "node:module";
import { join, relative, sep } from "node:path";

// TS 7's root export is version-only. Reuse the locked inspector's compiler API.
const ts = createRequire(import.meta.resolve("@openclaw/plugin-inspector"))("typescript");

// Exact edge identities only. Delete each entry when its dependency or cycle goes away.
const summary = "CatalogHealth lives in setup; remove when the summary contract is independent.";
const worker = "Setup, sync and worker share maintenance types; remove when RepairHint or MaintenanceStage moves out.";
const credentials = "CLI starts sign-in and supplies requiredPolicyScopes; remove when scope selection moves out.";
const transfers = "Download uses cleanup, cleanup checks staging ownership, staging reuses name sanitization; remove when ownership or sanitization moves out.";
const legacy = new Map([
  ["forbidden runtime src/connection-coverage.ts -> src/onedrive-catalog.ts", "Reuses catalogFreshMs; remove when freshness is separate from storage."],
  ["forbidden runtime src/continuation.ts -> src/graph.ts", "Reuses canonicalProviderContinuation; remove when URL validation leaves transport."],
  ["forbidden runtime src/routine-schema.ts -> node:fs/promises", "Reads routine scripts; remove when the caller provides script contents."],
  ["forbidden runtime src/search-progress.ts -> src/graph.ts", "Classifies provider failures; remove when transport supplies normalized facts."],
  ["forbidden type src/catalog-summary.ts -> src/onedrive-search-setup.ts", summary],
  ["forbidden type src/connection-diagnostic.ts -> src/connection-hits.ts", "Uses ConnectionPhase; remove when phase types leave hit processing."],
  ["forbidden type src/onedrive-filename-index.ts -> src/onedrive-catalog.ts", "Uses CatalogSnapshot; remove when the snapshot contract leaves storage."],
  ["cycle runtime src/catalog-worker.ts -> src/onedrive-search-setup.ts", worker],
  ["cycle runtime src/onedrive-search-setup.ts -> src/catalog-summary.ts", summary],
  ["cycle type src/catalog-summary.ts -> src/onedrive-search-setup.ts", summary],
  ["cycle type src/onedrive-search-setup.ts -> src/onedrive-sync.ts", worker],
  ["cycle type src/onedrive-sync.ts -> src/catalog-worker.ts", worker],
  ["runtime-cycle runtime src/attachment-download.ts -> src/transfer-cleanup.ts", transfers],
  ["runtime-cycle runtime src/credential-cli.ts -> src/device-code.ts", credentials],
  ["runtime-cycle runtime src/device-code.ts -> src/credential-cli.ts", credentials],
  ["runtime-cycle runtime src/stage-workspace-file.ts -> src/attachment-download.ts", transfers],
  ["runtime-cycle runtime src/transfer-cleanup.ts -> src/stage-workspace-file.ts", transfers],
]);

// New files are decision-side by default. Review additions to this list as I/O
// or orchestration boundaries, not as exceptions for individual dependencies.
const operations = new Set([
  "attachment-download", "catalog-worker", "config-activation", "config-ui-rpc",
  "connection-hits", "connection-host", "connection-queue", "connection-storage",
  "connection-store", "control-ui", "credential", "credential-cli", "credential-vault",
  "device-code", "document-setup", "documents", "eml-filing", "graph", "index", "mail-delta",
  "maintenance-transport", "onedrive-catalog", "onedrive-catalog-search",
  "onedrive-mutation", "onedrive-request-trace", "onedrive-search-setup",
  "onedrive-search-storage", "onedrive-search-tpm", "onedrive-shortcut-target-cache",
  "onedrive-shortcuts", "onedrive-sync", "routine-dispatch", "routine-drive",
  "sandbox-download", "sandbox-transfer", "service-health", "shortcut-upgrade",
  "stage-workspace-file", "todo-aggregate", "transfer-cleanup",
].map(name => "src/" + name + ".ts"));

function testFile(path) {
  return /(?:^|\/)(?:fixtures|__tests__|tests)\/|\.(?:test|spec)\.[cm]?tsx?$/.test(path);
}

function forbidden({ from, to }) {
  if (testFile(from)) return false;
  if (to === "src/index.ts" || testFile(to) || to === "vitest") return true;
  if (operations.has(from)) return false;
  return operations.has(to) ||
    /^(?:openclaw|@openclaw|(?:node:)?(?:fs|sqlite|child_process|https?|net|tls|dgram|worker_threads))(?:\/|$)/.test(to);
}

// Classify syntax, not emitted JS: mixed or implicit bindings count as runtime.
function dependencies(file, add) {
  function visit(node) {
    if (ts.isImportDeclaration(node) || ts.isExportDeclaration(node)) {
      const clause = node.importClause;
      const names = clause?.namedBindings ?? node.exportClause;
      const onlyTypes = clause?.isTypeOnly || node.isTypeOnly ||
        (!clause?.name && names?.elements?.length && names.elements.every(e => e.isTypeOnly));
      if (node.moduleSpecifier) add(node.moduleSpecifier, onlyTypes);
    } else if (ts.isImportTypeNode(node)) {
      add(node.argument.literal, true);
    } else if (ts.isImportEqualsDeclaration(node) && ts.isExternalModuleReference(node.moduleReference)) {
      add(node.moduleReference.expression, node.isTypeOnly);
    } else if (ts.isCallExpression(node) && (node.expression.kind === ts.SyntaxKind.ImportKeyword ||
        (ts.isIdentifier(node.expression) && node.expression.text === "require"))) {
      add(node.arguments[0], false);
    }
    ts.forEachChild(node, visit);
  }
  visit(file);
}

function collect(root) {
  const config = join(root, "tsconfig.json");
  const parsed = ts.getParsedCommandLineOfConfigFile(config, {}, {
    ...ts.sys, onUnRecoverableConfigFileDiagnostic(d) { throw Error(String(d.messageText)); },
  });
  if (parsed.errors.length) throw Error(parsed.errors.map(d => d.messageText).join("; "));
  const path = file => relative(root, file).split(sep).join("/");
  const files = ts.sys.readDirectory(join(root, "src"), [".ts", ".tsx", ".mts", ".cts"]).sort();
  if (!files.length) throw Error("No src modules found");
  const edges = new Map();
  const errors = [];
  let computedTests = 0;
  const cache = ts.createModuleResolutionCache(root, x => x, parsed.options);
  for (const filename of files) {
    const from = path(filename);
    const file = ts.createSourceFile(filename, ts.sys.readFile(filename), ts.ScriptTarget.Latest);
    if (file.parseDiagnostics.length) errors.push(from + ": cannot parse");
    dependencies(file, (literal, type) => {
      if (!literal || !ts.isStringLiteralLike(literal)) {
        if (testFile(from)) computedTests++;
        else errors.push(from + ": computed dependency");
        return;
      }
      const spec = literal.text;
      const resolved = !isBuiltin(spec) && ts.resolveModuleName(
        spec, filename, parsed.options, ts.sys, cache, undefined, ts.ModuleKind.ESNext,
      ).resolvedModule;
      if (!resolved && !isBuiltin(spec)) {
        errors.push(from + ": unresolved " + spec);
        return;
      }
      const to = resolved && !resolved.isExternalLibraryImport ? path(resolved.resolvedFileName) : spec;
      if (resolved && !resolved.isExternalLibraryImport && !to.startsWith("src/") && !testFile(from)) {
        errors.push(from + ": outside src " + to);
      }
      const kind = (testFile(from) ? "test-" : "") + (type ? "type" : "runtime");
      edges.set(kind + " " + from + " -> " + to, { from, to, kind });
    });
  }
  return { edges, errors, computedTests };
}

// An edge is cyclic exactly when its target can reach its source. Check
// runtime separately so converting a type-only loop cannot go unnoticed.
function cycles(edges, runtimeOnly) {
  const graph = new Map();
  for (const { from, to, kind } of edges.values()) {
    if (runtimeOnly && kind.endsWith("type")) continue;
    if (!graph.has(from)) graph.set(from, new Set());
    graph.get(from).add(to);
  }
  function reaches(start, goal, seen = new Set()) {
    if (start === goal) return true;
    if (seen.has(start)) return false;
    seen.add(start);
    for (const next of graph.get(start) ?? []) {
      if (reaches(next, goal, seen)) return true;
    }
    return false;
  }
  return ({ from, to, kind }) => (!runtimeOnly || kind.endsWith("runtime")) && reaches(to, from);
}

export function check(root, baseline = legacy) {
  const { edges, errors, computedTests } = collect(root);
  const cyclic = cycles(edges, false);
  const runtime = cycles(edges, true);
  const findings = new Set();
  for (const [key, edge] of edges) {
    if (forbidden(edge)) findings.add("forbidden " + key);
    if (cyclic(edge)) findings.add((runtime(edge) ? "runtime-cycle " : "cycle ") + key);
  }
  for (const key of findings) if (!baseline.has(key)) errors.push("new " + key);
  for (const key of baseline.keys()) if (!findings.has(key)) errors.push("stale " + key);
  const debt = [...findings].filter(key => baseline.has(key)).sort();
  return { errors: errors.sort(), debt, computedTests, edges };
}

if (import.meta.main) {
  if (process.argv.length !== 2) throw Error("Read-only check: no arguments or baseline updates allowed");
  const { errors, debt, computedTests, edges } = check(process.cwd());
  console.log(edges.size + " distinct dependencies; computed test references skipped: " + computedTests);
  console.log("Remaining legacy findings: " + debt.length);
  for (const key of debt) console.log(key + ": " + legacy.get(key));
  for (const error of errors) console.error(error);
  if (errors.length) process.exitCode = 1;
}
