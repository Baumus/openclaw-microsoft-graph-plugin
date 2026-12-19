import { readFileSync } from "node:fs";
import { expect, it } from "vitest";
import entry from "./index.js";

const read = (file: string) => readFileSync(new URL("../" + file, import.meta.url), "utf8");
const pkg = JSON.parse(read("package.json"));
const manifest = JSON.parse(read("openclaw.plugin.json"));
const readme = read("README.md");
const [intro, instructions] = readme.split("openclaw plugins install " + pkg.openclaw.install.clawhubSpec);

it("keeps registry and runtime descriptions aligned and prerequisites above install", () => {
  expect(instructions).toBeTruthy();
  expect(entry.description).toBe(pkg.description);
  expect(manifest.description).toBe(pkg.description);
  for (const name of ["Outlook", "OneDrive", "Microsoft To Do", "Microsoft Graph"]) {
    expect(pkg.description).toContain(name);
  }
  for (const requirement of [pkg.peerDependencies.openclaw, ...pkg.engines.node.split(" || "),
    "configuration", "Entra public-client", "device code", "administrator consent"]) {
    expect(intro).toContain(requirement);
  }
});

it("exposes m365 in picker and registry metadata without changing the plugin ID", () => {
  expect(manifest.id).toBe("microsoft-graph");
  expect(entry.id).toBe(manifest.id);
  expect(entry.name).toBe(manifest.name);
  expect(manifest.name.toLowerCase()).toContain("m365");
  expect(pkg.description).toContain("Microsoft 365 (M365)");
  expect(pkg.keywords).toContain("m365");
});

it("links directly to setup, account selection, prompts, limits and a least-privilege read", () => {
  for (const [file, content] of [
    ["docs/SETUP.md", "openclaw plugins install"],
    ["docs/ACCOUNT_ACCESS.md", "accountId"],
    ["docs/ACCOUNT_ACCESS.md", "criticalApprovalsByService"],
    ["docs/OAUTH_ACCESS_MATRIX.md", "| `outlook_calendar_read`: all actions | `Calendars.Read`"],
    ["docs/OUTLOOK_AGENDA.md", "List tomorrow's appointments"],
    ["docs/SUPPORT.md", "Intentional limitations"],
    ["docs/SUPPORT.md", "Temporary Graph media"],
    ["docs/SUPPORT.md", "Automatic failure diagnostics"],
  ]) {
    expect(intro).toContain("](" + file + ")");
    expect(pkg.files).toContain(file);
    expect(read(file)).toContain(content);
  }
});

it("does not promise unconditional approval prompts in current guidance", () => {
  for (const file of ["README.md", "SECURITY.md", "docs/OAUTH_ACCESS_MATRIX.md", "docs/SUPPORT.md",
    "docs/CREDENTIAL_VAULT_DESIGN.md", "docs/CONTROL_UI_CONCEPT.md"]) {
    expect(read(file), file).not.toMatch(/always (?:require|retain) (?:OpenClaw )?call-bound approval|critical approval is mandatory/i);
  }
});

it("keeps the review worksheet navigable and the example account explicit", () => {
  const guide = read("CONTRIBUTING.md");
  expect(guide).toContain("[contributor checks](#required-checks)");
  expect(guide).toContain("[matrix](docs/OAUTH_ACCESS_MATRIX.md)");
  expect(read("docs/OUTLOOK_AGENDA.md")).toMatch(/^> .*accountId.*List tomorrow/m);
  expect(readme).not.toContain("write grant, native approval, protected source");
});

it("names the supported services in the searchable display name", () => {
  for (const service of ["Outlook", "OneDrive", "Microsoft To Do"]) {
    expect(manifest.name).toContain(service);
  }
  expect(readme.startsWith("# " + manifest.name + "\n")).toBe(true);
  expect(read("docs/SETUP.md")).toContain(manifest.name);
});
