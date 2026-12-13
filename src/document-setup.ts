import { transferStorage } from "./transfer-cleanup.js";
import { execFile } from "node:child_process";
import { lstat } from "node:fs/promises";
import { fileURLToPath } from "node:url";
import { promisify } from "node:util";

type Api = {
  registerGatewayMethod(name: string, handler: (ctx: {
    params: unknown;
    respond(ok: boolean, value?: unknown, error?: unknown): void;
  }) => Promise<void>, options: { scope: "operator.admin" }): void;
};
type Host = { supported: boolean; hardenedAvailable: boolean; reason?: string };
type Receipt = { image?: string; reason?: string };
const id = /^[a-f0-9]{64}$/;
const version = "1";
const script = fileURLToPath(new URL("../documents/setup.mjs", import.meta.url));
const runner = fileURLToPath(new URL("../documents/runner.mjs", import.meta.url));

async function executable(path: string) {
  const stat = await lstat(path);
  return stat.isFile() && stat.uid === 0 && !(stat.mode & 0o6022) && !!(stat.mode & 1);
}

async function probe(): Promise<Host> {
  const no = (reason: string) => ({ supported: false, hardenedAvailable: false, reason });
  const uid = process.getuid?.();
  if (!uid || process.platform !== "linux" || process.arch !== "x64") return no("linux_amd64_nonroot");
  const dir = await lstat("/run/user/" + uid).catch(() => undefined);
  if (!dir?.isDirectory() || dir.uid !== uid || (dir.mode & 0o077)) return no("runtime_directory");
  if (!(await executable("/usr/bin/podman").catch(() => false))) return no("podman");
  if (!(await executable("/usr/bin/node").catch(() => false))) return no("node");
  if (!(await lstat(script)).isFile() || !(await lstat(runner)).isFile()) return no("package");
  const hardenedAvailable = await executable("/usr/local/bin/graph-document-run").catch(() => false);
  return { supported: true, hardenedAvailable };
}

// No command, Python, file path, URL, flags or environment from the requester.
// Only a fixed operator provisioning action or a local immutable image probe.
// User document execution stays on the normal native exec path.
async function launch(image?: string): Promise<Receipt> {
  const { stdout } = await promisify(execFile)("/usr/bin/node",
    [script, ...(image ? ["verify", image] : ["install"])],
    { cwd: "/", env: { PATH: "/usr/bin:/bin" }, timeout: 2700000, maxBuffer: 4096 });
  const reply = JSON.parse(stdout);
  if (typeof reply.image === "string" && id.test(reply.image) && (!image || reply.image === image)) {
    return { image: reply.image };
  }
  return { reason: ["host", "rootless_cgroup_v2", "base_build", "office_build", "image_missing", "self_test"].includes(reply.reason) ? reply.reason : "setup_failed" };
}

export function registerDocumentSetup(api: Api, check = probe, start = launch) {
  let job: { state: "running" | "ready" | "error"; image?: string; reason?: string } | undefined;
  api.registerGatewayMethod("microsoft-graph.documents.setup", async ({ params, respond }) => {
    const p = params as Record<string, unknown>;
    const keys = p && typeof p === "object" && !Array.isArray(p) ? Object.keys(p).sort().join(",") : "";
    const status = keys === "action" && p.action === "status";
    const install = keys === "action,confirm" && p.action === "install" && p.confirm === true;
    const verify = keys === "action,confirm,image" && p.action === "verify" && p.confirm === true &&
      typeof p.image === "string" && id.test(p.image);
    if (!status && !install && !verify) {
      respond(false, undefined, { code: "INVALID_REQUEST", message: "Invalid document setup request" });
      return;
    }
    const host = await check().catch(() => ({ supported: false, hardenedAvailable: false, reason: "package" }));
    const metrics = status ? { storage: await transferStorage() } : {};
    if (!host.supported) {
      respond(true, { ...host, state: "error", version, ...metrics });
      return;
    }
    if (!status) {
      if (job?.state === "running") {
        respond(false, undefined, { code: "UNAVAILABLE", message: "Document setup already running" });
        return;
      }
      job = { state: "running" };
      const expected = verify ? p.image as string : undefined;
      void start(expected).then(({ image, reason }) => {
        job = image && id.test(image) && (!expected || expected === image)
          ? { state: "ready", image }
          : { state: "error", reason: reason ?? "setup_failed" };
      }).catch(() => { job = { state: "error", reason: "setup_failed" }; });
    }
    respond(true, { version, ...host, ...metrics, ...(job ?? { state: "idle" }) });
  }, { scope: "operator.admin" });
}
