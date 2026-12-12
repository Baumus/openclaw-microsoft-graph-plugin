// Operator-only provisioning. No agent code, documents, credentials or shell.
import { execFile } from "node:child_process";
import { promisify } from "node:util";
import { userInfo } from "node:os";
import { copyFile, mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { join } from "node:path";
import { runJob } from "./runner.mjs";

const { uid, homedir } = userInfo();
const runtime = "/run/user/" + uid;
const env = { HOME: homedir, XDG_RUNTIME_DIR: runtime, PATH: "/usr/bin:/bin" };
const hex = /^[a-f0-9]{64}$/;
let phase = "host";

async function podman(args, timeout = 15000) {
  const { stdout } = await promisify(execFile)("/usr/bin/podman", args,
    { env, cwd: "/", timeout, maxBuffer: 2 * 1024 * 1024, killSignal: "SIGKILL" });
  return stdout.trim();
}

async function provision() {
  const dir = await mkdtemp(join(runtime, "graph-build-"));
  try {
    const auth = join(dir, "auth.json");
    await writeFile(auth, '{"auths":{}}', { mode: 0o600, flag: "wx" });
    const ctx = await mkdtemp(join(dir, "context-"));
    // Don't send the plugin checkout, host state or runtime directory as context.
    for (const name of ["Containerfile.base", "Containerfile", "wheels.lock", "install.py", "run.py"]) {
      await copyFile(new URL(name, import.meta.url), join(ctx, name));
    }
    const build = async (recipe, ...options) => {
      const file = join(dir, recipe + ".iid");
      await podman(["build", "--quiet", "--force-rm", "--http-proxy=false",
        "--iidfile", file, "--tls-verify=true", "--authfile", auth, "-f", join(ctx, recipe), ...options, ctx], 1200000);
      const id = (await readFile(file, "utf8")).trim().replace(/^sha256:/, "");
      if (!hex.test(id)) throw Error();
      return id;
    };
    phase = "base_build";
    const base = await build("Containerfile.base", "--pull=missing");
    phase = "office_build";
    return await build("Containerfile", "--network=none", "--pull=never",
      "--build-arg", "OFFICE_BASE_ID=" + base);
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
}

async function setup() {
  const [action, image] = process.argv.slice(2);
  const [major, minor] = process.versions.node.split(".").map(Number);
  if (major < 26 || (major === 26 && minor < 1)) throw Error();
  if (uid <= 0 || process.platform !== "linux" || process.arch !== "x64" ||
      !((action === "install" && process.argv.length === 3) ||
        (action === "verify" && process.argv.length === 4 && hex.test(image)))) throw Error();
  phase = "rootless_cgroup_v2";
  if (await podman(["info", "--format", "{{.Host.Security.Rootless}} {{.Host.CgroupsVersion}}"]) !== "true v2") throw Error();
  const id = action === "install" ? await provision() : image;
  phase = "image_missing";
  if ((await podman(["image", "inspect", id, "--format", "{{.Id}}"])).replace(/^sha256:/, "") !== id) throw Error();
  phase = "self_test";
  const { result, files } = await runJob(id, {
    inputs: [], outputs: [{ name: "test.xlsx" }],
    code: [
      "import openpyxl, pandas, docx, pptx, pypdf, pikepdf, PIL, subprocess",
      "assert {'de','en'} == {s[:2] for s in subprocess.check_output(['tesseract','--list-langs'],text=True).splitlines() if s in ('deu','eng')}",
      "subprocess.run(['libreoffice','--version'],capture_output=True,check=True)",
      "w=openpyxl.Workbook()",
      "w.active.append([43, '=A1+1'])",
      "w.save(outputs[0])",
      "z=openpyxl.load_workbook(outputs[0])",
      "result=[z.active['A1'].value,z.active['B1'].value]"
    ].join("\n")
  });
  if (files.length !== 1 || JSON.stringify(result) !== '[43,"=A1+1"]') throw Error();
  return { image: id };
}
try { console.log(JSON.stringify(await setup())); }
catch { console.log(JSON.stringify({ reason: phase })); }
