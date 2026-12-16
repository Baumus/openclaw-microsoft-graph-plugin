import { spawnSync } from "node:child_process";
import { lstatSync } from "node:fs";

// Never use "auto" or "host": they can initialize a machine-wide host secret.
// No shell, inherited credentials, terminal, PIN, setup or enrollment.
export function tpmCredential(action: "encrypt" | "decrypt", id: string, input: Buffer) {
  try {
    if (process.platform !== "linux" || !lstatSync("/dev/tpmrm0").isCharacterDevice()) return;
    const helper = "/usr/bin/systemd-creds";
    const info = lstatSync(helper);
    if (!info.isFile() || info.uid !== 0 || (info.mode & 0o022)) return;
    const args = ["--name=onedrive-" + id, "--tpm2-device=/dev/tpmrm0",
      ...(action === "encrypt" ? ["--with-key=tpm2", "--tpm2-pcrs="] : []), action, "-", "-"];
    const result = spawnSync(helper, args, { input, timeout: 3000, killSignal: "SIGKILL",
      maxBuffer: 16384, env: { PATH: "/usr/bin:/bin" } });
    if (result.status === 0 && !result.error) return result.stdout;
  } catch { /* No helper diagnostics or key material in logs. */ }
}
