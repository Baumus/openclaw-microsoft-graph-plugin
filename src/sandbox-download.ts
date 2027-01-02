import { createHash, randomUUID } from "node:crypto";
import { basename, dirname } from "node:path";
import { root } from "@openclaw/fs-safe";
import { resolveMediaBufferPath } from "openclaw/plugin-sdk/media-store";
import type { SandboxRunner } from "./sandbox-transfer.js";

const CHUNK_BYTES = 1024 * 1024;
const program = String.raw`
import base64, hashlib, os, secrets, stat, sys
op, name, offset, digest, expected = sys.argv[1:]
offset = int(offset)
try:
    os.mkdir("graph-transfer", 0o700)
except FileExistsError:
    pass
directory = os.open("graph-transfer", os.O_RDONLY | os.O_DIRECTORY | os.O_NOFOLLOW)
temp = "." + name + ".partial"
parent = os.fstat(directory)

def stable(st):
    return (st.st_dev, st.st_ino, st.st_size, st.st_mtime_ns, st.st_mode, st.st_nlink)

def receipt(st):
    if not stat.S_ISREG(st.st_mode) or st.st_nlink != 1:
        raise ValueError("invalid file")
    return ":".join(map(str, (parent.st_dev, parent.st_ino, *stable(st), st.st_ctime_ns)))

def verify(fd):
    st = os.fstat(fd)
    if receipt(st) != expected or st.st_size != offset:
        raise ValueError("changed")
    return st

def claim(leaf, fd, publish=False):
    # Never unlink a shared leaf. Move to a fresh private directory and
    # compare the claimed file with the still-open original across rename.
    private = ".claim-" + secrets.token_hex(16)
    os.mkdir(private, 0o700, dir_fd=directory)
    box = os.open(private, os.O_RDONLY | os.O_DIRECTORY | os.O_NOFOLLOW, dir_fd=directory)
    try:
        before = verify(fd)
        if os.listdir(box):
            raise ValueError("occupied claim")
        os.rename(leaf, "held", src_dir_fd=directory, dst_dir_fd=box)
        def held():
            return os.stat("held", dir_fd=box, follow_symlinks=False)
        def link(target):
            os.link("held", target, src_dir_fd=box, dst_dir_fd=directory, follow_symlinks=False)
        if stable(held()) != stable(before) or stable(os.fstat(fd)) != stable(before):
            # Restore a racing replacement without overwriting a newer leaf.
            # If restoration is unsafe, leave the claim intact.
            import ctypes
            restore = ctypes.CDLL(None).renameat2
            if restore(box, b"held", directory, os.fsencode(leaf), 1) != 0: # RENAME_NOREPLACE
                raise ValueError("claim retained")
            raise ValueError("changed")
        linked = False
        try:
            if publish:
                link(name)
                linked = True
        finally:
            wanted = (*stable(before)[:-1], 2 if linked else 1)
            if stable(held()) != wanted or stable(os.fstat(fd)) != wanted:
                raise ValueError("changed claim")
            os.unlink("held", dir_fd=box)
    finally:
        try:
            if os.path.samestat(os.fstat(box), os.stat(private, dir_fd=directory, follow_symlinks=False)):
                os.rmdir(private, dir_fd=directory)
        except OSError:
            pass
        os.close(box)

if op in ("cleanup", "rollback"):
    leaf = temp if op == "cleanup" else name
    fd = os.open(leaf, os.O_RDONLY | os.O_NOFOLLOW | os.O_NONBLOCK, dir_fd=directory)
    claim(leaf, fd)
elif op == "start":
    fd = os.open(temp, os.O_WRONLY | os.O_CREAT | os.O_EXCL | os.O_NOFOLLOW, 0o600, dir_fd=directory)
    print(receipt(os.fstat(fd)))
elif op == "append":
    fd = os.open(temp, os.O_WRONLY | os.O_APPEND | os.O_NOFOLLOW | os.O_NONBLOCK, dir_fd=directory)
    with os.fdopen(fd, "ab") as out:
        verify(fd)
        out.write(base64.b64decode(sys.stdin.buffer.read(1398105), validate=True))
        out.flush()
        print(receipt(os.fstat(fd)))
elif op == "finish":
    fd = os.open(temp, os.O_RDONLY | os.O_NOFOLLOW | os.O_NONBLOCK, dir_fd=directory)
    with os.fdopen(fd, "rb") as source:
        st = verify(fd)
        sha = hashlib.sha256()
        while chunk := source.read(4194304):
            sha.update(chunk)
        after = os.fstat(source.fileno())
        if sha.hexdigest() != digest or (st.st_size, st.st_ctime_ns) != (after.st_size, after.st_ctime_ns):
            raise ValueError("integrity")
        current = os.stat(temp, dir_fd=directory, follow_symlinks=False)
        if (current.st_dev, current.st_ino, current.st_ctime_ns) != (after.st_dev, after.st_ino, after.st_ctime_ns):
            raise ValueError("changed")
        claim(temp, fd, publish=True)
        print(receipt(os.fstat(fd)))
else:
    raise ValueError("invalid operation")
`;

type CopyContext = { sandbox?: SandboxRunner; assertInvocationCurrent?: () => void };

export async function stageDownloadedCopy(
  context: CopyContext, requested: unknown,
  artifact: { id: string; name: string; sizeBytes: number },
  sha256: string, signal?: AbortSignal, retainRollback?: (rollback: () => Promise<void>) => void,
) {
  if (requested !== true) return {};
  const { sandbox, assertInvocationCurrent } = context;
  if (!sandbox || !assertInvocationCurrent) return { sandboxCopy: { ok: false, error: "sandbox_unavailable" } };
  const name = randomUUID() + (/\.[A-Za-z0-9]{1,12}$/u.exec(artifact.name)?.[0] ?? ".bin");
  let receipt = "";
  const run = async (op: string, offset: number, input?: string) => {
    const cleanup = op === "cleanup" || op === "rollback";
    if (!cleanup) {
      signal?.throwIfAborted();
      assertInvocationCurrent();
    }
    const outcome = await sandbox.run({
      argv: ["python3", "-I", "-c", program, op, name, String(offset), sha256, receipt],
      input, signal: cleanup ? undefined : signal, maxOutputBytes: 4096,
    });
    if (outcome.code !== 0) throw new Error("sandbox_copy_failed");
    if (!cleanup) {
      // A missing receipt cannot authorize a subsequent Python mutation.
      const next = outcome.stdout?.trim() ?? "";
      if (next && !/^(-?[0-9]{1,24}:){8}-?[0-9]{1,24}$/u.test(next)) throw new Error("invalid_receipt");
      receipt = next;
    }
  };
  let opened: Awaited<ReturnType<Awaited<ReturnType<typeof root>>["open"]>> | undefined;
  let started = false, offset = 0;
  try {
    assertInvocationCurrent();
    const path = await resolveMediaBufferPath(artifact.id, "inbound");
    const dir = await root(dirname(path), { hardlinks: "reject", symlinks: "reject" });
    opened = await dir.open(basename(path), { hardlinks: "reject", symlinks: "reject" });
    if (!opened.stat.isFile() || opened.stat.size !== artifact.sizeBytes) throw new Error("sandbox_copy_failed");
    const hash = createHash("sha256");
    await run("start", 0);
    started = true;
    while (offset < artifact.sizeBytes) {
      const chunk = Buffer.allocUnsafe(Math.min(CHUNK_BYTES, artifact.sizeBytes - offset));
      const { bytesRead } = await opened.handle.read(chunk, 0, chunk.length, offset);
      if (bytesRead !== chunk.length) throw new Error("sandbox_copy_failed");
      hash.update(chunk);
      await run("append", offset, chunk.toString("base64"));
      offset += bytesRead;
    }
    if (hash.digest("hex") !== sha256) throw new Error("sandbox_copy_failed");
    await run("finish", artifact.sizeBytes);
    started = false;
    if (receipt) retainRollback?.(() => run("rollback", artifact.sizeBytes).catch(() => undefined));
    return { sandboxCopy: { ok: true, relativePath: "graph-transfer/" + name, bytes: artifact.sizeBytes } };
  } catch {
    return { sandboxCopy: { ok: false, error: "sandbox_copy_failed" } };
  } finally {
    await opened?.handle.close().catch(() => undefined);
    if (started) await run("cleanup", offset).catch(() => undefined);
  }
}
