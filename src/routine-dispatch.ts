import { constants } from "node:fs";
import { open, type FileHandle } from "node:fs/promises";
import { join } from "node:path";

type Outcome = "accepted" | "conflict" | "failed";
type Verification = "verified" | "unavailable" | "later_revision" | "discrepancy";
type Status = Outcome | "uncertain";

const uuid = /^[0-9a-f]{8}-(?:[0-9a-f]{4}-){3}[0-9a-f]{12}$/i;
const markers = { accepted: "A", conflict: "C", failed: "F" } as const;

async function previous(path: string): Promise<Status> {
  const file = await open(path, constants.O_RDONLY | constants.O_NOFOLLOW | constants.O_NONBLOCK);
  try {
    if (!(await file.stat()).isFile()) throw new Error("Invalid dispatch state");
    const buffer = Buffer.alloc(2);
    const { bytesRead } = await file.read(buffer);
    // Empty includes in-flight, crash before send and ambiguous transport.
    if (bytesRead !== 1) return "uncertain";
    switch (buffer.toString("latin1", 0, 1)) {
      case markers.accepted: return "accepted";
      case markers.conflict: return "conflict";
      case markers.failed: return "failed";
      default: return "uncertain";
    }
  } finally {
    await file.close();
  }
}

async function attempt(directory: string, operationId: string, send: () => Promise<Outcome>): Promise<Status> {
  if (typeof operationId !== "string" || !uuid.test(operationId) || !directory) {
    throw new Error("Invalid dispatch context");
  }
  const path = join(directory, operationId.toLowerCase() + ".dispatch");
  let claim: FileHandle;
  try {
    claim = await open(path, "wx", 0o600);
  } catch (error) {
    if ((error as NodeJS.ErrnoException)?.code === "EEXIST") return previous(path);
    throw error;
  }

  try {
    await claim.sync();
    const parent = await open(directory, constants.O_RDONLY | constants.O_DIRECTORY | constants.O_NOFOLLOW);
    try {
      await parent.sync();
    } finally {
      await parent.close();
    }

    try {
      const result = await send();
      if (result !== "accepted" && result !== "conflict" && result !== "failed") return "uncertain";
      await claim.writeFile(markers[result]);
      await claim.sync();
      return result;
    } catch {
      return "uncertain";
    }
  } finally {
    // Never unlink a claim, even on failure. Closing cannot undo dispatch.
    await claim.close().catch(() => undefined);
  }
}

async function verify(readback: () => Promise<Verification>): Promise<Verification> {
  try {
    const result = await readback();
    if (result === "verified" || result === "later_revision" || result === "discrepancy") return result;
  } catch {
    // Do not expose provider details or turn read failure into write failure.
  }
  return "unavailable";
}

/**
 * Caller supplies a pre-existing, private, durable directory shared by all
 * continuations, a bound ID, and independently authorized, time-bounded callbacks.
 * send must not retry; conflict/failed require proof of non-application.
 * Throw on ambiguous transport. Never remove claims during cleanup or rollback.
 */
export async function dispatch(
  directory: string,
  operationId: string,
  send: () => Promise<Outcome>,
  readback: () => Promise<Verification>,
) {
  let writeStatus: Status;
  try {
    writeStatus = await attempt(directory, operationId, send);
  } catch {
    throw new Error("Dispatch state unavailable. Do not retry; reconcile by authorized readback.");
  }

  const verification = writeStatus === "accepted" || writeStatus === "uncertain"
    ? await verify(readback) : "not_attempted";
  const nextAction = writeStatus === "uncertain"
    ? "Do not repeat. Reconcile the exact target and version; matching content cannot prove authorship."
    : writeStatus === "conflict" ? "Review the current target before requesting a new authorized change."
    : writeStatus === "failed" ? "Correct the failure before requesting a new authorized change."
    : verification === "verified" ? "No further action."
    : verification === "later_revision" ? "Review the later revision against the accepted version."
    : verification === "discrepancy" ? "Investigate the mismatch in the accepted version; do not overwrite."
    : "Request authorized readback of the accepted version.";
  return {
    writeStatus,
    mutationApplied: writeStatus === "uncertain" ? "unknown" : writeStatus === "accepted",
    verification,
    retrySafety: "do_not_repeat",
    safeToRetry: false,
    nextAction,
  } as const;
}
