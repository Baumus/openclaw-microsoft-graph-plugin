import { describe, expect, it, vi } from "vitest";
import { readSecureFile } from "@openclaw/fs-safe/secure-file";
import { acquireFileLock } from "@openclaw/fs-safe/file-lock";
import { createSecretFileAtomic } from "@openclaw/fs-safe/secret";
import { acquireVaultLock } from "./credential-vault.js";

vi.mock("@openclaw/fs-safe/secure-file", () => ({ readSecureFile: vi.fn() }));
vi.mock("@openclaw/fs-safe/file-lock", () => ({ acquireFileLock: vi.fn() }));
vi.mock("@openclaw/fs-safe/secret", () => ({ createSecretFileAtomic: vi.fn() }));

describe("credential vault sentinel admission", () => {
  it.each([
    ["insecure-permissions", "credential_vault_permissions_insecure"],
    ["permission-unverified", "credential_vault_permissions_unverified"],
    ["not-owned", "credential_vault_permissions_unverified"],
  ])("reports %s without admitting, rewriting or exposing the sentinel", async (code, expected) => {
    vi.mocked(readSecureFile).mockRejectedValueOnce(Object.assign(new Error("private-path"), { code }));
    const error = await acquireVaultLock("/synthetic-state", "test").catch((failure: unknown) => failure);
    expect(error).toMatchObject({ message: expected });
    expect(error).not.toHaveProperty("cause");
    expect(acquireFileLock).not.toHaveBeenCalled();
    expect(createSecretFileAtomic).not.toHaveBeenCalled();
  });
});
