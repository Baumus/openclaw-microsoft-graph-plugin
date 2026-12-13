import type { createOutlookCronInspectionService } from "./mail-assignment-cron-service.js";

type Service = ReturnType<typeof createOutlookCronInspectionService>;
type Authority = {
  personProfileId?: string;
  scopes: readonly string[];
  assertCurrent(): void;
  revalidate(): Promise<void>;
};

export async function readNativeAuthority(): Promise<Authority | undefined> {
  const subpath = "openclaw/plugin-sdk/gateway-request-authority";
  // Older compatible hosts do not expose this capability; refuse staging.
  const sdk = await import(subpath) as { getGatewayRequestAuthorityV1?: () => Authority | undefined };
  return sdk.getGatewayRequestAuthorityV1?.();
}

export function createOutlookCronStageHandler(
  service: Pick<Service, "stage">, readAuthority = readNativeAuthority,
  repair?: (agentId: string, intervalMs: number) => void,
) {
  return async ({ params, respond }: {
    params: unknown;
    respond(ok: boolean, payload?: unknown, error?: { code: string; message: string }): void;
  }) => {
    try {
      if (!params || Object.getPrototypeOf(params) !== Object.prototype) throw Error();
      const p = params as Record<string, unknown>;
      if (repair && (p.confirm !== "replace-missing-only" || typeof p.previousId !== "string" ||
          !/^[a-zA-Z0-9_-]{1,128}$/.test(p.previousId))) throw Error();
      if (Reflect.ownKeys(p).length !== (repair ? 4 : 2) || typeof p.agentId !== "string" ||
          !/^[a-z0-9][a-z0-9_-]{0,63}$/.test(p.agentId) || typeof p.intervalMs !== "number" ||
          !Number.isSafeInteger(p.intervalMs) || p.intervalMs < 60_000 || p.intervalMs > 86_400_000) throw Error();
      const authority = await readAuthority();
      if (!authority?.personProfileId || !authority.scopes.includes("operator.admin")) throw Error();
      await authority.revalidate();
      const assertCurrent = () => {
        authority.assertCurrent();
        repair?.(p.agentId as string, p.intervalMs as number);
      };
      assertCurrent();
      const status = await service.stage({ ...(repair ? { activate: true, replaceMissingId: p.previousId as string } : {}), agentId: p.agentId, intervalMs: p.intervalMs, assertCurrent, revalidate: () => authority.revalidate() });
      await authority.revalidate();
      assertCurrent();
      respond(true, { status });
    } catch {
      respond(false, undefined, { code: "INVALID_REQUEST", message: "Current personal administrator authority and valid Outlook Cron request required." });
    }
  };
}
