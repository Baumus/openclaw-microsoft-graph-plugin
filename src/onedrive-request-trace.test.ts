import { createHash } from "node:crypto";
import { afterEach, expect, it, vi } from "vitest";
import { oneDriveRequestTrace } from "./onedrive-request-trace.js";

afterEach(() => vi.unstubAllEnvs());

it("correlates outgoing list and create targets without disclosing paths or Graph contents", async () => {
  const events: string[] = [];
  const scope = ["acct", "root", "Shared/Synthetic"] as const;
  vi.stubEnv("OPENCLAW_GRAPH_TRACE_FOLDER_SHA256", createHash("sha256").update(JSON.stringify(scope)).digest("hex"));
  const transport = vi.fn<typeof fetch>(async (_url, init) => new Response("private response", { status: init?.method === "PUT" ? 404 : 200 }));
  const list = oneDriveRequestTrace(x => events.push(x), "list", ...scope, transport);
  const write = oneDriveRequestTrace(x => events.push(x), "create", ...scope, transport);
  const url = "https://graph.microsoft.com/v1.0/drives/synthetic-drive/items/synthetic-parent";
  await list(url + "/children?skiptoken=sensitive");
  const response = await write(url + ":/private.pdf:/content", { method: "PUT", headers: { authorization: "Bearer synthetic-secret" } });
  expect(await response.text()).toBe("private response");
  expect(events).toHaveLength(2);
  const [a, b] = events.map(x => JSON.parse(x));
  expect(b).toMatchObject({ correlation: a.correlation, drive: a.drive, parent: a.parent, generation: a.generation, build: a.build, phase: "create_request", status: 404 });
  expect(b.call).not.toBe(a.call);
  expect(events.join("")).not.toMatch(/synthetic-drive|synthetic-parent|private.pdf|synthetic-secret|sensitive|private response/);
});

it("never guesses a parent ID from a path-relative request and ignores unrelated scopes", async () => {
  const events: string[] = [];
  const scope = ["acct", "root", "Shared"] as const;
  vi.stubEnv("OPENCLAW_GRAPH_TRACE_FOLDER_SHA256", createHash("sha256").update(JSON.stringify(scope)).digest("hex"));
  const transport: typeof fetch = async () => new Response(null, { status: 404 });
  expect(oneDriveRequestTrace(x => events.push(x), "create", "wrong", "root", "Shared", transport)).toBe(transport);
  await oneDriveRequestTrace(x => events.push(x), "create", ...scope, transport)(
    "https://graph.microsoft.com/v1.0/drives/d/items/root:/Shared/file.pdf:/content", { method: "PUT" });
  expect(JSON.parse(events[0])).toMatchObject({ parent: null, addressing: "path_or_metadata", status: 404 });
});

it("does not emit responses after the diagnostic window closes", async () => {
  const events: string[] = [];
  const scope = ["acct", "root", "Shared"] as const;
  vi.stubEnv("OPENCLAW_GRAPH_TRACE_FOLDER_SHA256", createHash("sha256").update(JSON.stringify(scope)).digest("hex"));
  const now = Date.now();
  const clock = vi.spyOn(Date, "now").mockReturnValue(now);
  try {
    const transport: typeof fetch = async () => {
      clock.mockReturnValue(now + 31 * 60_000);
      return new Response(null, { status: 404 });
    };
    const trace = oneDriveRequestTrace(x => events.push(x), "create", ...scope, transport);
    expect((await trace("https://graph.microsoft.com/v1.0/drives/d/items/p:/synthetic.pdf:/content")).status).toBe(404);
    expect(events).toEqual([]);
  } finally { clock.mockRestore(); }
});
