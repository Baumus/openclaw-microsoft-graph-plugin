import { afterEach, describe, expect, it, vi } from "vitest";
import { driveRead, normalizeDriveSearch } from "./graph.js";
import { resolvePinnedMutation, followsOneDriveShortcuts, listOneDriveShortcuts, resolveOneDriveShortcutPath, searchOneDriveFolder, searchOneDriveShortcuts } from "./onedrive-shortcuts.js";
import type { AllowedRoot } from "./policy.js";

const debug = vi.hoisted(() => Object.assign(vi.fn(), { enabled: true }));
vi.mock("node:util", async (importOriginal) => ({
  ...await importOriginal<typeof import("node:util")>(),
  debuglog: () => debug,
}));
afterEach(() => debug.mockClear());

const root: AllowedRoot = { label: "my-files", path: "/", drive_id: "personal", item_id: "root", include_descendants: true, permissions: { read: true, write: false, delete: false }, agents: {} };
const parent = (driveId: string, id: string) => ({ driveId, id });
const remote = (driveId: string, id: string) => ({ id, parentReference: { driveId }, folder: {} });
const alias = (id = "library-folder") => ({ id: "shortcut", name: "Shared", parentReference: parent("personal", "root"), remoteItem: remote("library", id) });
const manual = { id: "manual", name: "Manual.txt", parentReference: parent("library", "library-folder"), size: 5, file: { mimeType: "text/plain" } };
function graph(options: { changed?: boolean; denied?: boolean; cycle?: boolean } = {}) {
  const calls: string[] = [];
  const fetchFn = vi.fn<typeof fetch>(async input => {
    const url = new URL(String(input));
    expect(url.origin).toBe("https://graph.microsoft.com");
    const path = url.pathname.replace(/^\/v1\.0/, "");
    calls.push(path);
    const target = options.changed ? "new-folder" : "library-folder";
    if (path === "/drives/personal/items/root/children") return Response.json({ value: [alias()] });
    if (path === "/drives/personal/items/root:/Shared:") return Response.json(alias(target));
    if (path === "/drives/library/items/" + target) return options.denied ? new Response(null, { status: 403 }) : Response.json({
      id: target, folder: {}, parentReference: parent("library", "parent"), ...(options.cycle ? { remoteItem: remote("personal", "root") } : {}),
    });
    if (path === "/drives/library/items/library-folder/children") return Response.json({
      value: [manual, { ...manual, id: "outside", name: "Outside.txt", parentReference: parent("library", "sibling") }],
      ...(url.searchParams.has("$skiptoken") ? {} : { "@odata.nextLink": "https://graph.microsoft.com/v1.0/drives/library/items/library-folder/children?$skiptoken=next" }),
    });
    if (path === "/drives/library/items/library-folder:/Manual.txt:") return Response.json(manual);
    if (path === "/drives/library/items/manual/content") return new Response("hello");
    throw new Error("unexpected fixture request: " + path);
  });
  return { fetchFn, calls };
}

describe("OneDrive shortcut diagnostics", () => {
  const stages = ["alias_metadata", "remote_target_metadata", "target_children"] as const;
  for (const status of [401, 403]) {
    it.each(stages)(`reports %s HTTP ${status} without changing authorization mapping`, async stage => {
      const replies = [
        () => Response.json(alias()),
        () => Response.json({ id: "library-folder", folder: {} }),
        () => Response.json({ value: [] }),
      ];
      const failedAt = stages.indexOf(stage);
      let index = 0;
      const fetchFn = vi.fn<typeof fetch>(async (_input, init) => {
        expect(new Headers(init?.headers).get("authorization")).toBe("Bearer private-token");
        const current = index++;
        if (current === failedAt) return Response.json({
          error: { code: "ErrorAccessDenied", message: "private-token https://private.invalid/ Shared library-folder", innerError: { requestId: "private-id" } },
        }, { status });
        return replies[current]!();
      });
      await expect(listOneDriveShortcuts(root, "Shared", "private-token", 10, undefined, undefined, fetchFn))
        .rejects.toMatchObject({ message: "provider_access_denied", providerStatus: status, providerCode: "ErrorAccessDenied", attempts: 1 });
      expect(fetchFn).toHaveBeenCalledTimes(failedAt + 1);
      expect(debug.mock.calls).toEqual([["stage=%s http_status=%d", stage, status]]);
    });
  }

  it("reports no remote facets without treating ordinary root entries as errors", async () => {
    const fetchFn = vi.fn<typeof fetch>(async () => Response.json({
      value: [{ ...alias(), remoteItem: null, folder: {} }],
    }));
    await expect(listOneDriveShortcuts(root, "", "private-token", 10, undefined, undefined, fetchFn))
      .resolves.toMatchObject({ items: [{ relative_path: "Shared" }], truncated: false });
    expect(debug.mock.calls).toEqual([["stage=root_listing received=%d remote_item_facets=%d filtered=%d", 1, 0, 0]]);
  });

  it("counts facets before parent and name filters without logging item data", async () => {
    const { fetchFn } = graph();
    fetchFn.mockResolvedValueOnce(Response.json({
      value: [alias(), { ...alias(), parentReference: parent("private-drive", "private-parent") }, { ...alias(), name: "private/path" }],
    }));
    const page = await listOneDriveShortcuts(root, "", "private-token", 10, undefined, undefined, fetchFn);
    expect(page.items.map(item => item.relative_path)).toEqual(["Shared"]);
    expect(page.truncated).toBe(true);
    expect(debug.mock.calls).toEqual([["stage=root_listing received=%d remote_item_facets=%d filtered=%d", 3, 3, 2]]);
  });

  it("does not report a status supplied by a transport exception", async () => {
    const fetchFn = vi.fn<typeof fetch>(async () => {
      throw Object.assign(new Error("private URL"), { providerStatus: 403 });
    });
    await expect(listOneDriveShortcuts(root, "Shared", "private-token", 10, undefined, undefined, fetchFn)).rejects.toThrow();
    expect(debug).not.toHaveBeenCalled();
  });
});

describe("authorized shortcut discovery", () => {
  const pin = { path: "Shared", alias_drive_id: "personal", alias_item_id: "shortcut", drive_id: "library", item_id: "library-folder" };
  const pinned = { ...root, shortcut_bindings: [pin] };
  const target = { ...remote("library", "library-folder"), name: "Physical" };
  function fixture(rows: unknown[], direct: unknown = alias(), original: unknown = target) {
    const calls: string[] = [];
    const fetchFn: typeof fetch = async input => {
      const url = new URL(String(input));
      const path = url.pathname.slice("/v1.0".length);
      calls.push(path);
      switch (path) {
        case "/drives/personal/items/root": return Response.json(remote("personal", "root"));
        case "/drives/personal/items/root/children": return Response.json({ value: rows });
        case "/drives/personal/items/root:/Shared:": return Response.json(direct);
        case "/drives/library/items/library-folder": return original === null ? new Response(null, { status: 404 }) : Response.json(original);
        case "/drives/library/items/library-folder/children": return Response.json({ value: [manual] });
        default: throw new Error("unexpected request");
      }
    };
    return { calls, fetchFn };
  }
  const list = (fetchFn: typeof fetch, grant: AllowedRoot = pinned) =>
    listOneDriveShortcuts(grant, "", "fixture", 10, undefined, undefined, fetchFn);
  const search = (fetchFn: typeof fetch, grant: AllowedRoot = pinned) =>
    searchOneDriveFolder(grant, "", normalizeDriveSearch("Manual.txt", "filename_exact"), {}, "fixture", 10, undefined, undefined, fetchFn);

  it.each([
    { kind: "omitted", rows: [], counts: [1, 0, 0] },
    { kind: "remote-only folder", rows: [alias()], counts: [0, 0, 0] },
    { kind: "missing facet", rows: [{ ...alias(), remoteItem: null }], counts: [0, 1, 0] },
    { kind: "missing parent", rows: [{ ...alias(), parentReference: null }], counts: [0, 0, 1] },
    { kind: "wrong parent", rows: [{ ...alias(), parentReference: parent("personal", "other") }], counts: [0, 0, 1] },
  ])("uses fresh metadata, not the $kind child, for list and search", async ({ rows, counts }) => {
    const { fetchFn } = fixture(rows);
    expect(await list(fetchFn)).toMatchObject({ completeness: "complete", items: [
      { id: "library-folder", name: "Shared", relative_path: "Shared", is_folder: true },
    ] });
    expect(await search(fetchFn)).toMatchObject({ scan_complete: true, items: [{ id: "manual", relative_path: "Shared/Manual.txt" }] });
    expect(debug.mock.calls[0]).toEqual([expect.stringContaining("stage=discovery"), 0, 1, ...counts, 0]);
    expect(JSON.stringify(debug.mock.calls)).not.toMatch(/Shared|Physical|library|fixture|https:|manual/i);
  });

  it.each([
    { kind: "retargeted", direct: alias("elsewhere") },
    { kind: "replaced", direct: { ...alias(), id: "replacement" } },
    { kind: "unproven alias parent", direct: { ...alias(), parentReference: null } },
    { kind: "missing target drive", original: { ...target, parentReference: null } },
    { kind: "wrong drive", original: remote("other", "library-folder") },
    { kind: "wrong item", original: remote("library", "other") },
    { kind: "disconnected", original: null },
  ])("does not fabricate a $kind binding", async ({ direct, original }) => {
    const { fetchFn, calls } = fixture([], direct, original);
    expect(await list(fetchFn)).toMatchObject({ completeness: "partial", items: [] });
    expect(await search(fetchFn)).toMatchObject({ scan_complete: false, items: [], coverage: { terminal_reason: "coverage_gap" } });
    expect(calls.some(p => p.includes("elsewhere") || p.endsWith("library-folder/children"))).toBe(false);
    expect(debug.mock.calls).toContainEqual([expect.stringContaining("stage=list_projection"), 0, 1]);
  });

  it("does not override conflicting children with an older binding", async () => {
    const { fetchFn, calls } = fixture([alias(), alias("different")]);
    expect(await list(fetchFn)).toMatchObject({ items: [], completeness: "partial" });
    expect(await search(fetchFn)).toMatchObject({ items: [], scan_complete: false });
    expect(calls.every(path => path.endsWith("/root") || path.endsWith("/root/children"))).toBe(true);
  });

  it("does not probe excluded targets or expose their presence through counts", async () => {
    const grant = { ...root, shortcut_bindings: [] };
    const { fetchFn, calls } = fixture([alias()]);
    const empty = fixture([]);
    expect(await list(fetchFn, grant)).toEqual(await list(empty.fetchFn, grant));
    expect(await search(fetchFn, grant)).toEqual(await search(empty.fetchFn, grant));
    expect(calls).toEqual(empty.calls);
    expect(calls.every(path => path.endsWith("/root") || path.endsWith("/root/children"))).toBe(true);
  });

  it("keeps legacy omissions uncertain and rejects a changed observed edge", async () => {
    const omitted = fixture([]);
    expect(await list(omitted.fetchFn, root)).toMatchObject({ items: [], completeness: "partial" });
    expect(omitted.calls).toHaveLength(1);
    const changed = fixture([alias()], alias("elsewhere"));
    expect(await list(changed.fetchFn, root)).toMatchObject({ items: [], completeness: "partial" });
    expect(changed.calls.some(p => p.includes("elsewhere"))).toBe(false);
  });

  it("deduplicates across pages, honors limit, and rechecks overflow after revocation", async () => {
    const extra = { ...pin, path: "Second", alias_item_id: "second" };
    const grant = { ...root, shortcut_bindings: [pin, extra] };
    const { fetchFn } = fixture([]);
    let changed = false;
    const paged: typeof fetch = async input => {
      const url = new URL(String(input));
      if (url.pathname.endsWith("/children")) return Response.json({ value: [alias()],
        ...(!url.searchParams.has("$skiptoken") ? { "@odata.nextLink": url.origin + url.pathname + "?$skiptoken=last" } : {}) });
      if (url.pathname.endsWith(":/Second:")) return Response.json({ ...alias(), name: "Second", id: changed ? "changed" : "second" });
      return fetchFn(input);
    };
    const page = (state?: Record<string, unknown>) => listOneDriveShortcuts(grant, "", "fixture", 1, state, undefined, paged);
    const first = await page();
    expect(first.items.map(i => i.relative_path)).toEqual(["Shared"]);
    const last = await page(first.continuationState);
    expect(last.items.map(i => i.relative_path)).toEqual(["Second"]);
    expect(last.continuationState).toBeUndefined();
    const full: typeof fetch = async input => new URL(String(input)).pathname.endsWith("/children")
      ? Response.json({ value: [alias()] }) : paged(input);
    const overflow = await listOneDriveShortcuts(grant, "", "fixture", 1, undefined, undefined, full);
    expect(overflow.items.map(i => i.relative_path)).toEqual(["Shared"]);
    expect(overflow.continuationState).toBeDefined();
    changed = true;
    expect(await page(overflow.continuationState)).toMatchObject({ items: [], completeness: "partial" });
  });
});

describe("OneDrive shortcut namespace", () => {
  it("finds a linked file at a OneDrive path and opens it without an extra root", async () => {
    const { fetchFn } = graph();
    const query = normalizeDriveSearch("Manual.txt");
    const hits = await searchOneDriveShortcuts(root, query, "fixture", 1, undefined, undefined, fetchFn);
    expect(hits.items).toMatchObject([{ relative_path: "Shared/Manual.txt", parent: null, root_label: root.label }]);
    const hit = hits.items[0]!;
    if (!("relative_path" in hit)) throw new Error("missing logical path");
    const target = await resolveOneDriveShortcutPath(root, hit.relative_path, "fixture", undefined, fetchFn);
    await expect(driveRead(root, hit.relative_path, "fixture", "text", 1024, undefined, fetchFn, target)).resolves.toMatchObject({ content_text: "hello" });
  });

  it("lists the alias as a folder and filters items outside the resolved target", async () => {
    const { fetchFn } = graph();
    const top = await listOneDriveShortcuts(root, "", "fixture", 10, undefined, undefined, fetchFn);
    expect(top.items).toMatchObject([{ relative_path: "Shared", is_folder: true }]);
    const page = await listOneDriveShortcuts(root, "Shared", "fixture", 10, undefined, undefined, fetchFn);
    expect(page.items.map(item => item.relative_path)).toEqual(["Shared/Manual.txt"]);
    const changed = graph({ changed: true });
    await expect(listOneDriveShortcuts(root, "Shared", "fixture", 10, page.continuationState, undefined, changed.fetchFn)).rejects.toThrow("invalid_continuation");
    expect(changed.calls).not.toContain("/drives/library/items/library-folder/children");
  });

  it("marks denied branches as incomplete and rejects cyclic references", async () => {
    const denied = graph({ denied: true });
    const page = await searchOneDriveShortcuts(root, normalizeDriveSearch("Manual.txt"), "fixture", 10, undefined, undefined, denied.fetchFn);
    expect(page).toMatchObject({ items: [], scan_complete: false });
    const cyclic = graph({ cycle: true });
    await expect(resolveOneDriveShortcutPath(root, "Shared/Manual.txt", "fixture", undefined, cyclic.fetchFn)).rejects.toThrow("invalid_provider_response");
    expect(cyclic.calls).not.toContain("/drives/personal/items/root");
    expect(followsOneDriveShortcuts({ ...root, path: "/scoped" })).toBe(false);
    expect(followsOneDriveShortcuts({ ...root, include_descendants: false })).toBe(false);
  });
});

describe("local indexed routes", () => {
  const projects = { ...root, path: "/Projects", shortcut_bindings: [] };
  const hint = "/drives/personal/root:/Projects/Sub";
  function fixture(path = hint, stale = "", paginate = false) {
    const routes: string[] = [];
    const sub = { id: "sub", name: "Sub", folder: {}, parentReference: parent("personal", "root") };
    const file = (id: string) => ({ id, name: id + ".txt", file: {}, parentReference: { ...parent("personal", "sub"), path } });
    const fetchFn = vi.fn<typeof fetch>(async input => {
      const url = new URL(String(input));
      const key = url.pathname.replace("/v1.0/drives/personal/items/", "");
      if (key === "root/search(q='marker')") {
        if (url.searchParams.has("$skiptoken")) return Response.json({ value: [file("two")] });
        return Response.json({ value: [file("one")], ...(paginate ? { "@odata.nextLink": url.origin + url.pathname + "?$skiptoken=next" } : {}) });
      }
      if (key === "root/children") return Response.json({ value: [] });
      if (key === "root") return Response.json({ id: "root", name: "Projects", folder: {}, parentReference: parent("personal", "drive-root") });
      if (key === "sub") return Response.json(sub);
      if (key === "one" || key === "two") return Response.json(file(key));
      routes.push(key);
      if (key === "root:/Sub:") return Response.json(stale === "folder" ? { ...sub, id: "replacement" } : sub);
      if (key === "sub:/one.txt:" || key === "sub:/two.txt:" || key === "replacement:/one.txt:") {
        const hit = file(key.includes("two") ? "two" : "one");
        return Response.json({ ...hit, id: stale === "file" ? "replacement" : hit.id, parentReference: parent("personal", key.split(":")[0]) });
      }
      return new Response(null, { status: 404 });
    });
    return { fetchFn, routes };
  }

  for (const mode of ["full_text", "provider"] as const) {
    it.each([false, true])("resolves " + mode + " below the selected root on both pages (pinned=%s)", async pinned => {
      const selected = { ...projects, shortcut_bindings: pinned ? [{ path: "Shared", alias_drive_id: "personal",
        alias_item_id: "shortcut", drive_id: "library", item_id: "library-folder" }] : [] };
      const { fetchFn, routes } = fixture(pinned ? "/root:/Pro%6Aects/Sub" : hint, "", true);
      const run = (state?: Record<string, unknown>) => searchOneDriveShortcuts(selected, normalizeDriveSearch("marker", mode), "fixture", 1, state, undefined, fetchFn);
      let page = await run();
      expect(page.items).toMatchObject([{ relative_path: "Sub/one.txt" }]);
      for (let i = 0; i < 3 && page.continuationState; i++) {
        page = await run(page.continuationState);
        if (page.items.length) break;
      }
      expect(page.items).toMatchObject([{ relative_path: "Sub/two.txt" }]);
      expect(routes).toEqual(["root:/Sub:", "sub:/one.txt:", "root:/Sub:", "sub:/two.txt:"]);
    });
  }

  it.each(["/root:/ProjectsOther/Sub", "/root:/Elsewhere/Sub", "/drives/foreign/root:/Projects/Sub",
    "/root:/Projects/%2e%2e", "/root:/Projects/Sub%2FMore", "/root:/Projects/%ZZ", "/root:/Projects//Sub"])(
    "rejects %s before route lookup", async path => {
      const { fetchFn, routes } = fixture(path);
      const page = await searchOneDriveShortcuts(projects, normalizeDriveSearch("marker", "full_text"), "fixture", 1, undefined, undefined, fetchFn);
      expect(page.items).toEqual([]);
      expect(routes).toEqual([]);
      expect(page.scan_complete).toBe(false);
    });

  it.each(["file", "folder"])("rejects a replaced %s after live resolution", async stale => {
    const { fetchFn, routes } = fixture(hint, stale);
    const page = await searchOneDriveShortcuts(projects, normalizeDriveSearch("marker", "provider"), "fixture", 1, undefined, undefined, fetchFn);
    expect(page.items).toEqual([]);
    expect(routes).toEqual(["root:/Sub:", (stale === "folder" ? "replacement" : "sub") + ":/one.txt:"]);
  });
});

describe("indexed shortcut search", () => {
  it.each([
    { denied: false, sibling: false },
    { denied: false, sibling: true },
    { denied: true, sibling: false },
  ])("returns only verified index hits with bounded pagination (%o)", async ({ denied, sibling }) => {
    const query = normalizeDriveSearch("  body-marker.txt  ", "full_text");
    const q = "/search(q='body-marker.txt')";
    const target = "/drives/library/items/library-folder";
    const local = "/drives/personal/items/root";
    const direct = (drive: string, folder: string, id: string, name: string) =>
      ({ id, name, file: {}, parentReference: parent(drive, folder) });
    const first = direct("library", "library-folder", "manual", "Handbook.txt");
    const nested = { id: "nested", name: "Sub Folder", folder: {}, parentReference: parent("library", "library-folder") };
    const second = { ...direct("library", "nested", "second", "Notes.txt"), parentReference: {
      ...parent("library", "nested"), path: "/drives/library/root:/Docs/Project/Sub%20Folder",
    } };
    const outside = { ...second, id: "outside", parentReference: { ...parent("library", "sibling"), path: "/drives/library/root:/Docs/Project-Sibling" } };
    const fetchFn = vi.fn<typeof fetch>(async (input, init) => {
      expect(init?.method ?? "GET").toBe("GET");
      expect(new Headers(init?.headers).get("authorization")).toBe("Bearer fixture");
      const url = new URL(String(input));
      const path = url.pathname.replace(/^\/v1\.0/, "");
      const skip = url.searchParams.get("$skiptoken");
      if (path === local + q) return Response.json(skip === "local-tail" ? { value: [] } : {
        value: [direct("personal", "root", "local", "Local.txt")],
        "@odata.nextLink": `${url.origin}${url.pathname}?$skiptoken=local-tail`,
      });
      if (path === local) return Response.json({ id: "root" });
      if (path === "/drives/personal/items/local") return Response.json({ id: "local", parentReference: parent("personal", "root") });
      if (path === local + ":/Local.txt:") return Response.json(direct("personal", "root", "local", "Local.txt"));
      if (path === local + "/children") return Response.json({ value: [alias(), { ...alias(), id: "shortcut2", name: "Other", parentReference: parent("personal", "root") }, direct("personal", "root", "name-only", "body-marker.txt")] });
      if (path === local + ":/Shared:") return Response.json(alias());
      if (path === local + ":/Other:") return Response.json({ ...alias(), id: "shortcut2", name: "Other" });
      if (path === target) return Response.json({ id: "library-folder", name: "Project", folder: {}, parentReference: { path: "/drives/library/root:/Docs" } });
      if (path === target + q) {
        if (denied) return new Response(null, { status: 403 });
        if (skip === "second") return Response.json({ value: [sibling ? outside : first], "@odata.nextLink": `${url.origin}${url.pathname}?$skiptoken=third` });
        if (skip === "third") return Response.json({ value: [second] });
        return Response.json({ value: [first], "@odata.nextLink": `${url.origin}${url.pathname}?$skiptoken=second` });
      }
      if (path === target + ":/Handbook.txt:") return Response.json(first);
      if (path === target + ":/Sub%20Folder:") return Response.json(nested);
      if (path === "/drives/library/items/nested:/Notes.txt:") return Response.json(second);
      if (path === target + "/children") return Response.json({ value: [] });
      throw new Error("unexpected fixture request: " + path);
    });
    let result = await searchOneDriveShortcuts(root, query, "fixture", 1, undefined, undefined, fetchFn);
    expect(result.items).toMatchObject([{ id: "local", relative_path: "Local.txt", parent: null }]);
    const found = [...result.items];
    for (let pages = 0; result.continuationState && pages < 12; pages++) {
      result = await searchOneDriveShortcuts(root, query, "fixture", 1, result.continuationState, undefined, fetchFn);
      expect(result.items.length).toBeLessThanOrEqual(1);
      if (pages === 0 && !denied) expect(result.items.map(item => item.id)).toEqual(["manual"]);
      expect(result.match_satisfied).toBe(true);
      found.push(...result.items);
    }
    expect(result.continuationState).toBeUndefined();
    expect(result.scan_complete).toBe(!denied && !sibling);
    expect(found.map(item => item.id)).toEqual(denied ? ["local"] : ["local", "manual", "second"]);
    if (!denied) {
      expect(found[1]).toMatchObject({ relative_path: "Shared/Handbook.txt", parent: null });
      expect(found[2]).toMatchObject({ relative_path: "Shared/Sub Folder/Notes.txt", parent: null });
    }
    if (!denied) {
      expect(debug).toHaveBeenCalledWith(
        "stage=target_index_page received=%d verified=%d rejected=%d returned=%d pending=%d", 1, 1, 0, 1, 1,
      );
      if (sibling) expect(debug).toHaveBeenCalledWith(
        "stage=target_index_page received=%d verified=%d rejected=%d returned=%d pending=%d", 1, 0, 1, 0, 1,
      );
    } else {
      expect(debug).toHaveBeenCalledWith("stage=%s http_status=%d", "target_index", 403);
    }
    expect(JSON.stringify(debug.mock.calls)).not.toMatch(/body-marker|fixture|Handbook|library-folder/);
    expect(fetchFn.mock.calls.some(([input]) => /sibling|outside/i.test(String(input)))).toBe(false);
    expect(fetchFn.mock.calls.filter(([input]) => new URL(String(input)).pathname.endsWith(target + q))).toHaveLength(denied ? 2 : 3);
  });
});

it.each(["filename_exact", "full_text"] as const)("walks legacy nested links by route, not globally visited target (%s)", async mode => {
  const base = graph();
  const link = (name: string, driveId = "second", id = "target") => ({
    id: name, name, remoteItem: remote(driveId, id), parentReference: parent("library", "library-folder"),
  });
  const links = [link("Denied"), link("Good"), link("Mirror"), link("Cycle", "personal", "root")];
  const other = { ...manual, parentReference: parent("second", "target") };
  const calls: string[] = [];
  const fetchFn: typeof fetch = async (input, init) => {
    const path = new URL(String(input)).pathname.slice(5);
    calls.push(path);
    if (path === "/drives/library/items/library-folder/children") return Response.json({ value: [manual, ...links] });
    if (path.endsWith(":/Denied:")) return new Response(null, { status: 403 });
    const alias = links.find(x => path.endsWith(":/" + x.name + ":"));
    if (alias) return Response.json(alias);
    if (path === "/drives/second/items/target") return Response.json({ id: "target", folder: {}, parentReference: parent("second", "outside") });
    if (path === "/drives/second/items/target/children") return Response.json({ value: [other] });
    if (path === "/drives/second/items/target:/Manual.txt:") return Response.json(other);
    if (path.includes("/search(")) return Response.json({ value: [path.includes("/second/") ? other : manual] });
    return base.fetchFn(input, init);
  };
  const run = (state?: Record<string, unknown>) => searchOneDriveFolder(root, "Shared", normalizeDriveSearch("Manual.txt", mode),
    {}, "fixture", 1, state, undefined, fetchFn);
  let page = await run();
  const rows = [...page.items];
  for (let i = 0; i < 10 && page.continuationState; i++) {
    page = await run(page.continuationState);
    rows.push(...page.items);
  }
  expect(page).toMatchObject({ scan_complete: false, truncated: false, match_satisfied: true });
  expect(rows.map(row => row.relative_path)).toEqual(["Shared/Manual.txt", "Shared/Good/Manual.txt"]);
  expect(calls.some(path => path.includes("/root/children") || path.includes("outside"))).toBe(false);
});

it("rejects replacement of a legacy alias on resume even when the final target is unchanged", async () => {
  const base = graph();
  const search = normalizeDriveSearch("Manual.txt", "filename_exact");
  const first = await searchOneDriveFolder(root, "Shared", search, {}, "fixture", 1, undefined, undefined, base.fetchFn);
  expect(first.continuationState).toBeDefined();
  const replacement: typeof fetch = async input => new URL(String(input)).pathname.endsWith(":/Shared:")
    ? Response.json({ ...alias(), id: "replacement" }) : base.fetchFn(input);
  await expect(searchOneDriveFolder(root, "Shared", search, {}, "fixture", 1, first.continuationState, undefined, replacement))
    .rejects.toThrow("invalid_continuation");
});

describe("explicit folder search", () => {
  const fullText = normalizeDriveSearch("body marker", "full_text");
  const prefix = "/drives/library/items/library-folder/search(q='body%20marker')";
  it("searches only the resolved target, verifies hits and preserves the alias path across pages", async () => {
    const next = "https://graph.microsoft.com/v1.0" + prefix + "?$skiptoken=fixture";
    const base = graph();
    const fetchFn = vi.fn<typeof fetch>(async (input, init) => {
      const url = new URL(String(input));
      if (url.pathname === "/v1.0" + prefix) return Response.json(url.searchParams.has("$skiptoken")
        ? { value: [manual] }
        : { value: [manual, { ...manual, id: "foreign", parentReference: parent("library", "sibling") }], "@odata.nextLink": next });
      return base.fetchFn(input, init);
    });
    const first = await searchOneDriveFolder(root, "Shared", fullText, { fileExtension: "txt" }, "fixture", 2, undefined, undefined, fetchFn);
    expect(first).toMatchObject({ items: [{ relative_path: "Shared/Manual.txt" }], match_basis: "provider_index", coverage: { status: "partial" } });
    const second = await searchOneDriveFolder(root, "Shared", fullText, { fileExtension: "txt" }, "fixture", 2, first.continuationState, undefined, fetchFn);
    expect(second).toMatchObject({ items: [], match_satisfied: true, scan_complete: false, truncated: false });
    expect(second.continuationState).toBeUndefined();
    expect(base.calls.filter(path => path.includes("/children")).every(path => path.endsWith("/items/library-folder/children"))).toBe(true);
    await expect(searchOneDriveFolder(root, "Shared", fullText, {}, "fixture", 2, { ...first.continuationState, target: "/wrong" }, undefined, fetchFn)).rejects.toThrow("invalid_continuation");
  });

  it("verifies nested index hits when the selected library has no parent path", async () => {
    const nested = { ...manual, name: "Nested.txt", id: "nested",
      parentReference: { ...parent("library", "subfolder"), path: "/drives/library/root:/Sub" } };
    const base = graph();
    const fetchFn = vi.fn<typeof fetch>(async (input, init) => {
      const url = new URL(String(input));
      if (url.pathname === "/v1.0" + prefix) return Response.json({ value: [nested, manual, { ...nested, id: "foreign-id" }] });
      if (url.pathname === "/v1.0/drives/library/items/library-folder:/Sub:")
        return Response.json({ id: "subfolder", name: "Sub", folder: {}, parentReference: parent("library", "library-folder") });
      if (url.pathname === "/v1.0/drives/library/items/subfolder:/Nested.txt:") return Response.json(nested);
      return base.fetchFn(input, init);
    });
    const recursive = await searchOneDriveFolder(root, "Shared", fullText, {}, "fixture", 5, undefined, undefined, fetchFn);
    expect(recursive.items.map(x => x.relative_path)).toEqual(["Shared/Sub/Nested.txt", "Shared/Manual.txt"]);
    expect(recursive.coverage).toMatchObject({ includes_descendants: true, status: "partial" });
    fetchFn.mockClear();
    const direct = await searchOneDriveFolder(root, "Shared", fullText, { directOnly: true }, "fixture", 5, undefined, undefined, fetchFn);
    expect(direct.items.map(x => x.relative_path)).toEqual(["Shared/Manual.txt"]);
    expect(direct.coverage).toMatchObject({ includes_descendants: false, status: "complete" });
    expect(fetchFn.mock.calls.some(([input]) => String(input).includes(":/Sub:"))).toBe(false);
  });

  it.each([false, true])("searches physical subfolders without following shortcuts (parent hit: %s)", async parentHit => {
    const base = graph();
    const sub = { id: "subfolder", name: "Sub", folder: {}, parentReference: parent("library", "library-folder") };
    const nested = { ...manual, id: "nested", name: "Nested.txt", parentReference: parent("library", "subfolder") };
    const fetchFn = vi.fn<typeof fetch>(async (input, init) => {
      const path = new URL(String(input)).pathname;
      if (path === "/v1.0" + prefix) return Response.json({ value: parentHit ? [manual] : [] });
      if (path === "/v1.0/drives/library/items/library-folder/children")
        return Response.json({ value: [sub, { ...sub, name: "External", id: "alias", remoteItem: alias().remoteItem }] });
      if (path === "/v1.0/drives/library/items/library-folder:/Sub:") return Response.json(sub);
      if (path === "/v1.0/drives/library/items/subfolder/search(q='body%20marker')") return Response.json({ value: [nested] });
      if (path === "/v1.0/drives/library/items/subfolder:/Nested.txt:") return Response.json(nested);
      if (path === "/v1.0/drives/library/items/subfolder/children") return Response.json({ value: [] });
      return base.fetchFn(input, init);
    });
    let r = await searchOneDriveFolder(root, "Shared", fullText, {}, "fixture", 5, undefined, undefined, fetchFn);
    expect(r).toMatchObject({ items: [{ relative_path: parentHit ? "Shared/Manual.txt" : "Shared/Sub/Nested.txt" }], scan_complete: false, truncated: true });
    const results = [...r.items];
    for (let i = 0; i < 8 && r.continuationState; i++) {
      r = await searchOneDriveFolder(root, "Shared", fullText, {}, "fixture", 5, r.continuationState, undefined, fetchFn);
      results.push(...r.items);
    }
    expect(results.map(x => x.relative_path)).toEqual(parentHit ? ["Shared/Manual.txt", "Shared/Sub/Nested.txt"] : ["Shared/Sub/Nested.txt"]);
    expect(fetchFn.mock.calls.filter(([input]) => new URL(String(input)).pathname.endsWith("/library-folder:/Sub:"))).toHaveLength(2);
    expect(r).toMatchObject({ match_satisfied: true, scan_complete: false, truncated: false });
    expect(fetchFn.mock.calls.some(([input]) => String(input).includes("External"))).toBe(false);
  });

  it.each([14, 64])("advances %i empty index pages without repeated alias lookups or false misses", async (emptyPages) => {
    const base = graph();
    const fetchFn = vi.fn<typeof fetch>(async (input, init) => {
      const url = new URL(String(input));
      if (url.pathname !== "/v1.0" + prefix) return base.fetchFn(input, init);
      const page = Number(url.searchParams.get("$skiptoken") ?? 0);
      return Response.json(page === emptyPages ? { value: [manual] } : {
        value: [], "@odata.nextLink": url.origin + url.pathname + "?$skiptoken=" + (page + 1),
      });
    });
    let r = await searchOneDriveFolder(root, "Shared", fullText, { directOnly: true }, "fixture", 5, undefined, undefined, fetchFn);
    if (emptyPages === 64) {
      expect(r).toMatchObject({ items: [], scan_complete: false, truncated: true, continuation_reason: "work_budget" });
      expect(fetchFn).toHaveBeenCalledTimes(66);
      r = await searchOneDriveFolder(root, "Shared", fullText, { directOnly: true }, "fixture", 5, r.continuationState, undefined, fetchFn);
    } else {
      // 3.33.2: 15 index pages + 30 alias/target resolutions + 1 hit verification.
      expect(fetchFn).toHaveBeenCalledTimes(18);
      expect(base.calls.filter(path => path.endsWith("/root:/Shared:"))).toHaveLength(1);
    }
    expect(r).toMatchObject({ items: [{ relative_path: "Shared/Manual.txt" }], scan_complete: true, truncated: false });
  });

  it.each([false, true])("reaches the child index before draining parent pages (throttle: %s)", async throttle => {
    const base = graph();
    const sub = { id: "subfolder", name: "Sub", folder: {}, parentReference: parent("library", "library-folder") };
    const nested = { ...manual, id: "nested", name: "Nested.txt", parentReference: parent("library", "subfolder") };
    let parentPages = 0, childPages = 0;
    const fetchFn = vi.fn<typeof fetch>(async (input, init) => {
      const url = new URL(String(input));
      if (url.pathname === "/v1.0" + prefix) {
        parentPages++;
        return Response.json(parentPages === 14 ? { value: [] } :
          { value: [], "@odata.nextLink": url.origin + url.pathname + "?$skiptoken=" + parentPages });
      }
      if (url.pathname.endsWith("/items/library-folder/children")) return Response.json({ value: [sub] });
      if (url.pathname.endsWith("/items/library-folder:/Sub:")) return Response.json(sub);
      if (url.pathname.endsWith("/items/subfolder/search(q='body%20marker')")) {
        childPages++;
        if (throttle && childPages === 1) return new Response(null, { status: 429, headers: { "Retry-After": "30" } });
        return Response.json({ value: [nested] });
      }
      if (url.pathname.endsWith("/items/subfolder:/Nested.txt:")) return Response.json(nested);
      if (url.pathname.endsWith("/items/subfolder/children")) return Response.json({ value: [] });
      return base.fetchFn(input, init);
    });
    let r = await searchOneDriveFolder(root, "Shared", fullText, {}, "fixture", 5, undefined, undefined, fetchFn);
    if (throttle) {
      expect(r).toMatchObject({ items: [], continuation_reason: "provider_throttled", scan_complete: false });
      r = await searchOneDriveFolder(root, "Shared", fullText, {}, "fixture", 5, r.continuationState, undefined, fetchFn);
    } else {
      expect(fetchFn).toHaveBeenCalledTimes(7);
    }
    expect(parentPages).toBe(1);
    expect(r).toMatchObject({ items: [{ relative_path: "Shared/Sub/Nested.txt" }], scan_complete: false, truncated: true });
    expect(debug).toHaveBeenCalledWith("stage=scoped_search phase=%s requests=%d fetch_ms=%d", "parent_index", 1, expect.any(Number));
    expect(JSON.stringify(debug.mock.calls)).not.toMatch(/body.marker|fixture|Nested|library-folder/);
    const rest = await searchOneDriveFolder(root, "Shared", fullText, {}, "fixture", 5, r.continuationState, undefined, fetchFn);
    expect(rest).toMatchObject({ items: [], scan_complete: true, match_satisfied: true });
    expect(parentPages).toBe(14);
  });

  it.each([3, 8])("preserves ranked traversal after %i empty children pages", async emptyPages => {
    const base = graph();
    const pages: number[] = [];
    const fetchFn = vi.fn<typeof fetch>(async (input, init) => {
      const url = new URL(String(input));
      if (!url.pathname.endsWith("/library-folder/children")) return base.fetchFn(input, init);
      const page = Number(url.searchParams.get("$skiptoken") ?? 0);
      pages.push(page);
      return Response.json(page === emptyPages ? { value: [manual] } : {
        value: [], "@odata.nextLink": url.origin + url.pathname + "?$skiptoken=" + (page + 1),
      });
    });
    const read = (state?: Record<string, unknown>) => searchOneDriveFolder(root, "Shared",
      normalizeDriveSearch("Manual", "filename_contains"), { liveRank: {} }, "fixture", 5, state, undefined, fetchFn);
    let result = await read();
    if (emptyPages === 8) {
      expect(result).toMatchObject({ items: [], truncated: true, scan_complete: false });
      expect(pages).toHaveLength(8);
      result = await read(result.continuationState);
    }
    expect(result.items).toMatchObject([{ relative_path: "Shared/Manual.txt" }]);
    expect(pages).toEqual(Array.from({ length: emptyPages + 1 }, (_, i) => i));
  });

  it("uses a bounded filename traversal and never widens the start folder", async () => {
    const { fetchFn, calls } = graph();
    const result = await searchOneDriveFolder(root, "Shared", normalizeDriveSearch("Manual.txt", "filename_exact", true), {}, "fixture", 5, undefined, undefined, fetchFn);
    expect(result).toMatchObject({ match_basis: "filename", items: [{ relative_path: "Shared/Manual.txt" }], scan_complete: false });
    expect(calls).not.toContain("/drives/personal/items/root/children");
    expect(calls.every(path => !path.includes("/search("))).toBe(true);
  });

  it("refuses a shortcut outside the existing shortcut policy and a non-descendant grant", async () => {
    const { fetchFn } = graph();
    await expect(searchOneDriveFolder({ ...root, path: "/pinned" }, "Shared", fullText, {}, "fixture", 1, undefined, undefined, fetchFn)).rejects.toThrow("item_not_found");
    expect(fetchFn).toHaveBeenCalledTimes(1);
    await expect(searchOneDriveFolder({ ...root, include_descendants: false }, "Shared", fullText, {}, "fixture", 1, undefined, undefined, fetchFn)).rejects.toThrow("access_denied");
    expect(fetchFn).toHaveBeenCalledTimes(1);
  });
});

describe("bounded child index spike", () => {
  function fixture({ throttle = false, retry = false, early = false, controller }: {
    throttle?: boolean; retry?: boolean; early?: boolean; controller?: AbortController
  } = {}) {
    const base = graph();
    const folder = (name: string) => ({ id: name, name, folder: {}, parentReference: parent("library", "library-folder") });
    const hit = (name: string) => ({ ...manual, id: "file-" + name, parentReference: parent("library", name) });
    let requests = 0, active = 0, peak = 0, failed = false, aborted = 0;
    const fetchFn: typeof fetch = async (input, init) => {
      requests++;
      expect(init?.method ?? "GET").toBe("GET");
      const path = new URL(String(input)).pathname;
      if (path.endsWith("/items/library-folder/children")) return Response.json({ value: [folder("A"), folder("B")] });
      const child = /items\/library-folder:\/([AB]):$/.exec(path)?.[1];
      if (child) return Response.json(folder(child));
      const verification = /items\/([AB]):\/Manual.txt:$/.exec(path)?.[1];
      if (verification) return Response.json(hit(verification));
      if (/items\/library-folder\/search/.test(path)) return Response.json({ value: [] });
      const lane = /items\/([AB])\/search/.exec(path)?.[1];
      if (!lane) {
        if (/items\/[AB]\/children/.test(path)) return Response.json({ value: [] });
        return base.fetchFn(input, init);
      }
      active++;
      peak = Math.max(peak, active);
      if (controller && active === 2) queueMicrotask(() => controller.abort());
      try {
        await new Promise<void>((resolve, reject) => {
          const signal = init?.signal;
          const onAbort = () => { clearTimeout(timer); aborted++; reject(signal?.reason); };
          const timer = setTimeout(() => { signal?.removeEventListener("abort", onAbort); resolve(); }, 80);
          if (signal?.aborted) onAbort();
          else signal?.addEventListener("abort", onAbort, { once: true });
        });
        if (lane === "A" && !failed && (throttle || retry)) {
          failed = true;
          return new Response(null, { status: 429, headers: { "Retry-After": throttle ? "30" : "0" } });
        }
        return Response.json({ value: lane === "B" || early ? [hit(lane), hit(lane)] : [] });
      } finally { active--; }
    };
    return {
      run: (width: 1 | 2, state?: Record<string, unknown>) => searchOneDriveFolder(root, "Shared",
        normalizeDriveSearch("body marker", "full_text", false), {}, "fixture", 5, state, controller?.signal, fetchFn, width),
      counts: () => ({ requests, peak, active, aborted }),
    };
  }

  it("compares the same synthetic request trace at widths one and two", async () => {
    const summaries = [];
    for (const width of [1, 2] as const) {
      const runs = [];
      for (let i = 0; i < 5; i++) {
        debug.mockClear();
        const f = fixture();
        const start = performance.now();
        const result = await f.run(width);
        expect(result.items.map(item => item.relative_path)).toEqual(["Shared/B/Manual.txt"]);
        expect(f.counts()).toMatchObject({ requests: 10, peak: width, active: 0 });
        const phases = Object.fromEntries(debug.mock.calls.filter(call => call[0].includes("fetch_ms")).map(call => [call[1], { requests: call[2], ms: call[3] }]));
        expect(phases).toMatchObject({ child_resolve: { requests: 2 }, child_index: { requests: 2 }, hit_verify: { requests: 2 } });
        runs.push({ ms: Math.round(performance.now() - start), phases });
      }
      summaries.push({ width, runs });
    }
    console.info("synthetic phase comparison", JSON.stringify(summaries));
  });

  it("preserves throttled and uncommitted pages for continuation", async () => {
    const f = fixture({ throttle: true });
    const first = await f.run(2);
    expect(first).toMatchObject({ items: [], continuation_reason: "provider_throttled" });
    const second = await f.run(2, first.continuationState);
    expect(second.items.map(item => item.relative_path)).toEqual(["Shared/B/Manual.txt"]);
    expect(f.counts().requests).toBe(18);
  });

  it("retains transport retries without multiplying the retry policy", async () => {
    const f = fixture({ retry: true });
    expect((await f.run(2)).items).toHaveLength(1);
    expect(f.counts()).toMatchObject({ requests: 11, peak: 2, active: 0 });
  });

  it("retains a speculative later page after an early hit", async () => {
    for (const width of [1, 2] as const) {
      const f = fixture({ early: true });
      const first = await f.run(width);
      expect(first.items.map(item => item.relative_path)).toEqual(["Shared/A/Manual.txt"]);
      expect(f.counts().requests).toBe(width === 1 ? 8 : 12);
      const next = await f.run(width, first.continuationState);
      expect(next.items.map(item => item.relative_path)).toEqual(["Shared/B/Manual.txt"]);
    }
  });

  it("cancels both lanes and returns no continuation on caller abort", async () => {
    const f = fixture({ controller: new AbortController() });
    await expect(f.run(2)).rejects.toMatchObject({ name: "AbortError" });
    expect(f.counts()).toEqual({ requests: 8, peak: 2, active: 0, aborted: 2 });
  });
});

it("lists a legacy shortcut but refuses to route an upload through it without a reviewed binding", async () => {
  const { fetchFn, calls } = graph();
  await listOneDriveShortcuts(root, "Shared", "fixture", 10, undefined, undefined, fetchFn);
  expect(calls).toContain("/drives/library/items/library-folder/children");
  calls.length = 0;
  await expect(resolvePinnedMutation(root, "Shared/report.pdf", "create", "fixture", undefined, fetchFn))
    .rejects.toThrow("access_denied_shortcut_binding_required");
  expect(calls).toEqual(["/drives/personal/items/root:/Shared:"]);
});

it("routes a create through the verified pinned parent, including encoded names", async () => {
  const pinned = { ...root, shortcut_bindings: [{
    path: "Shared", alias_drive_id: "personal", alias_item_id: "shortcut", drive_id: "library", item_id: "library-folder",
  }] };
  const fetchFn = vi.fn<typeof fetch>(async input => {
    const path = new URL(String(input)).pathname;
    if (path.endsWith("root:/Shared:")) return Response.json(alias());
    if (path.endsWith("/items/library-folder")) return Response.json({
      id: "library-folder", folder: {}, parentReference: parent("library", "library-root"),
    });
    throw new Error("unexpected request");
  });
  const result = await resolvePinnedMutation(pinned, "Shared/A & B.pdf", "create", "fixture", undefined, fetchFn);
  expect(result?.pathname).toBe("/drives/library/items/library-folder:/A%20%26%20B.pdf:");
});
