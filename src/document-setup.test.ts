import { describe, it, expect, vi } from "vitest";
import { registerDocumentSetup } from "./document-setup.js";

const image = "a".repeat(64);
const host = async () => ({ supported: true, hardenedAvailable: false });
const setup = (start = vi.fn(async (_id?: string) => ({image})), check = host) => {
  const api = { registerGatewayMethod: vi.fn() };
  registerDocumentSetup(api, check, start);
  const [name, handler, options] = api.registerGatewayMethod.mock.calls[0];
  expect(name).toBe("microsoft-graph.documents.setup");
  expect(options).toEqual({scope:"operator.admin"});
  return async (params: unknown) => {
    const respond = vi.fn();
    await handler({params, respond});
    return respond.mock.calls[0];
  };
};

describe("operator document provisioning", () => {
  const status = { action: "status" };
  const install = { action: "install", confirm: true };
  it("uses explicit confirmation and never forwards arbitrary parameters", async () => {
    const start = vi.fn(async () => ({image}));
    const request = setup(start);
    expect((await request(status))[1].state).toBe("idle");
    for (const p of [null, [], {}, {action:"install"}, {...install,confirm:1},
      {...install,command:"invalid"}, {...install,image}, {...status,accountId:"a"},
      {...install,action:"verify",image:"latest"}, {...install,action:"verify",image:"a".repeat(63)}]) {
      expect((await request(p))[0]).toBe(false);
    }
    expect(start).not.toHaveBeenCalled();
    expect((await request(install))[1].state).toBe("running");
    expect(start).toHaveBeenCalledWith(undefined);
    expect((await request(status))[1]).toMatchObject({state:"ready",image});
  });
  it("does not start unsupported hosts or duplicate concurrent builds", async () => {
    const start = vi.fn(() => new Promise<{image:string}>(() => {}));
    expect((await setup(start, async () => ({supported:false,hardenedAvailable:false}))(install))[1].state).toBe("error");
    expect(start).not.toHaveBeenCalled();
    const request = setup(start);
    await request(install);
    expect((await request(install))[0]).toBe(false);
    expect(start).toHaveBeenCalledTimes(1);
  });
  it("requires the requested local image; suppresses subprocess diagnostics", async () => {
    const start = vi.fn(async (_id?:string) => ({image})).mockRejectedValueOnce(Error("private"));
    const request = setup(start);
    for (const expected of [image,"b".repeat(64)]) {
      await request({action:"verify",confirm:true,image:expected});
      expect(start).toHaveBeenCalledWith(expected);
      expect((await request(status))[1]).toMatchObject({state:"error",reason:"setup_failed"});
    }
  });
  it.skipIf(!process.env.GRAPH_DOCUMENT_IMAGE)("runs the actual packaged synthetic probe", async () => {
    const api = {registerGatewayMethod:vi.fn()};
    registerDocumentSetup(api);
    const handler = api.registerGatewayMethod.mock.calls[0][1];
    const request = async (params:unknown) => {
      const respond = vi.fn();
      await handler({params,respond});
      return respond.mock.calls[0][1];
    };
    const id = process.env.GRAPH_DOCUMENT_IMAGE;
    expect((await request({action:"verify",confirm:true,image:id})).state).toBe("running");
    await vi.waitFor(async () => {
      expect(await request(status)).toMatchObject({state:"ready",image:id});
    }, {interval:500, timeout:160000});
  }, 170000);
});
