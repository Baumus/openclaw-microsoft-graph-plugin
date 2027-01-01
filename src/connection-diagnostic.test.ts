import {it,expect,vi} from "vitest";
import {logInconclusive} from "./connection-diagnostic.js";

it.each(["ambiguous_alias","incomplete_projection","budget_exhausted","stale_revision","unknown"] as const)(
  "projection host diagnostic: %s",reason=>{
    const info=vi.fn();
    logInconclusive(info,"projection",reason);
    expect(info.mock.calls).toEqual([[JSON.stringify({event:"microsoft_graph_search_inconclusive",phase:"projection",reason})]]);
    expect(()=>logInconclusive(()=>{throw Error("broken sink");},"projection",reason)).not.toThrow();
  });
