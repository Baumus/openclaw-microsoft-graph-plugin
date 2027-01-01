import {it,expect,vi} from "vitest";
import {logInconclusive} from "./connection-diagnostic.js";

it.each(["ambiguous_alias","incomplete_projection","budget_exhausted","stale_revision","unknown"] as const)(
  "projection host diagnostic: %s",reason=>{
    const info=vi.fn();
    logInconclusive(info,"projection",reason);
    expect(info.mock.calls).toEqual([[JSON.stringify({event:"microsoft_graph_search_inconclusive",phase:"projection",reason})]]);
    expect(()=>logInconclusive(()=>{throw Error("broken sink");},"projection",reason)).not.toThrow();
  });

it("530: emits only allowlisted projection progress, never arbitrary values",()=>{
  const info=vi.fn();
  const event="microsoft_graph_search_inconclusive", phase="projection";
  const reason="incomplete_projection",gap="link_unconfirmed";
  const unsafe="private-path?q=private-name" as never;
  logInconclusive(info,unsafe,reason,gap,"paging");
  logInconclusive(info,phase,unsafe,unsafe,unsafe);
  logInconclusive(info,phase,reason,gap,unsafe);
  logInconclusive(info,"prepare",reason,gap,"queued");
  logInconclusive(info,phase,reason,"link_failed","paging");
  expect(info.mock.calls.map(([line])=>JSON.parse(line))).toEqual([
    {event,phase},{event,phase,reason,gap},{event,phase:"prepare",gap},{event,phase,reason,gap:"link_failed"},
  ]);
  for(const progress of ["queued","loading","paging","restored","backoff","unscheduled"] as const) {
    logInconclusive(info,phase,reason,gap,progress);
    expect(info).toHaveBeenLastCalledWith(JSON.stringify({event,phase,reason,gap,progress}));
  }
});
