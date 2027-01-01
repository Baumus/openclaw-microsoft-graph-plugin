import {expect,it} from "vitest";
import {connectionRoute} from "./connection-route.js";

const fast={eligible:true,strategy:"fast",hinted:false,ordinaryScopedExact:false,
  fallbackAvailable:true,defaultOpen:false,maintenanceLock:false};
it("isolates maintenance from an unqualified busy lookup",()=>{
  expect(connectionRoute(fast)).toBe("none");
  const lock={...fast,maintenanceLock:true};
  expect(connectionRoute(lock)).toBe("maintenance");
  expect(connectionRoute({...lock,fallbackAvailable:false})).toBe("none");
  expect(connectionRoute({...lock,eligible:false,hinted:true})).toBe("none");
  expect(connectionRoute({...lock,strategy:"reliable"})).toBe("none");
});
it("requires a scoped hint for ordinary exact and an open default fallback",()=>{
  const ordinary={...fast,strategy:undefined,ordinaryScopedExact:true};
  expect(connectionRoute(ordinary)).toBe("none");
  expect(connectionRoute({...ordinary,hinted:true})).toBe("hint");
  expect(connectionRoute({...fast,defaultOpen:true})).toBe("default");
});
it.each(["fast","reliable","exhaustive",undefined] as const)("checks hint precedence and eligibility for %s",strategy=>{
  const q={...fast,strategy,hinted:true,defaultOpen:true,maintenanceLock:true};
  expect(connectionRoute({...q,eligible:false})).toBe("none");
  expect(connectionRoute(q)).toBe("fast"===strategy?"hint":"none");
  expect(connectionRoute({...q,ordinaryScopedExact:true})).toBe(
    strategy==="fast" || strategy===undefined ? "hint" : "none");
});
