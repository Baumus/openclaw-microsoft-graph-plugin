import type { ConnectionPhase } from "./connection-hits.js";
import type { ProjectionReason } from "./connection-view.js";

// Called only at the host's terminal fast-search fallback.
export function logInconclusive(info:(line:string)=>void,
  phase:ConnectionPhase|"route"|"reader"|"filters",reason?:ProjectionReason) {
  try {
    info(JSON.stringify({event:"microsoft_graph_search_inconclusive",phase,
      reason:phase==="projection"?reason:undefined}));
  } catch { /* Diagnostics cannot change the result. */ }
}
