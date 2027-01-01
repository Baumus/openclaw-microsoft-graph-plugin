import type { ConnectionPhase } from "./connection-hits.js";
import type { FeedProgress, ProjectionGap, ProjectionReason } from "./connection-view.js";

type Phase=ConnectionPhase|"route"|"reader"|"filters";
const phases:readonly Phase[]=["projection","prepare","verify","empty","route","reader","filters"];
const reasons:readonly ProjectionReason[]=["incomplete_projection","ambiguous_alias","budget_exhausted","stale_revision","unknown"];
const gaps:readonly ProjectionGap[]=[
  "root_unconfirmed","root_missing","root_probe","root_scan","root_failed","root_other",
  "link_unconfirmed","link_missing","link_probe","link_scan","link_failed","link_other",
];
const states:readonly FeedProgress[]=["queued","loading","paging","backoff","unscheduled","restored"];

// Called only at the host's terminal fast-search fallback.
export function logInconclusive(info:(line:string)=>void,
  phase:Phase,reason?:ProjectionReason,gap?:ProjectionGap,progress?:FeedProgress) {
  try {
    if(!phases.includes(phase)) return;
    info(JSON.stringify({event:"microsoft_graph_search_inconclusive",phase,
      reason:phase==="projection" && reason && reasons.includes(reason)?reason:undefined,
      gap:(phase==="projection" || phase==="prepare") && gap && gaps.includes(gap)?gap:undefined,
      progress:phase==="projection" && reason==="incomplete_projection" && gap==="link_unconfirmed" &&
        progress && states.includes(progress)?progress:undefined}));
  } catch { /* Diagnostics cannot change the result. */ }
}
