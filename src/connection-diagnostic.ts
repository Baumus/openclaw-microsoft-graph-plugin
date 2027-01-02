import type { ConnectionPhase } from "./connection-hits.js";
import type { FeedProgress, ProjectionGap, ProjectionReason } from "./connection-view.js";

const proofStates=["root_pending","reader_replaced","generation_changed"] as const;
export type ProofState=typeof proofStates[number];
type Phase=ConnectionPhase|"route"|"reader"|"filters";
const phases:readonly Phase[]=["projection","prepare","verify","empty","route","reader","filters"];
const reasons:readonly ProjectionReason[]=["incomplete_projection","ambiguous_alias","budget_exhausted","stale_revision","unknown"];
const gaps:readonly ProjectionGap[]=[
  "root_unconfirmed","root_missing","root_probe","root_scan","root_failed","root_other",
  "link_unconfirmed","link_missing","link_probe","link_scan","link_failed","link_other",
];
const states:readonly FeedProgress[]=["queued","loading","paging","backoff","unscheduled","restored"];

// One limiter per registration, not per account, partition or search.
export function resetDiagnostics(info:(line:string)=>void) {
  const due=new Map<string,number>();
  function emit(reason:"root_version_reset"|"root_checkpoint_reset"|"linked_continuation_discarded") {
    try {
      const now=Date.now();
      if(now<(due.get(reason)??0)) return;
      due.set(reason,now+300_000);
      info(JSON.stringify({event:"microsoft_graph_catalog_reset",reason}));
    } catch { /* Never affect maintenance or suppress a different category. */ }
  }
  return (reason:unknown,discardedLinked:boolean)=>{
    if(reason!=="root_version_reset" && reason!=="root_checkpoint_reset") return;
    emit(reason);
    if(discardedLinked===true) emit("linked_continuation_discarded");
  };
}

// Called only at the host's terminal fast-search fallback.
export function logInconclusive(info:(line:string)=>void,
  phase:Phase,reason?:ProjectionReason,gap?:ProjectionGap,progress?:FeedProgress,proof?:ProofState) {
  try {
    if(!phases.includes(phase)) return;
    const state=phase==="projection" && reason==="incomplete_projection" && gap==="link_unconfirmed"
      ? progress : undefined;
    const {pages,age}=state && typeof state==="object" ? state : {pages:undefined,age:undefined};
    const sampled=(pages==="few" || pages==="several" || pages==="many") &&
      (age==="recent" || age==="extended" || age==="long");
    const detail=sampled && typeof state==="object" ? state : undefined;
    const activity=detail?.activity,last=detail?.last;
    const valid=activity!==undefined && ["file","folder","replay","changed","deleted","mixed_new","mixed_known"].includes(activity)
      && (last==="recent" || last==="extended" || last==="long");
    info(JSON.stringify({event:"microsoft_graph_search_inconclusive",phase,
      reason:phase==="projection" && reason && reasons.includes(reason)?reason:undefined,
      gap:(phase==="projection" || phase==="prepare") && gap && gaps.includes(gap)?gap:undefined,
      progress:sampled?"paging":state && states.includes(state)?state:undefined,
      proof:proof && proofStates.includes(proof)?proof:undefined,
      page_activity:valid?activity:undefined,page_age:valid?last:undefined,
      pass_pages:sampled?pages:undefined,pass_age:sampled?age:undefined}));
  } catch { /* Diagnostics cannot change the result. */ }
}
