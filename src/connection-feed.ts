// Host-only staging for one physical feed. The provider owns URL validation,
// metadata decoding and authentication. The store owns atomic compare-and-swap.
export const partitionRows=300_000;
export type FeedItem = { id: string; parent: string; name: string; folder: boolean;
  target?: { drive: string; item: string }; version?: string; listingOnly?:true };
export type Change = FeedItem | { id: string; deleted: true };
export type FeedPage = { changes: readonly Change[] } & (
  { next: string; checkpoint?: never } | { checkpoint: string; next?: never } | {partial:true;next?:never;checkpoint?:never});
export type FeedBase = { revision: string; checkpoint?: string };
export type FeedHost = {
  priorRow?(id:string):FeedItem|undefined;
  reserve?(bytes:number,rows:number):void;
  supplement?(changes:readonly Change[]):((signal:AbortSignal)=>Promise<Change[]|undefined>)|undefined;
  partial?(changes:readonly Change[]):boolean;
  current(): boolean;
  load(cursor: string | undefined, signal: AbortSignal): Promise<FeedPage>;
  commit(base: FeedBase, changes: readonly Change[], checkpoint: string, successMs: number): boolean;
};
export class FeedFailure extends Error {
  readonly retryAt:number;
  readonly providerDelay:boolean;
  constructor(readonly status:number, header:string|null) {
    super("feed_unavailable");
    const value=header?.trim() ?? "";
    this.providerDelay=!!value;
    const now=Date.now();
    const deadline=/^[0-9]+$/.test(value) ? now+Number(value)*1000 : Date.parse(value);
    this.retryAt=Math.max(now+30000,Number.isNaN(deadline)?0:deadline);
  }
}

export type PageActivity="file"|"folder"|"replay"|"changed"|"deleted"|"mixed_new"|"mixed_known";
function sameItem(a:FeedItem,b:FeedItem){
  return a.name===b.name && a.parent===b.parent && a.folder===b.folder &&
    a.version===b.version && a.listingOnly===b.listingOnly &&
    a.target?.drive===b.target?.drive && a.target?.item===b.target?.item;
}
function ageBand(ms:number){
  return ms<60_000?"recent" as const:ms<300_000?"extended" as const:"long" as const;
}
export type PagingSample={activity?:PageActivity;last?: "recent"|"extended"|"long";pages:"few"|"several"|"many";age:"recent"|"extended"|"long"};
type FeedPass={
  (signal:AbortSignal,budget:number):Promise<"pending"|"published"|{throttled:FeedFailure}>;
  paging?(now:number):PagingSample|undefined;
};

export function stageFeed(host: FeedHost, base: FeedBase):FeedPass {
  const changes = new Map<string, Change>();
  const seen = new Set<string>();
  let cursor = base.checkpoint;
  let observedAt: number | undefined;
  let bytes=0;
  let closed = false;
  let active = false;
  let deferred:{checkpoint:string;check:(signal:AbortSignal)=>Promise<Change[]|undefined>}|undefined;
  let accepted=0;
  let latest:{at:number;activity:PageActivity}|undefined;
  const advance:FeedPass=async (signal,budget)=>{
    if (closed || active || !Number.isSafeInteger(budget) || budget < 1) throw Error("invalid_feed_pass");
    active = true;
    const fence = () => {
      if (signal.aborted || !host.current()) throw Error("obsolete_feed");
    };
    try {
      for (let pageNumber = 0; pageNumber < budget; pageNumber++) {
        fence();
        if(deferred){
          const extra=await deferred.check(signal);
          fence();
          if(extra===undefined) continue;
          closed=true;
          if(!host.commit(base,[...changes.values(),...extra],deferred.checkpoint,observedAt!)) throw Error("obsolete_feed");
          return "published";
        }
        if (cursor) seen.add(cursor);
        observedAt ??= Date.now();
        let page:FeedPage;
        try {
          page = await host.load(cursor, signal);
        } catch (error) {
          // A validated nextLink is still unconsumed. Never suspend a first
          // request, a supplement, or a partially applied page.
          if (error instanceof FeedFailure && error.status===429 && bytes>0 &&
              cursor && seen.size<=2048 && !signal.aborted && host.current()) {
            return {throttled:error};
          }
          throw error;
        }
        fence();
        bytes+=Buffer.byteLength(JSON.stringify(page));
        if(bytes>96*1024*1024 || seen.size>2048) throw Error("feed_limit");
        let activity:PageActivity|undefined;
        let hasNew=false;
        for (const change of page.changes) {
          if (!change.id) throw Error("invalid_feed_item");
          const prior=changes.get(change.id) ?? host.priorRow?.(change.id);
          const kind:PageActivity="deleted" in change ? "deleted" :
            !prior ? (change.folder ? "folder" : "file") :
            !("deleted" in prior) && sameItem(prior,change) ? "replay" : "changed";
          hasNew ||= kind==="file" || kind==="folder";
          activity=activity && activity!==kind ? (hasNew?"mixed_new":"mixed_known") : kind;
          changes.set(change.id, change);
          if(changes.size>partitionRows) throw Error("feed_limit");
        }
        host.reserve?.(bytes,changes.size);
        if (page.next !== undefined) {
          if (!page.next || page.checkpoint !== undefined || seen.has(page.next)) throw Error("invalid_feed_page");
          latest=activity ? {at:Date.now(),activity} : undefined;
          cursor = page.next;
          accepted++;
          continue;
        }
        if ("partial" in page && page.partial===true) {
          fence();
          closed=true;
          if(!host.partial?.([...changes.values()])) throw Error("unavailable_snapshot");
          return "published";
        }
        if (!page.checkpoint) throw Error("missing_checkpoint");
        fence();
        latest=activity ? {at:Date.now(),activity} : undefined;
        const check=host.supplement?.([...changes.values()]);
        accepted++;
        if(check){deferred={checkpoint:page.checkpoint,check};continue;}
        closed = true;
        if (!host.commit(base, [...changes.values()], page.checkpoint, observedAt)) throw Error("obsolete_feed");
        return "published";
      }
      return "pending";
    } catch (error) {
      closed = true;
      throw error;
    } finally {
      active = false;
      if (closed) { changes.clear(); seen.clear(); }
    }
  };
  advance.paging=now=>{
    if(closed || !accepted || observedAt===undefined || now<observedAt) return;
    // Diagnostic bands only; never used for freshness or scheduling.
    const elapsed=now-observedAt;
    if(accepted<10 && elapsed<60_000) return; // ordinary early paging
    const since=latest ? now-latest.at : -1;
    return {...(latest && since>=0 ? {activity:latest.activity,
      last:ageBand(since)} : {}),
      pages:accepted<10?"few":accepted<100?"several":"many",
      age:ageBand(elapsed)};
  };
  return advance;
}
