import type {FeedItem} from "./connection-feed.js";
import {logicalFiles} from "./connection-paths.js";

type Target={drive:string;item:string};
export type RetentionView={root:Target;allowed:(path:string,row:FeedItem)=>boolean};

// A Delta cursor is usable only with its full base. Skip mixed feeds on
// disk rather than risk losing descendants after a subsequent folder move.
export function retainedRows(views:readonly RetentionView[],
  source:(target:Target)=>Iterable<FeedItem>|undefined) {
  const feeds=new Map<string,FeedItem[]>();
  const accepted=new Set<FeedItem>();
  const owners=new Set<FeedItem>();
  let budget=4000000;
  try {
    for(const view of views) {
      if(--budget<0) throw Error("projection_limit");
      const traversal=logicalFiles(view.root,target=>{
        const id=JSON.stringify([target.drive,target.item]);
        let rows=feeds.get(id);
        if(!rows) {
          const supplied=source(target);
          if(!supplied) return;
          rows=[];
          for(const row of supplied) {
            if(--budget<0 || owners.has(row)) throw Error("invalid_source");
            owners.add(row);
            rows.push(row);
          }
          feeds.set(id,rows);
        }
        budget-=rows.length;
        if(budget<0) throw Error("projection_limit");
        return rows;
      },(path,row)=>{
        if(--budget<0) throw Error("projection_limit");
        if(view.allowed(path,row)!==true) return false;
        accepted.add(row);
        return true;
      },budget,undefined,()=>{});
      if(traversal.exhausted) throw Error("projection_limit");
    }
    return accepted;
  } catch {throw Error("retention_projection_failed");}
}

// Root grants are uniform within a root. Do not retain dynamic links
// under a pinned policy, or through a non-recursive grant.
export function retentionViews(roots:readonly import("./policy.js").AllowedRoot[]):RetentionView[] {
  return roots.filter(r=>r.permissions.read && r.drive_id && r.item_id &&
    Object.values(r.agents).some(agent=>agent.permissions.read===true))
    .map(r=>({
      root:{drive:r.drive_id,item:r.item_id},
      allowed:(path,row)=>{
        if(!r.include_descendants && path.includes("/")) return false;
        if(row.target) return r.include_descendants && r.path==="/" && r.shortcut_bindings===undefined;
        return true;
      }
    }));
}
