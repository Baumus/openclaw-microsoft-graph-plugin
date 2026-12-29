import {it,expect} from "vitest";
import {connectionCatalogOracle,referenceFiles} from "./fixtures/connection-catalog-oracle.js";
import {logicalFiles} from "./connection-paths.js";
import {decodePage,feedUrl} from "./connection-page.js";
import type {FeedItem} from "./connection-feed.js";
it.each(["initial","retarget","move","remove"] as const)("449: matches independent logical identities %s",snapshot=>{
  const {root,pages}=connectionCatalogOracle(65,snapshot,true);
  const feeds=new Map<string,FeedItem[]>();
  for(const page of pages.values()) for(const row of page.value) {
    const drive=row.parentReference.driveId;
    const t={drive,item:drive==="home"?"anchor":"folder"};
    const change=decodePage(t,{value:[row],"@odata.deltaLink":feedUrl(t)}).changes[0];
    if("deleted" in change) throw Error("unexpected deletion");
    feeds.set(drive,[...feeds.get(drive)??[],change]);
  }
  const start={drive:root.driveId,item:root.itemId};
  const result=logicalFiles(start,t=>feeds.get(t.drive),()=>true);
  expect(result.complete).toBe(true);
  const sort=(a:{path:string},b:{path:string})=>a.path.localeCompare(b.path);
  expect(result.files.sort(sort)).toEqual(referenceFiles(root,pages).sort(sort));
  feeds.delete("deep-site-0");
  expect(logicalFiles(start,t=>feeds.get(t.drive),()=>true).complete).toBe(false);
  const hidden=logicalFiles(start,t=>feeds.get(t.drive),p=>!["Link 0","Link 1"].includes(p));
  expect(hidden.complete).toBe(true);
  expect(hidden.files.some(f=>f.driveId==="site-0")).toBe(false);
});
