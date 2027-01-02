import {partitionRows,type FeedItem} from "./connection-feed.js";
type Target={drive:string;item:string};
// Internal candidates only, never a disclosure decision.
export function logicalFiles(root:Target, source:(t:Target)=>Iterable<FeedItem>|undefined,
  allowed:(path:string,row:FeedItem)=>boolean, budget:number|undefined=undefined, entered?:(directory:string)=>void,
  visit?:(file:{driveId:string;itemId:string;path:string},row:Readonly<FeedItem>)=>void,
  indexes=new Map<string,Map<string,FeedItem[]>>()) {
  // A full feed needs both indexing and traversal. Keep explicit callers
  // (retention) on their shared hard cap; bound alias expansion separately.
  let indexing=partitionRows, visiting=partitionRows;
  const files:{driveId:string;itemId:string;path:string}[]=[];
  let complete=true;
  const stack=[{target:root,folder:root.item,prefix:"",ancestors:new Set<string>()}];
  while(stack.length) {
    const {target,folder,prefix,ancestors}=stack.pop()!;
    const node=JSON.stringify([target.drive,folder]);
    if(ancestors.has(node)) continue;
    const chain=new Set(ancestors).add(node);
    const key=JSON.stringify([target.drive,target.item]);
    let index=indexes.get(key);
    if(!index) {
      const rows=source(target);
      if(!rows) {complete=false;continue;}
      index=new Map();
      for(const row of rows) {
        if((budget===undefined ? --indexing : --budget)<0) return {files,complete:false,exhausted:true};
        const children=index.get(row.parent)??[];
        children.push(row);
        index.set(row.parent,children);
      }
      indexes.set(key,index);
    }
    entered?.(prefix.slice(0,-1));
    for(const row of index.get(folder)??[]) {
      if((budget===undefined ? --visiting : --budget)<0) return {files,complete:false,exhausted:true};
      if(!row.name || row.name==="." || row.name===".." || /[\\/\x00]/.test(row.name)) {complete=false;continue;}
      const path=prefix+row.name;
      if(!allowed(path,row)) continue;
      if(row.folder) stack.push({target:row.target??target,folder:row.target?.item??row.id,prefix:path+"/",ancestors:chain});
      else {
        const file={driveId:target.drive,itemId:row.id,path};
        if(visit) visit(file,row);
        else files.push(file);
      }
    }
  }
  return {files,complete};
}
