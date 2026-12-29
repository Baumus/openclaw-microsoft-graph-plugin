// Only the opaque token survives a restart. The authenticated request
// reconstructs its collection from the current, independently bound target.
export function checkpointToken(validatedUrl:string):string {
  const params=new URL(validatedUrl).searchParams;
  const tokens=params.getAll("token");
  if(tokens.length!==1 || !tokens[0] || /^[a-z][a-z0-9+.-]*:/i.test(tokens[0]) || tokens[0].length>8192 ||
      /[\s\x00-\x1f\x7f\uFFFD]/.test(tokens[0]) ||
      [...params.keys()].some(k=>k!=="token" && k!=="$select") ||
      params.getAll("$select").length>1 ||
      (params.has("$select") && params.get("$select")!=="id,parentReference,name,folder,file,remoteItem,deleted,eTag"))
    throw Error("invalid_checkpoint");
  return tokens[0];
}
export function checkpointUrl(collection:string,token:string):string {
  const url=collection.split("?")[0]+"?token="+encodeURIComponent(token);
  if(checkpointToken(url)!==token || url.length>16384) throw Error("invalid_checkpoint");
  return url;
}
