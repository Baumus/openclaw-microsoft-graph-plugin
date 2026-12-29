// Deny acquisition until the deployment can attest isolation and identity.
// A configuration flag, filesystem mode or agent grant alone is insufficient.
// The host owns the handle and key lifetime. Replace the immutable lease on
// any identity, consent, key, storage or isolation change.
export type ConnectionLease = Readonly<{
  account:string; tenant:string; principal:string; epoch:string;
  db:import("node:sqlite").DatabaseSync;
  key:Buffer;
}>;
export function isolatedGeneration(_stateDir:string,_account:string):ConnectionLease|undefined {
  return undefined;
}
