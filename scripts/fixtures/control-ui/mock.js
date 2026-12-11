// Browser ESM. Each factory owns its in-memory gateway; nothing is transmitted.
const authErrors = ["credential_scope_missing","credential_vault_conflict","credential_vault_conflict_exists","credential_vault_conflict_identity","credential_vault_conflict_changed","credential_vault_conflict_policy_changed","credential_vault_conflict_quarantined","credential_vault_permissions_insecure","credential_vault_permissions_unverified","credential_vault_locked","credential_vault_unavailable","device_authorization_failed","device_authorization_transport_failed","device_authorization_invalid_response","device_authorization_start_rejected","device_authorization_token_rejected","device_authorization_invalid_token_fields","credential_vault_write_failed","device_authorization_declined","device_authorization_expired","device_authorization_cancelled","device_authorization_in_progress"];
export const agentRows = [{id:'main',name:'Demo-Agent'},{id:'reise',name:'Reiseplanung'}];
export const scenarios = ['connected','missing','quarantined','unavailable','missing-scopes','update','disabled','include','include-ownership','tool-reconcile','accounts','conflict','save-error','restart-required','pending','folder-error','shortcut-tree-empty','device-status-interrupted','calendar-error','invalid-policy','global-tool-deny','agent-tool-deny',...authErrors];
const copy = v => structuredClone(v);
const fail = code => { throw Object.assign(new Error(code), {code}); };
function merge(a,b) {
  if (!b || typeof b !== 'object' || Array.isArray(b)) return copy(b);
  const out = {...a};
  for (const [k,v] of Object.entries(b)) {
    if (['__proto__','constructor','prototype'].includes(k)) fail('INVALID_REQUEST');
    if (v === null) delete out[k]; else out[k] = merge(out[k],v);
  }
  return out;
}
const fingerprint = p => JSON.stringify(p, function(k,v) {
  return v && typeof v === 'object' && !Array.isArray(v)
    ? Object.fromEntries(Object.keys(v).sort().map(key=>[key,v[key]])) : v;
});
function requiredScopes(policy){
 const result=new Set();
 const serviceScopes={calendar:'Calendars',mail:'Mail',contacts:'Contacts',todo:'Tasks'};
 for(const [service,prefix] of Object.entries(serviceScopes)){
   const ops=Object.values(policy?.services?.[service]?.agents??{}).flatMap(g=>g.operations);
   if(ops.length && (service!=='mail'||ops.some(op=>op!=='send')))
     result.add(prefix+(ops.some(op=>!['read','send'].includes(op))?'.ReadWrite':'.Read'));
   if(service==='mail'&&ops.includes('send'))result.add('Mail.Send');
 }
 const permissions=(policy?.services?.onedrive?.allowed_roots??[]).flatMap(r=>Object.values(r.agents??{}).map(g=>g.permissions));
 if(permissions.some(p=>p.write||p.delete))result.add('Files.ReadWrite');
 else if(permissions.some(p=>p.read))result.add('Files.Read');
 return [...result].sort();
}
export function createMock(scenario='connected') {
  if (!scenarios.includes(scenario)) fail('unknown_scenario');
  const id='microsoft-graph', scopes=['Files.Read','Calendars.Read'], root={label:'Projekt Atlas',path:'/Atlas',drive_id:'demo-drive',item_id:'folder:/Atlas',include_descendants:true,permissions:{read:true,write:false,delete:false},agents:{main:{permissions:{read:true}}}};
  const policy={version:2,rules:{default:'deny'},services:{onedrive:{allowed_roots:[root]},calendar:{agents:{main:{operations:['read'],resources:['demo-calendar']}}},mail:{agents:{}},contacts:{agents:{}},todo:{agents:{}}}};
  let config={agents:{entries:{main:{tools:{alsoAllow:['onedrive_search','onedrive_list','onedrive_read','onedrive_download','microsoft_graph_capabilities','outlook_calendar_read']}},reise:{}}},plugins:{entries:{[id]:{enabled:scenario!=='disabled',config:['accounts','missing-scopes'].includes(scenario)?{credentialVaultKey:'demo-placeholder',accounts:{work:policy,personal:copy(policy)}}:{credentialVaultKey:'demo-placeholder',policy}}}}};
  if(scenario==='global-tool-deny')config.tools={deny:['outlook_mail_read']};
  if(scenario==='agent-tool-deny')config.agents.entries.main.tools.deny=['outlook_mail_read'];
  if(scenario==='tool-reconcile') config.agents.entries.main.tools.alsoAllow=config.agents.entries.main.tools.alsoAllow.filter(x=>x!=='outlook_calendar_read');
  let revision=1, seq=0;
  // Match the renderer's 64-character hexadecimal policy ID contract.
  const policyIds = new Map();
  const policyHash = value => {
    if (!value) return null;
    const key = fingerprint(value);
    if (!policyIds.has(key)) policyIds.set(key,(policyIds.size+1).toString(16).padStart(64,'0'));
    return policyIds.get(key);
  };
  let appliedConfig = copy(config), appliedRevision = 1;
  const states=new Map();
  return async function request(method,p={}) {
    const key=p.accountId??'default';
    if (!states.has(key)) states.set(key,{credential:['missing','quarantined','unavailable'].includes(scenario)?scenario:(authErrors.includes(scenario)||['pending','device-status-interrupted'].includes(scenario))?'missing':'valid',intent:null,granted:scenario==='missing-scopes'?['Calendars.Read']:[...scopes]});
    const s=states.get(key), hash='mock-rev-'+revision, cfg=config.plugins.entries[id].config, current=cfg.accounts?.[key]??cfg.policy;
    const ok=value=>({ok:true,value:copy(value)});
    switch(method) {
      case 'config.get': {
        const parsed=copy(config);
        if(['include','include-ownership'].includes(scenario)) parsed.plugins.entries[id].config.policy={$include:'demo-policy.json'};
        return {hash,configRevisionHash:hash,appliedConfigHash:'mock-rev-'+appliedRevision,config:copy(config),parsed};
      }
      case 'config.patch':
        if(scenario==='conflict'||p.baseHash!==hash) fail('INVALID_REQUEST');
        if(scenario==='include-ownership') fail('CONFIG_INCLUDE_OWNERSHIP');
        if(scenario==='save-error') fail('UNAVAILABLE');
        config=merge(config,JSON.parse(p.raw)); revision++;
        if(scenario!=='restart-required'){appliedConfig=copy(config);appliedRevision=revision;}
        return {ok:true};
      case 'plugins.reload': return {ok:true,restartRequired:scenario==='restart-required'};
      case 'microsoft-graph.updateStatus': return {updateAvailable:scenario==='update',latestVersion:'2.0.0-demo'};
      case 'microsoft-graph.configuration.validate': return {valid:scenario!=='invalid-policy'&&p.policy?.version===2,requiredScopes:requiredScopes(p.policy),policyHash:policyHash(p.policy)};
      case 'microsoft-graph.configuration.applicationStatus': {
        const applied=appliedConfig.plugins.entries[id].config;
        return {activePolicyHash:policyHash(applied.accounts?.[key]??applied.policy),...(['tool-reconcile','include'].includes(scenario)?{toolReconciliation:'control-ui-cas-v1'}:{})};
      }
      case 'microsoft-graph.configuration.calendars':
        if(scenario==='calendar-error') fail('calendar_unavailable');
        return {defaultCalendarId:'demo-calendar',calendars:[{id:'demo-calendar',name:'Teamkalender'},{id:'demo-project',name:'Projekt Atlas'}]};
      case 'microsoft-graph.configuration.resolveFolder': {
        if(!p.path||scenario==='folder-error') fail('folder_not_found');
        const ids={root_drive_id:'demo-drive',root_item_id:'folder:'+p.path};
        const binding={path:p.shortcut?.relativePath??'Archiv',drive_id:'demo-archive',item_id:'demo-shortcut'};
        return p.shortcutTree?{...ids,bindings:scenario==='shortcut-tree-empty'?[]:[binding]}:p.shortcut?{...ids,binding,targetName:'Projektarchiv'}:{path:p.path,drive_id:ids.root_drive_id,item_id:ids.root_item_id};
      }
      case 'microsoft-graph.configuration.activation': {
        if(p.action==='status') return copy(s.intent);
        if(['prepare','reconcile'].includes(p.action)) s.intent={id:'intent-'+(++seq),targetHash:policyHash(p.target??current),expected:{},state:'prepared'};
        if(p.action==='prepare') return copy(s.intent);
        if(!s.intent||(p.id&&p.id!==s.intent.id)) fail('intent_not_found');
        if(['claim','reconcile'].includes(p.action)){
          if(p.action==='reconcile'&&p.baseHash!==hash) fail('INVALID_REQUEST');
          const patch={}, expected={};
          for(const [agent,entry] of Object.entries(config.agents.entries)){
            const needed=[];
            for(const [name,prefix] of Object.entries({calendar:'outlook_calendar',mail:'outlook_mail',contacts:'outlook_contacts',todo:'microsoft_todo'})){
              const ops=current?.services[name]?.agents?.[agent]?.operations??[];
              if(ops.includes('read'))needed.push(prefix+'_read');
              if(ops.some(o=>o!=='read'))needed.push(prefix+'_write');
            }
            const byRight={read:['onedrive_search','onedrive_list','onedrive_read','onedrive_download'],write:['onedrive_upload','onedrive_update','onedrive_metadata_update','onedrive_create_folder'],delete:['onedrive_delete']};
            for(const root of current?.services.onedrive.allowed_roots??[]){
              for(const [right,names] of Object.entries(byRight))
                if(root.permissions[right]&&root.agents?.[agent]?.permissions?.[right])needed.push(...names,'microsoft_graph_capabilities',...(right==='read'&&root.agents_instructions==='trusted'?['onedrive_agents_instructions']:[]));
            }
            const key=entry.tools?.allow?'allow':'alsoAllow', existing=entry.tools?.[key]??[];
            const value=[...new Set([...existing,...needed])];
            if(value.length>existing.length){expected[agent]={key,value};patch[agent]={tools:{[key]:value}};}
          }
          if(p.action==='reconcile'&&!Object.keys(patch).length){s.intent=null;return null;}
          s.intent.state='issued';s.intent.expected=copy(expected);return {record:copy(s.intent),patch,expected,baseHash:hash};
        }
        if(p.action==='cancel'){s.intent=null;return {ok:true};}
        if(p.action==='complete'){s.intent.state='complete';return copy(s.intent);}
        fail('invalid_action');
      }
      case 'microsoft-graph.credentials.status': return ok({policyVersion:2,credential:{result:s.credential,missingScopes:requiredScopes(current).filter(x=>!s.granted.includes(x)),oneDriveRead:s.credential==='valid'&&s.granted.some(x=>x.startsWith('Files.'))}});
      case 'microsoft-graph.credentials.device-start':
      case 'microsoft-graph.credentials.reauthorize-start':
        if(s.session) return {ok:false,error:'device_authorization_in_progress'};
        if(authErrors.includes(scenario)&&!['device_authorization_declined','device_authorization_expired','device_authorization_token_rejected'].includes(scenario)) return {ok:false,error:scenario};
        s.session='mock-device-'+(++seq);s.polls=0;s.requested=[...new Set([...s.granted,...requiredScopes(current),...(p.oneDriveSetup?['Files.Read']:[])])];
        return ok({sessionId:s.session,userCode:'DEMO-ONLY',verificationUri:'https://microsoft.com/devicelogin',expiresAt:new Date(Date.now()+600000).toISOString(),scopes:s.requested});
      case 'microsoft-graph.credentials.device-status':
      case 'microsoft-graph.credentials.device-cancel':
        if(!s.session||p.sessionId!==s.session) return {ok:false,error:'device_authorization_expired'};
        if(method.endsWith('cancel')){s.session=null;return ok({state:'failed',error:'device_authorization_cancelled'});}
        if(method.endsWith('status')&&scenario==='device-status-interrupted'&&!s.interrupted){s.interrupted=true;fail('UNAVAILABLE');}
        if(!s.polls++||scenario==='pending') return ok({state:'pending'});
        s.session=null;
        if(authErrors.includes(scenario)) return ok({state:'failed',error:scenario,microsoftErrorCodes:[scenario==='device_authorization_token_rejected'?7000218:70000]});
        s.credential='valid';s.granted=s.requested;return ok({state:'created',scopes:s.granted});
      default: fail('unknown_mock_method: '+method);
    }
  };
}
