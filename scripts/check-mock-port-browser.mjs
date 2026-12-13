// node test_browser.mjs (NODE_PATH may point to a local playwright-core installation)
import assert from 'node:assert/strict';
import {createServer} from 'node:http';
import {mkdir, readFile} from 'node:fs/promises';
import {createRequire} from 'node:module';
const {chromium}=createRequire(import.meta.url)(process.argv[2] || 'playwright-core');
const manifest=JSON.parse(await readFile(new URL('../openclaw.plugin.json',import.meta.url)));
const renderer=process.argv[4] ?? manifest.controlUi?.entry ?? manifest.controlUi?.module;
assert(renderer,'Build the plugin or supply the browser bundle path as argument 4');
const report=new URL('../reports/control-ui/',import.meta.url);
await mkdir(report,{recursive:true});
const files=new Map(Object.entries({'/':'text/html','/index.html':'text/html','/renderer.js':'text/javascript','/app.js':'text/javascript','/mock.js':'text/javascript','/shell.css':'text/css'}));
const server=createServer(async(req,res)=>{
  req.url=new URL(req.url,'http://localhost').pathname;
  if(!files.has(req.url)){res.writeHead(404).end();return;}
  try{const b=await readFile(req.url==='/renderer.js' ? renderer : new URL('./fixtures/control-ui/'+(req.url==='/'?'index.html':req.url.slice(1)),import.meta.url));res.writeHead(200,{'Content-Type':files.get(req.url)}).end(b);}catch{res.writeHead(500).end();}
});
await new Promise(r=>server.listen(0,'127.0.0.1',r));
const origin='http://127.0.0.1:'+server.address().port;
let browser;
try{
 browser=await chromium.launch({
   executablePath:process.argv[3] || undefined,
   env:{PATH:process.env.PATH, TMPDIR:process.env.TMPDIR, LANG:'C.UTF-8'},
 });
 const ctx=await browser.newContext({serviceWorkers:'block'}), violations=[], errors=[], loaded=new Set();
 await ctx.route('**/*',r=>{const u=new URL(r.request().url());if(u.origin!==origin||!files.has(u.pathname)||r.request().method()!=='GET'){violations.push(u.pathname);return r.abort();}return r.continue();});
 await ctx.routeWebSocket('**/*',r=>{violations.push('websocket');r.close();});
 const page=await ctx.newPage();page.setDefaultTimeout(5000);
 page.on('pageerror',e=>errors.push(e.message));
 page.on('response',r=>{if(r.status()===200)loaded.add(new URL(r.url()).pathname);});
 await page.addInitScript(()=>{window.cspErrors=[];document.addEventListener('securitypolicyviolation',e=>window.cspErrors.push(e.effectiveDirective));});
 await page.goto(origin);
 await page.getByText("Demo-Szenarien und Darstellung",{exact:true}).click();
 const mount=page.locator('#mount'),scenario=page.locator('#scenario');
 await mount.locator('button').first().waitFor();
 const options=await scenario.locator('option').evaluateAll(ns=>ns.map(n=>n.value));
 assert(options.includes('connected') && options.includes('Gateway getrennt') && options.includes('Keine Administratorrechte'));
 for(const value of options){await scenario.selectOption(value);assert((await mount.innerText()).trim(),value);}
 for (const [value,message] of [['Gateway getrennt',/Verbindung|Gateway/],['Keine Administratorrechte',/Administratorrechte/]]) {
   await scenario.selectOption(value);
   assert.match(await mount.innerText(),message);
   assert.equal(await page.locator('#log').textContent(),'');
 }
 for(const [fixture,expected] of [['device-status-interrupted',/Statusprüfung unterbrochen/],['device_authorization_token_rejected',/Microsoft erwartet ein Client Secret/]]){
   await scenario.selectOption(fixture);
   await mount.getByRole('button',{name:'Konten',exact:true}).click();
   await mount.getByPlaceholder('00000000-0000-0000-0000-000000000000').fill('11111111-2222-4333-8444-555555555555');
   await mount.getByPlaceholder('example.onmicrosoft.com').fill('example.onmicrosoft.com');
   await mount.getByRole('button',{name:'Anmeldung starten',exact:true}).click();
   await mount.getByText(expected).first().waitFor({timeout:20000});
 }
 // Exercise cancellation and confirmation of an unsaved cross-account switch.
 await scenario.selectOption('accounts');
 const account=mount.getByLabel('Microsoft-Konto',{exact:true});
 const access=()=>mount.getByRole('button',{name:'Agent-Zugriff',exact:true}).click();
 const mail=mount.getByRole('checkbox',{name:'E-Mail nutzen'});
 const selectAccount=async name=>{
   const option=account.locator('option').filter({hasText:new RegExp('^'+name+'$','i')});
   await option.waitFor({state:'attached'});
   await account.selectOption(await option.getAttribute('value'));
 };
 const accountName=()=>account.locator('option:checked').innerText();
 await selectAccount('work');
 await access();
 assert.match(await accountName(),/^work$/i);
 assert.equal(await mail.isChecked(),false);
 await mail.check();
 page.once('dialog',d=>d.dismiss());
 await selectAccount('personal');
 assert.match(await accountName(),/^work$/i);
 assert.equal(await mail.isChecked(),true,'cancel keeps work draft');
 page.once('dialog',d=>d.accept());
 await selectAccount('personal');
 await mount.getByRole('heading',{name:'Übersicht',exact:true}).waitFor();
 await access();
 assert.match(await accountName(),/^personal$/i);
 assert.equal(await mail.isChecked(),false,'work draft must not appear in personal');
 await selectAccount('work');
 await mount.getByRole('heading',{name:'Übersicht',exact:true}).waitFor();
 await access();
 assert.equal(await mail.isChecked(),false,'confirmed discard is not resurrected');
 assert.doesNotMatch(await page.locator('#log').textContent(),/config\.patch/,'discard must not persist');
 console.log('PASS work → personal → work: cancel retains draft, confirm discards, personal unchanged, no config.patch');
 await scenario.selectOption('tool-reconcile');
 await page.waitForFunction(()=>document.querySelector('#log').textContent.includes('config.patch'));
 await scenario.selectOption('include');
 await mount.getByRole('button',{name:'Agent-Zugriff',exact:true}).click();
 await mount.getByRole('checkbox',{name:'E-Mail nutzen'}).check();
 await mount.getByRole('button',{name:'Änderungen prüfen',exact:true}).click();
 await mount.getByRole('checkbox').check();
 await mount.getByRole('button',{name:'Speichern und anwenden'}).click();
 await page.waitForFunction(()=>document.querySelector('#log').textContent.split('config.patch').length>=3);
 await mount.getByText('Gespeichert und aktiv',{exact:true}).waitFor();
 await mount.getByRole('button',{name:'Agent-Zugriff',exact:true}).click();
 assert(await mount.getByRole('checkbox',{name:'E-Mail nutzen'}).isChecked());
 for(const [fixture,expected] of [['include-ownership',/Nicht gespeichert/],['save-error',/Speichern noch nicht bestätigt/],['conflict',/Nicht gespeichert|inzwischen anderswo geändert/]]){
  await scenario.selectOption(fixture);
  await mount.getByRole('button',{name:'Agent-Zugriff',exact:true}).click();
  await mount.getByRole('checkbox',{name:'E-Mail nutzen'}).check();
  await mount.getByRole('button',{name:'Änderungen prüfen',exact:true}).click();
  await mount.getByRole('checkbox').check();
  await mount.getByRole('button',{name:'Speichern und anwenden'}).click();
  await mount.getByText(expected).first().waitFor();
 }
 await scenario.selectOption('missing-scopes');
 await mount.getByRole('button',{name:'OneDrive-Ordner',exact:true}).click();
 await mount.getByRole('button',{name:'OneDrive verbinden',exact:true}).waitFor();
 await scenario.selectOption('shortcut-tree-empty');
 await mount.getByRole('button',{name:'OneDrive-Ordner',exact:true}).click();
 await mount.getByRole('button',{name:'Verlinkte Unterordner gemeinsam prüfen'}).first().click();
 await mount.getByText(/Keine Ordnerverknüpfungen gefunden./).waitFor();
 await mount.getByRole('button',{name:'Geprüfte Liste für diese Freigabe übernehmen'}).click();
 for(const width of [1040,760,650,440,320]){
   await page.setViewportSize({width,height:900});
   assert(await page.evaluate(()=>document.documentElement.scrollWidth<=innerWidth),'overflow '+width);
 }
 const help=mount.getByRole('button',{name:'Informationen zu AGENTS.md-Arbeitsanweisungen'}).first();
 await help.focus();await page.keyboard.press('Enter');
 assert.equal(await help.getAttribute('aria-expanded'),'true');
 await mount.getByText(/Voraussetzung: Im freigegebenen Hauptordner/).first().waitFor();
 await page.keyboard.press('Escape');
 assert.equal(await help.getAttribute('aria-expanded'),'false');
 await page.locator('#theme').click();
 assert.equal(await page.locator('html').getAttribute('data-theme'),'dark');
 await page.setViewportSize({width:1280,height:900});
 await scenario.selectOption('connected');
 const nav=name=>mount.getByText(name,{exact:true}).first().click();
 for(const name of ['Konten','Agent-Zugriff','Freigaberegeln','OneDrive-Ordner']){await nav(name);assert.match(await mount.innerText(),{'Konten':/Anzeigename/,'Agent-Zugriff':/Agent wechseln/,'Freigaberegeln':/Kritisch · Löschen: vorher einzeln fragen/,'OneDrive-Ordner':/Ordnerpfad/}[name]);}
 for(const theme of ['light','dark']){
  if(await page.locator('html').getAttribute('data-theme')!==theme)await page.locator('#theme').click();
  for(const width of [1280,650,390,320]){
   await page.setViewportSize({width,height:900});
   for(const name of ['Übersicht','Konten','Agent-Zugriff','OneDrive-Ordner','Freigaberegeln']){
    await nav(name);
    if(name==='Freigaberegeln'){
     const cards=mount.locator('.mg-approval-rules');
     assert.equal(await cards.count(),5);
     const groups=await cards.evaluateAll(nodes=>nodes.map(card=>{
      const content=card.querySelector('.mg-hint').getBoundingClientRect();
      return [...card.querySelectorAll('label.mg-check')].map(label=>{
       const input=label.querySelector('input[type=checkbox]'),span=label.querySelector('span');
       const row=label.getBoundingClientRect(),box=input.getBoundingClientRect(),copy=span.getBoundingClientRect();
       return {top:row.top,bottom:row.bottom,height:row.height,gap:copy.left-box.right,
        aligned:Math.abs(box.left-content.left)<1&&Math.abs(row.right-content.right)<1,
        fits:span.scrollWidth<=span.clientWidth+1&&copy.bottom<=row.bottom&&copy.right<=row.right+1,
        wrapped:copy.height>parseFloat(getComputedStyle(span).lineHeight)+1,accent:getComputedStyle(input).accentColor};
      });
     }));
     for(const rows of groups){
      assert.equal(rows.length,2);
      assert(rows[1].top>=rows[0].bottom,'approval labels overlap');
      for(const row of rows){
       assert(row.height>=44&&row.gap>=10&&row.gap<=12&&row.aligned&&row.fits,JSON.stringify(row));
       assert.equal(row.accent,theme==='light'?'rgb(164, 57, 42)':'rgb(255, 158, 142)');
      }
     }
     if(width===320)assert(groups.flat().some(row=>row.wrapped),'expected mobile approval text to wrap');
     if([1280,320].includes(width))await cards.nth(1).screenshot({path:new URL('approval-calendar-'+theme+'-'+width+'.png',report).pathname});
    }
    if(name==='Agent-Zugriff'){
     const accent=await mount.locator('.mg-calendar-list input:checked').first().evaluate(el=>getComputedStyle(el).accentColor);
     assert.equal(accent,theme==='light'?'rgb(164, 57, 42)':'rgb(255, 158, 142)');
     const rights=await mount.locator('.mg-agent-folder-permissions input').evaluateAll(nodes=>nodes.map(el=>getComputedStyle(el).accentColor));
     assert.deepEqual(rights,[accent,accent,accent]);
     console.log('Calendar / OneDrive accent',theme,width,accent);
    }
    const defects=await mount.evaluate(root=>{
     const buttons=[...root.querySelectorAll('button,select')].filter(e=>e.getClientRects().length);
     const bad=[];
     for(let i=0;i<buttons.length;i++){
      const e=buttons[i],r=e.getBoundingClientRect();
      if(r.left< -1||r.right>innerWidth+1||e.scrollWidth>e.clientWidth+2&&e.tagName==='BUTTON')bad.push(e.textContent.trim());
      for(const f of buttons.slice(i+1)){
       const q=f.getBoundingClientRect();
       if(Math.min(r.right,q.right)-Math.max(r.left,q.left)>2&&Math.min(r.bottom,q.bottom)-Math.max(r.top,q.top)>2)bad.push(e.textContent.trim()+' × '+f.textContent.trim());
      }
     }
     return bad;
    });
    assert.deepEqual(defects,[],theme+' '+width+' '+name);
    if([1280,320].includes(width))await mount.screenshot({path:new URL('de-'+theme+'-'+width+'-'+name+'.png',report).pathname});
   }
  }
 }
 await page.setViewportSize({width:1280,height:900});
 await nav('OneDrive-Ordner');
 await mount.getByRole('heading',{name:'Freigegebene Ordner'}).waitFor();
 await mount.getByRole('textbox').first().fill('/Wanderordner');await nav('Pfad prüfen');
 await nav('Ordner übernehmen');assert.match(await mount.innerText(),/Noch kein Agent berechtigt/);await mount.getByText(/Der Ordner ist im Entwurf/).waitFor();const boxes=mount.getByRole('checkbox');assert.equal(await boxes.count(),2);const trust=boxes.nth(1);await trust.check();assert(await trust.isChecked());await nav('Änderungen prüfen');assert.match(await mount.innerText(),/2 OneDrive-Ordner/);assert.match(await mount.innerText(),/\/Wanderordner/);const save=mount.getByRole('button',{name:'Speichern und anwenden'});assert.equal(await mount.getByRole('checkbox').count(),1);await mount.getByRole('checkbox').check();await save.click();await page.waitForFunction(()=>document.querySelector('#log').textContent.includes('config.patch'),undefined,{timeout:5000});
 await mount.getByText('Gespeichert und aktiv',{exact:true}).waitFor(); await nav('OneDrive-Ordner'); assert(await mount.getByRole('checkbox').nth(1).isChecked());
 await page.locator('#restart').click();
 await mount.locator('button').first().waitFor();
 await nav('OneDrive-Ordner');await mount.getByText(/\/Atlas/).first().waitFor();assert.doesNotMatch(await mount.innerText(),/Wanderordner/);assert(loaded.has('/renderer.js'));assert.deepEqual(errors,[]);assert.deepEqual(violations,[]);assert.deepEqual(await page.evaluate(()=>window.cspErrors),[]);
 await page.locator('#locale').selectOption('en');
 await mount.getByRole('heading',{name:'Overview',exact:true}).waitFor();
 const summary=await mount.locator('.mg-service-summary dd').allTextContents();
 assert(summary.includes('Not shared'),'expected localized zero-grant status');
 assert(summary.some(s=>/agents with access/.test(s)),'expected localized nonzero grant status');
 assert(summary.every(s=>!/Nicht freigegeben|Agenten mit Freigabe/.test(s)));
 await page.locator('#theme').click();
 for(const [name,copy] of [['Overview','See the connection and granted services at a glance.'],['Accounts','Connect and manage Microsoft accounts.'],['Agent access','Choose which services and folders the selected agent may use.'],['OneDrive folders','Share folders and manage access per agent.'],['Approval rules','Choose when OpenClaw must ask before acting.']]){
   await mount.getByRole('navigation').getByRole('button',{name,exact:true}).click();
   await mount.getByRole('heading',{name,exact:true}).waitFor();
   await mount.getByText(copy,{exact:true}).waitFor();
   await mount.getByLabel('Microsoft account',{exact:true}).waitFor();
   await mount.screenshot({path:new URL('en-'+name+'.png',report).pathname});
 }
 await mount.getByRole('button',{name:'OneDrive folders',exact:true}).click();
 await mount.getByRole('heading',{name:'Working instructions',exact:true}).first().waitFor();
 await mount.getByRole('button',{name:'Add the entire OneDrive…',exact:true}).click();
 await mount.getByRole('button',{name:'Add OneDrive root'}).waitFor();
 assert.doesNotMatch(await page.locator('#log').textContent(),/config\.patch/,'preview must not save');
 assert.deepEqual(errors,[]);assert.deepEqual(violations,[]);assert.deepEqual(await page.evaluate(()=>window.cspErrors),[]);
 console.log('PASS DE/EN layout, account and service navigation, offline/admin gates, device errors, tool reconciliation, include save, failures/conflict, folder preview and scope, shortcut scan, AGENTS.md help/trust, reset and browser isolation');
}finally{await browser?.close();await new Promise(r=>server.close(r));}
