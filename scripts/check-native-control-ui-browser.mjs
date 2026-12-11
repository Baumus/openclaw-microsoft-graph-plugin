import { mkdtempSync, mkdirSync, writeFileSync, readFileSync, createWriteStream, symlinkSync } from 'node:fs';
import { spawn, execFileSync } from 'node:child_process';
import { createServer } from 'node:net';
import { resolve, join } from 'node:path';
import { randomBytes, createHash } from 'node:crypto';
import assert from 'node:assert/strict';
import { chromium } from '../reports/playwright-core/index.mjs';
const runtime = process.argv[2] ?? '/home/linuxbrew/.linuxbrew/lib/node_modules/openclaw';
const chrome = process.argv[3] ?? '/home/clawdbot/.cache/ms-playwright/chromium_headless_shell-1254/chrome-headless-shell-linux64/chrome-headless-shell';
const out = mkdtempSync(resolve('reports/real-gateway-'));
console.log('artifacts', out);
const root = mkdtempSync('/tmp/oc-graph-');
const state = join(root,'state'), config = join(root,'openclaw.json'), pkg = join(root,'package');
mkdirSync(pkg); mkdirSync(join(root,'node_modules')); mkdirSync(join(root,'tmp'));
const token = randomBytes(32).toString('hex');
const env = {PATH:process.env.PATH,HOME:root,TMPDIR:join(root,'tmp'),OPENCLAW_STATE_DIR:state,OPENCLAW_CONFIG_PATH:config,OPENCLAW_DISABLE_BONJOUR:'1', CI:'1', HTTP_PROXY:'http://127.0.0.1:1',HTTPS_PROXY:'http://127.0.0.1:1',NO_PROXY:'localhost,127.0.0.1,::1',NODE_USE_ENV_PROXY:'1'};
const cmd = (name,args) => execFileSync(name,args,{env,timeout:30000,encoding:'utf8'}).trim();
const cli = join(runtime,'dist/index.js');
console.log(cmd(process.execPath,[cli,'--version']));
const net = createServer().listen(0,'127.0.0.1'); await new Promise(r=>net.once('listening',r)); const {port}=net.address(); await new Promise(r=>net.close(r));
const origin = 'http://127.0.0.1:'+port;
const pack = JSON.parse(cmd('npm',['pack','--ignore-scripts','--json','--pack-destination',out]))[0];
console.log('pack',pack.filename,pack.integrity);
cmd('tar',['-xzf',join(out,pack.filename),'-C',root]);
const manifest = JSON.parse(readFileSync(join(pkg,'openclaw.plugin.json')));
for(const dep of ['@openclaw/fs-safe','json5','typebox']) {
  if(dep.includes('/')) mkdirSync(join(root,'node_modules',dep.split('/')[0]),{recursive:true});
  symlinkSync(resolve('node_modules',dep),join(root,'node_modules',dep));
}
symlinkSync(runtime,join(root,'node_modules/openclaw'));
writeFileSync(config,JSON.stringify({gateway:{mode:'local',port,bind:'loopback',auth:{mode:'token',token},controlUi:{enabled:true}},discovery:{mdns:{mode:'off'}},cron:{enabled:false},plugins:{allow:['microsoft-graph'],load:{paths:[pkg]},entries:{'microsoft-graph':{enabled:true}}}},null,2),{mode:0o600});
const log = createWriteStream(join(out,'gateway.log'));
console.log('launch',process.execPath,cli,'gateway run --bind loopback --port',port);
const gw = spawn(process.execPath,[cli,'gateway','run','--bind','loopback','--port',String(port)],{env,stdio:['ignore','pipe','pipe']});
gw.stdout.pipe(log,{end:false}); gw.stderr.pipe(log,{end:false});
let browser;
try {
  let ready=false;
  for(let i=0;i<120 && gw.exitCode===null;i++){try{ready=readFileSync(join(out,'gateway.log'),'utf8').includes('http server listening (')&&(await fetch(origin)).ok;if(ready)break;}catch{} await new Promise(r=>setTimeout(r,500));}
  assert(ready,'Gateway UI not ready; see gateway.log');
  const rpc=(method,params)=>cmd(process.execPath,[cli,'gateway','call',method,'--expect-url','ws://127.0.0.1:'+port,'--timeout','25000','--json','--params',JSON.stringify(params)]);
  try {
    const reload=rpc('plugins.reload',{plugins:[{pluginId:'microsoft-graph'}],waitForDrain:true});
    writeFileSync(join(out,'reload.json'),reload+'\n');
    console.log('reload RPC',reload);
    const receipt=JSON.parse(reload);
    assert.equal(receipt.ok,true);
    assert.equal(receipt.restartRequired,false);
    assert.equal(receipt.runtime.selectedEntries['microsoft-graph'],join(pkg,'dist/index.js'));
  } catch(e) { throw new Error('Isolated reload check failed: '+String(e.stderr??e.message).replaceAll(token,'[synthetic token]')); }
  browser=await chromium.launch({executablePath:chrome,args:['--disable-background-networking']});
  const ctx=await browser.newContext({locale:'en-US',viewport:{width:1280,height:850}});
  await ctx.route('**/*',r=>new URL(r.request().url()).origin===origin?r.continue():r.abort());
  await ctx.routeWebSocket('**/*',w=>new URL(w.url()).host===new URL(origin).host?w.connectToServer():w.close());
  const page=await ctx.newPage();
  const events=[];
  page.on('console',m=>{if(m.type()==='error')events.push(['console',m.text()]);});
  page.on('pageerror',e=>events.push(['pageerror',e.message]));
  let bundleResponse;
  page.on('response',r=>{const path=new URL(r.url()).pathname;events.push(['http',r.status(),path]);if(path.startsWith('/__openclaw__/plugins/control-ui/microsoft-graph/'))bundleResponse=r;});
  page.on('websocket',ws=>{for(const kind of ['framesent','framereceived'])ws.on(kind,({payload})=>{try {const {id,method,type,ok,error,event}=JSON.parse(payload); events.push([kind,{id,method,type,ok,code:error?.code,event}]);} catch{}});});
  try {
    const pluginPath='/plugin?plugin=microsoft-graph&id=configure';
    await page.goto(origin+pluginPath+'#token='+token);
    await page.locator('.mg-ui').waitFor({timeout:18000});
    await page.screenshot({path:join(out,'native-mounted.png')});
    console.log('mounted',await page.locator('.mg-ui').innerText());
    console.log('initial', (await page.locator('body').innerText()).slice(0,2500));
    console.log('graph DOM roots',await page.locator('[class^=mg-]').count());
    await page.screenshot({path:join(out,'native-initial.png')});
    const route = events.find(x=>x[0]==='http' && x[2].startsWith('/__openclaw__/plugins/control-ui/'));
    assert(route,'Expected authenticated Graph asset request');
    if(route){
      const response=await fetch(origin+route[2]);
      const digest=x=>createHash('sha256').update(x).digest('hex');
      assert.equal(response.status,401,'expected unauthenticated route to be rejected');
      const body=await bundleResponse.body(), served=digest(body), packed=digest(readFileSync(join(pkg,manifest.controlUi.entry)));
      console.log('package route',route,'unauthenticated',response.status,'served SHA256',served,'packed SHA256',packed);
      writeFileSync(join(out,'asset-routing.json'),JSON.stringify({route,unauthenticated:response.status,served,packed},null,2));
      if(!await page.locator('[class^=mg-]').count())throw new Error('Registered plugin page did not mount');
      assert.equal(served,packed);
      const nativePath=pluginPath;
      const locales={};
      for(const [setting,browserLocale] of [['de','de-DE'],['en','en-US'],['xx-test','xx-Test']]) {
        const c = await browser.newContext({locale:browserLocale,viewport:{width:1280,height:850}});
        await c.route('**/*',r=>new URL(r.request().url()).origin===origin?r.continue():r.abort());
        await c.routeWebSocket('**/*',w=>new URL(w.url()).host===new URL(origin).host?w.connectToServer():w.close());
        await c.addInitScript(s=>localStorage.setItem('openclaw.i18n.locale',s),setting);
        const localized=await c.newPage();
        await localized.goto(origin+nativePath+'#token='+token);
        await localized.locator('.mg-page-title').waitFor({timeout:15000});
        await localized.getByText(setting==='de'?'Nicht freigegeben':'Not shared',{exact:true}).first().waitFor({timeout:10000});
        const rendered = await localized.locator('[class^=mg-]').first().innerText();
        const lang=await localized.locator('html').getAttribute('lang');
        assert.equal(lang,setting==='de'?'de':'en');
        const title=await localized.locator('.mg-page-title').innerText({timeout:12000});
        console.log('locale',setting,lang,title,rendered.slice(0,200));
        locales[setting]=title;
        await localized.screenshot({path:join(out,'native-'+setting+'.png')});
        await c.close();
      }
      assert.equal(locales['xx-test'],locales.en);
      assert.notEqual(locales.de,locales.en);
      writeFileSync(join(out,'locale.json'),JSON.stringify(locales,null,2));
      const switches=[];
      for(const [language,code,title] of [['Deutsch','de','Übersicht'],['English','en','Overview']]) {
        await page.goto(origin+'/settings/appearance');
        const control=page.getByRole('button',{name:/^(Language|Sprache)(\b|:)/i}).or(page.getByRole('combobox',{name:/Language|Sprache/i})).first();
        try {
          await control.click({timeout:12000});
          const option=page.getByText(code==='de'?/Deutsch.*German/:/^(English|Englisch)$/).last();
          await option.click({timeout:10000});
        } catch(e) {
          console.log('appearance',await page.locator('body').innerText());
          console.log('controls',await page.locator('button,[role=combobox]').evaluateAll(xs=>xs.map(x=>[x.getAttribute('aria-label'),x.innerText])));
          await page.screenshot({path:join(out,'appearance-failed.png')});
          throw e;
        }
        await page.waitForFunction(c=>document.documentElement.lang===c,code);
        await page.goto(origin+nativePath);
        const heading=page.getByRole('heading',{name:title,exact:true});
        await heading.waitFor({timeout:20000});
        assert.equal(await page.locator('html').getAttribute('lang'),code);
        await page.getByText(code==='de'?'Nicht freigegeben':'Not shared',{exact:true}).first().waitFor({timeout:10000});
        switches.push({language,code,title:await heading.innerText()});
        await page.screenshot({path:join(out,'native-menu-'+code+'.png')});
      }
      writeFileSync(join(out,'locale-menu.json'),JSON.stringify(switches,null,2));
      console.log('PASS native Appearance language control',switches);

    }
  } finally {writeFileSync(join(out,'browser-events.json'),JSON.stringify(events,null,2).replaceAll(token,'[synthetic token]'));}
} finally {
  await browser?.close();
  if(gw.exitCode===null){gw.kill();await new Promise(r=>gw.once('exit',r));}
  log.end();
}
