import plugin from './renderer.js';
import * as fixtures from './mock.js';
const $=id=>document.getElementById(id);
const select=$('scenario'), mount=$('mount'), log=$('log'), notice=$('notice');
const offline='Gateway getrennt', denied='Keine Administratorrechte', noCopy='Zwischenablage gesperrt';
// Keep the renderer’s convenience state away from the browser profile.
const memory=new Map();
Object.defineProperty(window,'localStorage',{value:{getItem:key=>memory.get(key)??null,setItem:(key,v)=>memory.set(key,String(v))}});
Object.defineProperty(navigator,'clipboard',{value:{async writeText(){if(select.value===noCopy)throw Error('Demo');notice.textContent='Kopieren simuliert – Systemzwischenablage unverändert.';}}});
function blockLink(e){const a=e.target.closest?.('a');if(!a)return;e.preventDefault();e.stopImmediatePropagation();notice.textContent='Externer Link simuliert – keine Microsoft-Seite geöffnet.';}
for(const event of ['click','auxclick','contextmenu','dragstart'])document.addEventListener(event,blockLink,true);
const labels={connected:'Standard: Verbunden',accounts:'Konten wechseln','missing-scopes':'OneDrive-Leserecht fehlt','device-status-interrupted':'Anmeldestatus unterbrochen','shortcut-tree-empty':'Keine Ordnerverknüpfungen',conflict:'Speicherkonflikt','save-error':'Speichern nicht bestätigt','restart-required':'Neustart erforderlich','folder-error':'Ordner nicht gefunden','calendar-error':'Kalender nicht verfügbar',pending:'Anmeldung ausstehend'};
for(const s of [...fixtures.scenarios,offline,denied,noCopy])select.add(new Option(labels[s]??s.replace(/^device_authorization_/,'Anmeldung: ').replaceAll('_',' '),s));
let stop=()=>{};
function start(){
 stop();memory.clear();log.textContent='';notice.textContent='';
 const scenario=select.value;
 const request=fixtures.createMock(fixtures.scenarios.includes(scenario)?scenario:fixtures.scenarios[0]);
 const controller=new AbortController();let page;
 const host={locale:$('locale').value,agents:{rows:fixtures.agentRows},connection:{connected:scenario!==offline,canAdmin:scenario!==denied},subscribe:()=>()=>{},
 async request(method,params){if(controller.signal.aborted)throw Error('Demo beendet');log.textContent=(method+'\n'+log.textContent).slice(0,4000);return await request(method,params);},
 ui:{registerPage(def){page=def;return ()=>{};},registerNavigation(){return ()=>{};}}};
 const deactivate=plugin.activate(host);const view=page.mount(mount,{host,signal:controller.signal});
 stop=()=>{controller.abort();view.dispose();deactivate();};
}
select.onchange=start;$('locale').onchange=()=>{document.documentElement.lang=$('locale').value;start();};$('restart').onclick=start;start();

const theme=$('theme');
function setDark(dark){document.documentElement.dataset.theme=dark?'dark':'light';theme.setAttribute('aria-pressed',String(dark));}
setDark(matchMedia('(prefers-color-scheme: dark)').matches);
theme.onclick=()=>setDark(document.documentElement.dataset.theme!=='dark');
