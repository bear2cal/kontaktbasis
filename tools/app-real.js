/* ---------- Echte App: Anbindung an Speicherschicht, Online-Dienste, Updates ---------- */
const KBS=window.KB_STORE;const REAL=!!(KBS&&KBS.mode==='graph');
if(KBS)KBS.install({ACT,CHG,toast,render,modal,closeModal,replace:x=>{S=x;migrate();syncLegacy();render()}});
// Hinweis unten in der Seitenleiste
function kbNote(){const el=document.getElementById('kbNote');if(!el)return;
  el.innerHTML=REAL?`Mappe: <b>${esc(KBS.file.name||'Kontaktbasis.xlsx')}</b><br><span id="kbStoreStatus">${esc(KBS.status)}</span>`
   :`Demo mit erfundenen Beispieldaten. Änderungen bleiben nur in diesem Browser. <button class="btn ghost sm" data-act="demoEmpty" style="padding:2px 0">Beispieldaten entfernen</button> · <button class="btn ghost sm" data-act="reset" style="padding:2px 0">wiederherstellen</button> · <button class="btn ghost sm" data-act="demoEnd" style="padding:2px 0">Demo beenden</button>${KBS&&KBS.error?`<br><span style="color:var(--bad)">${esc(KBS.error)}</span>`:''}`}
// Startseite: Anmeldung statt Beispieldaten. Die Demo gibt es nur auf Wunsch.
const DEMO_KEY='kb-demo';
try{if(/[?&]demo=1\b/.test(location.search))localStorage.setItem(DEMO_KEY,'1')}catch(e){}
const demoOn=()=>{try{return localStorage.getItem(DEMO_KEY)==='1'}catch(e){return false}};
function kbWelcome(){let el=document.getElementById('kbWelcome');
  if(REAL||demoOn()){if(el)el.remove();return}
  if(!el){el=document.createElement('div');el.id='kbWelcome';el.className='kb-welcome';el.setAttribute('role','dialog');el.setAttribute('aria-label','Anmelden');document.body.appendChild(el)}
  const html=`<div class="kb-welcome-box"><div class="kb-logo"><img src="icons/icon-192.png" alt=""><div><h1>Kontaktbasis</h1><div class="s muted">Eure Kontakte aus der Excel-Mappe in OneDrive</div></div></div>
   ${KBS?KBS.panelHtml(esc):''}
   <div class="s muted">Die App speichert keine Kontaktdaten auf einem fremden Server. Sie liest und schreibt nur eure Mappe.</div>
   <div><button class="btn ghost sm" data-act="demoStart">Demo mit erfundenen Beispieldaten ansehen</button></div></div>`;
  if(el.dataset.html!==html){el.innerHTML=html;el.dataset.html=html}}
ACT.demoStart=()=>{try{localStorage.setItem(DEMO_KEY,'1')}catch(e){}kbWelcome();render()};
ACT.demoEnd=()=>{try{localStorage.removeItem(DEMO_KEY)}catch(e){}kbWelcome()};
{const _rs=renderShell;renderShell=function(){_rs.apply(this,arguments);kbNote();kbWelcome()}}
ACT.demoEmpty=()=>modal('Beispieldaten entfernen',`<div class="s">Entfernt alle erfundenen Beispieldaten aus diesem Browser, und die App startet leer. Mit „wiederherstellen“ kommen sie jederzeit zurück.</div><div class="s muted" style="margin-top:8px">Für den Testbetrieb ist das nicht nötig: Sobald du dich anmeldest und die leere Testmappe verbindest (Einstellungen › Konten), arbeitet die App nur mit der Mappe, und die Beispieldaten erscheinen dort nicht.</div>`,'<button class="btn" data-act="close">Abbrechen</button><button class="btn primary" data-act="demoEmptyDo">Entfernen</button>');
ACT.demoEmptyDo=()=>{if(REAL)return;S=Object.assign({users:S.users},window.KB_STORE_TEST.emptyDefaults({}));migrate();migrate2();migrate3();migrate4();migrate5();migrate6();migrate7();migrate10();migrate11();U.au=null;U.sel=null;U.aSel=null;syncLegacy();save();closeModal();render();toast('Beispieldaten entfernt')};
if(REAL){
  const _reset=ACT.reset;ACT.reset=()=>toast('Mit verbundener Mappe nicht möglich');
  // Sicherungen: Kopie der Mappe in OneDrive
  bakMake=function(auto){KBS.backup((S.backupPlan||{}).behalten||10).then(n=>{S.backupPlan.last=T;S.sync.backupLast=T;log((auto?'Automatische ':'')+'Sicherung angelegt: '+n);save();render();toast('Sicherung angelegt: '+n)},e=>toast('Sicherung fehlgeschlagen: '+e.message))};
  ACT.bakNow=()=>{toast('Sicherung wird angelegt …');bakMake(false)};
  ACT.bakList=()=>modal('Sicherung wiederherstellen',`<div class="howto"><div><span class="step-n">1</span><span>In OneDrive den Ordner <b>Kontaktbasis Sicherungen</b> neben eurer Mappe öffnen.</span></div><div><span class="step-n">2</span><span>Die gewünschte Kopie herunterladen oder öffnen und prüfen.</span></div><div><span class="step-n">3</span><span>Zum Zurücksetzen: in OneDrive bei der Mappe <b>Versionsverlauf</b> wählen und eine ältere Version wiederherstellen, oder die Kopie umbenennen und hier unter Konten neu verbinden.</span></div></div>`,'<button class="btn primary" data-act="close">Verstanden</button>');
  bakGet=()=>[];
}
// Nutzer umbenennen (Personen-Tab der Einstellungen)
function usersPanel(){return `<div class="panel"><div class="panel-h"><h3>Namen in der App</h3></div><div class="s muted">Erscheinen bei „Ich bearbeite als“ und in „bearbeitet von“. Die dritte Person sieht die Kinder-Ansicht.</div><div class="form">${USERS.map((u,i)=>`<label for="usr-${i}">${i<2?'Elternteil '+(i+1):'Kind'}</label><input type="text" id="usr-${i}" value="${esc(u)}">`).join('')}</div><div class="toolbar end"><button class="btn primary" data-act="usersSave">Speichern</button></div></div>`}
ACT.usersSave=()=>{const n=[0,1,2].map(i=>($('#usr-'+i).value||'').trim());if(n.some(x=>!x)||new Set(n).size<3){toast('Bitte drei verschiedene Namen');return}const old=USERS.slice();S.users=n;USERS.splice(0,3,...n);if(old.includes(U.user))U.user=n[old.indexOf(U.user)];try{localStorage.setItem(KEY+'-user',U.user)}catch(e){}log('Namen in der App: '+n.join(', '));save();renderShell();render();toast('Gespeichert')};
// Firmendaten aus Wikidata (öffentlich, ohne Anmeldung)
const WD={};const WD_API='https://www.wikidata.org/w/api.php?format=json&origin=*&';
const RF_MAP=[[/aktiengesellschaft/i,'AG'],[/europäische gesellschaft|societas europaea/i,'SE'],[/gesellschaft mit beschränkter haftung/i,'GmbH'],[/kommanditgesellschaft/i,'KG'],[/eingetragener verein/i,'e. V.'],[/genossenschaft/i,'eG']];
async function wdLookup(name){const k=firmKey(name);if(k in WD)return WD[k];
  const s=await fetch(WD_API+'action=wbsearchentities&language=de&uselang=de&type=item&limit=5&search='+encodeURIComponent(name)).then(r=>r.json());
  const hit=(s.search||[]).find(x=>/unternehmen|hersteller|konzern|firma|gesellschaft|company|bank|versicherung|verein|verband|gmbh|ag\b/i.test(x.description||''))||null;
  if(!hit){WD[k]=null;return null}
  const e=(await fetch(WD_API+'action=wbgetentities&props=labels|claims|descriptions&languages=de|en&ids='+hit.id).then(r=>r.json())).entities[hit.id];
  const c=p=>(e.claims[p]||[]).map(x=>x.mainsnak&&x.mainsnak.datavalue&&x.mainsnak.datavalue.value).filter(Boolean);
  const ids=[...c('P159'),...c('P452'),...c('P1454')].map(v=>v.id).filter(Boolean);
  let lab={};if(ids.length){const r=await fetch(WD_API+'action=wbgetentities&props=labels&languages=de|en&ids='+ids.slice(0,40).join('|')).then(r=>r.json());Object.values(r.entities||{}).forEach(x=>{lab[x.id]=((x.labels||{}).de||(x.labels||{}).en||{}).value||''})}
  const off=c('P1448').find(v=>v.language==='de')||c('P1448')[0];const rfL=c('P1454').map(v=>lab[v.id]).filter(Boolean)[0]||'';
  const rf=(RF_MAP.find(([re])=>re.test(rfL))||[])[1]||((off&&off.text||'').match(/\b(AG|SE|GmbH|KG|e\. ?V\.|eG)$/)||[''])[0];
  const str=c('P6375').find(v=>v.language==='de')||c('P6375')[0];const plz=c('P281')[0];const hq=c('P159').map(v=>lab[v.id]).filter(Boolean)[0]||'';
  const d={name:off?off.text:'',rechtsform:rf,branche:c('P452').map(v=>lab[v.id]).filter(Boolean)[0]||'',adresse:str&&plz?str.text+', '+plz+' '+hq:'',telefon:c('P1329')[0]?fmtTel(c('P1329')[0]):'',web:c('P856')[0]||'',register:'',quelleId:hit.id};
  WD[k]=d;return d}
firmLookup=o=>WD[firmKey(o.name)]||null;
{const _fc=firmCheck;firmCheck=function(o,quiet){const k=firmKey(o.name);if(k in WD){const v=_fc(o,quiet);if(v){v.text='Öffentliche Angaben zu „'+o.name+'“ aus Wikidata (www.wikidata.org/wiki/'+((WD[k]||{}).quelleId||'')+'). Bitte jede Angabe prüfen.';save()}return v}
  if(!quiet)toast('Suche öffentliche Firmendaten …');wdLookup(o.name).then(d=>{const v=firmCheck(o,quiet);if(v){renderShell();render();if(quiet)toast('Firmendaten gefunden: bitte im Eingang prüfen')}else if(!d&&!quiet)toast('Keine öffentlichen Firmendaten gefunden')},()=>{if(!quiet)toast('Online-Abfrage nicht möglich')});return null}}
ACT.firmCheck=d=>{const v=firmCheck(O(d.id));if(v)render()};
// Postleitzahlen aus OpenPLZ (Deutschland), ergänzt die eingebaute Tabelle
async function plzFetch(list){const need=[...new Set(list)].filter(p=>/^\d{5}$/.test(p)&&!PLZ_ORT[p]).slice(0,60);
  for(const p of need){try{const r=await fetch('https://openplzapi.org/de/Localities?postalCode='+p).then(r=>r.ok?r.json():[]);if(r&&r[0]&&r[0].name)PLZ_ORT[p]=r[0].name}catch(e){}}return need.length}
{const _ac=ACT.adrCheck;ACT.adrCheck=()=>{const pl=S.kw.filter(k=>k.art==='Adresse'&&k.status==='aktiv').map(k=>(k.wert.match(/,\s*(\d{5})\s/)||[])[1]).filter(Boolean);toast('Prüfe Postleitzahlen …');plzFetch(pl).then(()=>_ac())}}
// Update: neue Version erkennen
const KB_BUILD=window.KB_BUILD||'';
async function updFetch(){try{const r=await fetch('version.json?ts='+Date.now(),{cache:'no-store'});if(!r.ok)return null;return (await r.json()).build}catch(e){return null}}
async function updApply(){try{await Promise.all(['./','index.html','store.js','config.js'].map(u=>fetch(u,{cache:'reload'}).catch(()=>null)))}catch(e){}try{const reg=await navigator.serviceWorker.getRegistration();if(reg)await reg.update()}catch(e){}if(KBS&&KBS.flush)await KBS.flush();location.reload()}
// Neue Version: nur ein Hinweis oben mit „Jetzt neu laden“ (Updates kommen automatisch über GitHub Pages)
ACT.updNow=()=>updApply();
function updBanner(b){if(document.getElementById('kbUpd'))return;const d=document.createElement('div');d.id='kbUpd';d.setAttribute('role','status');
  d.style.cssText='position:fixed;top:10px;left:50%;transform:translateX(-50%);z-index:50;background:var(--accent);color:#fff;border-radius:10px;padding:8px 10px 8px 14px;display:flex;gap:10px;align-items:center;box-shadow:var(--shadow);max-width:calc(100% - 32px)';
  d.innerHTML='<span>Neue Version da.</span><button class="btn sm" data-act="updNow" style="background:#fff;color:var(--accent)">Jetzt neu laden</button>';document.body.appendChild(d)}
function updCheckQuiet(){updFetch().then(b=>{if(b&&KB_BUILD&&b!==KB_BUILD)updBanner(b)})}
// Prüfen beim Start, beim Zurückkehren (iPhone: visibilitychange; Mac: Fenster bekommt den Fokus, bleibt aber sichtbar) und alle 5 Minuten
let UPD_LAST=0;const updMaybe=()=>{if(Date.now()-UPD_LAST<60*1000)return;UPD_LAST=Date.now();updCheckQuiet()};
setTimeout(updCheckQuiet,4000);document.addEventListener('visibilitychange',()=>{if(document.visibilityState==='visible')updMaybe()});window.addEventListener('focus',updMaybe);window.addEventListener('online',updMaybe);
setInterval(()=>{if(document.visibilityState==='visible')updCheckQuiet()},5*60*1000);
ACT.updCheckNow=()=>{toast('Suche nach neuer Version …');updFetch().then(b=>{if(!b){toast('Keine Verbindung zum Server');return}if(KB_BUILD&&b!==KB_BUILD){updBanner(b);toast('Neue Version da')}else toast('Du hast die neueste Version')})};
if('serviceWorker' in navigator&&location.protocol==='https:')navigator.serviceWorker.register('sw.js').catch(()=>{});
// Übergabe vom iPhone-Kurzbefehl: ?hinweis=<Text>&kanal=<Quelle>. Ohne verbundene Mappe wartet der Hinweis, bis die Mappe verbunden ist.
{const HK='kb-hinweis-wartet';let q=null;try{const p=new URLSearchParams(location.search);if(p.get('hinweis')){q={t:p.get('hinweis'),k:p.get('kanal')||'Kurzbefehl'};history.replaceState(null,'',location.pathname+location.hash)}}catch(e){}
  try{if(!q&&REAL){const w=localStorage.getItem(HK);if(w)q=JSON.parse(w)}}catch(e){}
  if(q)setTimeout(()=>{if(!REAL&&window.KB_CONFIG&&window.KB_CONFIG.clientId){try{localStorage.setItem(HK,JSON.stringify(q))}catch(e){}setTimeout(()=>toast('Hinweis wartet: bitte zuerst anmelden und die Mappe verbinden'),600)}
  else{const t=q.t.trim();const rec=/^BEGIN:VCARD/i.test(t)?(parseVcard(t)[0]||parseText(t)):parseText(t);mkVorg(rec,q.k,t,U.user);log('Hinweis aus '+q.k+' im Eingang');save();try{localStorage.removeItem(HK)}catch(e){}go('eingang');toast('Im Eingang: bitte freigeben')}},0)}
