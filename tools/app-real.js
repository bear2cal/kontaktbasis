/* ---------- Echte App: Anbindung an Speicherschicht, Online-Dienste, Updates ---------- */
const KBS=window.KB_STORE;const REAL=!!(KBS&&KBS.mode==='graph');
if(KBS)KBS.install({ACT,CHG,toast,render,modal,closeModal,replace:x=>{S=x;migrate();syncLegacy();render()},state:()=>S,conflict:c=>kbConflict(c),ruhig:()=>!document.querySelector('.scrim,#kbLock')&&!/^(INPUT|TEXTAREA|SELECT)$/.test((document.activeElement||{}).tagName||'')&&![...document.querySelectorAll('#main input:not([type=checkbox]):not([type=radio]):not([type=search]):not([type=file]),#main textarea')].some(e=>e.value!==e.defaultValue),umgezogen:u=>{log('Umzug der Mappe nach '+u.ort+': '+u.zeilen+' Zeilen verglichen');if(u.ort==='Google Drive'&&S.bakMac)S.bakMac='';save();render()},nurLesen:()=>nurLesen(),offen:i=>kbOffen(i)});
/* Ungespeicherte Änderungen: oben deutlich zeigen */
function kbOffen(i){let el=document.getElementById('kbOffen');
  if(!i){if(el)el.hidden=true;return}
  if(!el){el=document.createElement('div');el.id='kbOffen';el.setAttribute('role','status');document.body.appendChild(el)}
  const html=i.streit?`<span class="grow"><b>${i.n===1?'1 Eintrag wurde':i.n+' Einträge wurden'} gleichzeitig geändert.</b> Bitte wähle, welche Fassung gilt.</span><button class="btn sm primary" data-act="confOpen">Ansehen</button>`:`<span class="grow"><b>${i.n===1?'1 Änderung':i.n+' Änderungen'} noch nicht gespeichert.</b> ${i.error?esc(i.error)+'. ':''}Sie bleiben auf diesem Gerät, bis das Speichern klappt.</span><button class="btn sm primary" data-act="kbFlush">Jetzt speichern</button>`;
  if(el.dataset.html!==html){el.innerHTML=html;el.dataset.html=html}el.hidden=false}
ACT.kbFlush=()=>{if(!KBS)return;if(KBS.googleErneuern(true))return;toast('Speichere …');KBS.error=null;KBS.flush().then(()=>{if(!KBS.error)toast('Gespeichert')})};
ACT.confOpen=()=>confDlg();
/* Gleichzeitige Änderungen: beide Fassungen zeigen und wählen lassen */
const CONF_T={per:'Person',fam:'Haushalt',org:'Organisation',kw:'Kontaktweg',anl:'Anlass',vorg:'Eingang',kind:'Eigener Kontakt',bild:'Bild'};
function confName(c){const o=c.mine||c.theirs||{};if(c.k==='kw')return ownerName(o.owner)+': '+(o.art||'')+' '+(o.typ||'');if(c.k==='bild')return 'Bild von '+ownerName(o.id);if(c.k==='vorg')return 'Eingang: '+(o.text||'').slice(0,40);if(c.k==='anl')return o.name||c.id;return ownerName(c.id)}
function confVal(v){if(v===undefined||v===null||v===''||v===false)return '–';if(Array.isArray(v))return v.join(', ')||'–';if(typeof v==='object')return JSON.stringify(v);if(typeof v==='boolean')return v?'ja':'nein';const s=String(v);return /^data:image/.test(s)?'(Bild)':s}
function confRows(c){const a=c.theirs||{},b=c.mine||{};const ks=[...new Set([...Object.keys(a),...Object.keys(b)])].filter(k=>k!=='kategorie'&&confVal(a[k])!==confVal(b[k]));
  if(!c.theirs)return '<tr><td colspan="3">In der Mappe inzwischen gelöscht.</td></tr>';if(!c.mine)return '<tr><td colspan="3">Hier gelöscht, in der Mappe inzwischen geändert.</td></tr>';
  const lbl=k=>{const s=window.KB_SCHEMA&&KB_SCHEMA.SCHEMA[c.k];const col=s&&s.cols.find(x=>x[0]===k);return col?col[1]:k};return ks.map(k=>`<tr><th>${esc(lbl(k))}</th><td>${esc(confVal(a[k]))}</td><td>${esc(confVal(b[k]))}</td></tr>`).join('')||'<tr><td colspan="3">Gleicher Inhalt.</td></tr>'}
// Eingangsvorgänge sind Arbeitsstände, keine Kontaktdaten: hier nie fragen. Erledigt schlägt offen (sonst würde
// ein schon übernommener Vorgang wieder aufgehen und die Arbeit daran verloren wirken), sonst gilt die Fassung auf diesem Gerät.
function confAuto(c){if(c.k!=='vorg'||!c.mine)return null;if(!c.theirs)return 'meine';const fin=x=>!!x.status&&x.status!=='offen';return fin(c.theirs)&&!fin(c.mine)?'mappe':'meine'}
function kbConflict(list){const rest=[];list.forEach(c=>{const w=confAuto(c);if(!w){rest.push(c);return}KBS.resolve(c,w);
  // Hier verworfen, auf dem anderen Gerät aber schon übernommen: das nie stillschweigend umdrehen
  if(w==='mappe'){const weg=new Set((c.mine.items||[]).filter(i=>i.status==='verworfen').map(i=>i.id));const doch=(c.theirs.items||[]).filter(i=>weg.has(i.id)&&i.status==='übernommen');if(doch.length)setTimeout(()=>toast('Von dir verworfen, aber auf einem anderen Gerät schon übernommen: '+doch.map(i=>i.neu).join(', ')),1500)}
  log('Eingang „'+(c.mine||c.theirs).text.slice(0,40)+'“: in der Mappe zugleich geändert, '+(w==='mappe'?'dort erledigte Fassung':'Fassung von diesem Gerät')+' behalten')});
  if(rest.length<list.length)render();if(!rest.length)return;U.conf=(U.conf||[]).concat(rest);confDlg()}
function confDlg(){const l=U.conf||[];if(!l.length){closeModal();return}
  modal('Gleichzeitig geändert',`<div class="s">Jemand hat ${l.length===1?'diesen Eintrag':'diese Einträge'} in der Mappe geändert, während du hier auch geändert hast. Nichts wurde überschrieben. Bitte je Eintrag wählen, welche Fassung gilt.</div>
   ${l.map((c,i)=>`<div class="panel" style="margin-top:10px"><div class="panel-h"><h3>${esc(confName(c))}</h3><span class="chip">${CONF_T[c.k]||c.k}</span></div>
    <table class="conf-t"><thead><tr><th>Feld</th><th>In der Mappe</th><th>Hier</th></tr></thead><tbody>${confRows(c)}</tbody></table>
    <div class="toolbar end"><button class="btn sm" data-act="confPick" data-i="${i}" data-w="mappe">Fassung der Mappe</button><button class="btn sm primary" data-act="confPick" data-i="${i}" data-w="meine">Meine Fassung</button></div></div>`).join('')}`,
   `<button class="btn" data-act="close">Später</button>`)}
ACT.confPick=d=>{const c=(U.conf||[])[+d.i];if(!c)return;U.conf.splice(+d.i,1);KBS.resolve(c,d.w);log('Gleichzeitige Änderung bei '+confName(c)+': '+(d.w==='mappe'?'Fassung der Mappe':'eigene Fassung')+' übernommen');render();confDlg()};
if(KBS&&KBS.doppelt&&KBS.doppelt.length)setTimeout(()=>{const l=KBS.doppelt;KBS.doppelt=[];if(!KBS.readOnly)l.forEach(x=>log('Doppelte Nummer getrennt: „'+x.neu+'“ hatte dieselbe Nummer wie „'+x.alt+'“. Bitte bei beiden Telefon, E-Mail und Adresse prüfen'));toast('Doppelte Nummern getrennt: '+l.length+' · Details im Protokoll')},1800);
if(KBS&&KBS.restored)setTimeout(()=>toast(KBS.restored+(KBS.restored===1?' ungespeicherte Änderung':' ungespeicherte Änderungen')+' vom letzten Mal werden jetzt gespeichert'),900);
// Hinweis unten in der Seitenleiste
function kbNote(){const el=document.getElementById('kbNote');if(!el)return;
  el.innerHTML=REAL?`Mappe: <b>${esc(KBS.file.name||'Kontaktbasis.xlsx')}</b><br><span id="kbStoreStatus">${esc(KBS.status)}</span>`
   :`Demo mit erfundenen Beispieldaten. Änderungen bleiben nur in diesem Browser. <button class="btn ghost sm" data-act="demoEmpty" style="padding:2px 0">Beispieldaten entfernen</button> · <button class="btn ghost sm" data-act="reset" style="padding:2px 0">Wiederherstellen</button> · <button class="btn ghost sm" data-act="demoEnd" style="padding:2px 0">Demo beenden</button>${KBS&&KBS.error?`<br><span style="color:var(--bad)">${esc(KBS.error)}</span>`:''}`}
// Startseite: Anmeldung statt Beispieldaten. Die Demo gibt es nur auf Wunsch.
const DEMO_KEY='kb-demo';
try{if(/[?&]demo=1\b/.test(location.search))localStorage.setItem(DEMO_KEY,'1')}catch(e){}
const demoOn=()=>{try{return localStorage.getItem(DEMO_KEY)==='1'}catch(e){return false}};
function kbWelcome(){let el=document.getElementById('kbWelcome');
  if(REAL||demoOn()){if(el)el.remove();return}
  if(!el){el=document.createElement('div');el.id='kbWelcome';el.className='kb-welcome';el.setAttribute('role','dialog');el.setAttribute('aria-label','Anmelden');document.body.appendChild(el)}
  const html=`<div class="kb-welcome-box"><div class="kb-logo"><img src="icons/icon-192.png" alt=""><div><h1>ABC Kontakte</h1><div class="s muted">Eure Kontakte aus eurer Mappe in OneDrive oder Google Drive</div></div></div>
   ${KBS?KBS.panelHtml(esc):''}
   <div class="s muted">Die App speichert keine Kontaktdaten auf einem fremden Server. Sie liest und schreibt nur eure Mappe.</div>
   <div><button class="btn ghost sm" data-act="demoStart">Demo mit erfundenen Beispieldaten ansehen</button>${window.KB_I18N?` · <button class="btn ghost sm" data-act="langSet" data-l="${KB_I18N.lang==='en'?'de':'en'}" translate="no">${KB_I18N.lang==='en'?'Deutsch':'English'}</button>`:''}</div></div>`;
  if(el.dataset.html!==html){el.innerHTML=html;el.dataset.html=html}}
ACT.demoStart=()=>{try{localStorage.setItem(DEMO_KEY,'1')}catch(e){}kbWelcome();render()};
ACT.demoEnd=()=>{try{localStorage.removeItem(DEMO_KEY)}catch(e){}kbWelcome()};
{const _rs=renderShell;renderShell=function(){_rs.apply(this,arguments);kbNote();kbWelcome()}}
ACT.demoEmpty=()=>modal('Beispieldaten entfernen',`<div class="s">Entfernt alle erfundenen Beispieldaten aus diesem Browser, und die App startet leer. Mit „wiederherstellen“ kommen sie jederzeit zurück.</div><div class="s muted" style="margin-top:8px">Für den Testbetrieb ist das nicht nötig: Sobald du dich anmeldest und die leere Testmappe verbindest (Einstellungen › Konten), arbeitet die App nur mit der Mappe, und die Beispieldaten erscheinen dort nicht.</div>`,'<button class="btn" data-act="close">Abbrechen</button><button class="btn primary" data-act="demoEmptyDo">Entfernen</button>');
ACT.demoEmptyDo=()=>{if(REAL)return;S=Object.assign({users:S.users},window.KB_STORE_TEST.emptyDefaults({}));migrate();migrate2();migrate3();migrate4();migrate5();migrate6();migrate7();migrate10();migrate11();migrate12();U.au=null;U.sel=null;U.aSel=null;syncLegacy();save();closeModal();render();toast('Beispieldaten entfernt')};
if(REAL){
  const _reset=ACT.reset;ACT.reset=()=>toast('Mit verbundener Mappe nicht möglich');
  // Sicherungen: Kopie der Mappe in OneDrive
  bakMake=function(auto){KBS.backup((S.backupPlan||{}).behalten||10).then(n=>{S.backupPlan.last=T;S.sync.backupLast=T;log((auto?'Automatische ':'')+'Sicherung angelegt: '+n);save();render();toast('Sicherung angelegt: '+n)},e=>toast('Sicherung fehlgeschlagen: '+e.message))};
  ACT.bakNow=()=>{toast('Sicherung wird angelegt …');bakMake(false)};
  ACT.bakList=()=>modal('Sicherung wiederherstellen',`<div class="howto"><div><span class="step-n">1</span><span>In OneDrive den Ordner <b>Kontaktbasis Sicherungen</b> neben eurer Mappe öffnen.</span></div><div><span class="step-n">2</span><span>Die gewünschte Kopie herunterladen oder öffnen und prüfen.</span></div><div><span class="step-n">3</span><span>Zum Zurücksetzen: in OneDrive bei der Mappe <b>Versionsverlauf</b> wählen und eine ältere Version wiederherstellen, oder die Kopie umbenennen und hier unter Konten neu verbinden.</span></div></div>`,'<button class="btn primary" data-act="close">Verstanden</button>');
  if(KBS.google)ACT.bakList=()=>modal('Sicherung wiederherstellen',`<div class="howto"><div><span class="step-n">1</span><span>In Google Drive eure Mappe öffnen und <b>Datei › Versionsverlauf</b> wählen. Dort lässt sich ein früherer Stand wiederherstellen.</span></div><div><span class="step-n">2</span><span>Oder im Ordner <b>Kontaktbasis Sicherungen</b> die gewünschte Kopie umbenennen, sodass das Datum am Ende wegfällt. Dann hier unter Konten <b>Mappe trennen</b> und die Kopie öffnen.</span></div></div>`,'<button class="btn primary" data-act="close">Verstanden</button>');
  bakGet=()=>[];
  bakExternDl=()=>KBS.download().then(buf=>fileSave((KBS.file.name||'Kontaktbasis.xlsx').replace(/\.xlsx$/i,'')+' Kopie '+T+'.xlsx',new Blob([buf],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'})));
}
// Nutzer umbenennen (Personen-Tab der Einstellungen)
function usersPanel(){return `<div class="panel"><div class="panel-h"><h3>Namen in der App</h3></div><div class="s muted">Erscheinen in „bearbeitet von“; wer bearbeitet, ergibt sich aus der ${REAL?KBS.anbieter:'Microsoft'}-Anmeldung. Die dritte Person sieht die Kinder-Ansicht.</div><div class="form">${USERS.map((u,i)=>`<label for="usr-${i}">${i<2?'Elternteil '+(i+1):'Kind'}</label><input type="text" id="usr-${i}" value="${esc(u)}">`).join('')}</div><div class="toolbar end"><button class="btn primary" data-act="usersSave">Speichern</button></div></div>`}
ACT.usersSave=()=>{const n=[0,1,2].map(i=>($('#usr-'+i).value||'').trim());if(n.some(x=>!x)||new Set(n).size<3){toast('Bitte drei verschiedene Namen');return}const old=USERS.slice();S.users=n;USERS.splice(0,3,...n);if(old.includes(U.user))U.user=n[old.indexOf(U.user)];try{localStorage.setItem(KEY+'-user',U.user)}catch(e){}log('Namen in der App: '+n.join(', '));save();renderShell();render();toast('Gespeichert')};
// Organisationsdaten aus Wikidata (öffentlich, ohne Anmeldung)
const WD={};const WD_API='https://www.wikidata.org/w/api.php?format=json&origin=*&';
const RF_MAP=[[/aktiengesellschaft/i,'AG'],[/europäische gesellschaft|societas europaea/i,'SE'],[/gesellschaft mit beschränkter haftung/i,'GmbH'],[/kommanditgesellschaft/i,'KG'],[/eingetragener verein/i,'e. V.'],[/genossenschaft/i,'eG']];
// Webseite der Organisation, wie sie im Kontakt steht (sonst aus der E-Mail-Domain)
const firmWeb=o=>((activeKw(o.id,'Web')[0]||{}).wert)||domWeb(firmDomain(o));
// Wikidata-Eintrag über die Webseite finden: trifft auch Kürzel wie „OID“, die als Name zu vieldeutig sind
async function wdByWeb(h){if(!h)return null;const v=[];['https://','http://'].forEach(p=>['www.',''].forEach(w=>['','/'].forEach(e=>v.push('<'+p+w+h+e+'>'))));
  const q='SELECT ?i WHERE { VALUES ?u { '+v.join(' ')+' } ?i wdt:P856 ?u } LIMIT 3';
  const r=await fetch('https://query.wikidata.org/sparql?format=json&query='+encodeURIComponent(q),{headers:{Accept:'application/sparql-results+json'}}).then(r=>r.ok?r.json():null);
  const b=r&&r.results&&r.results.bindings||[];return b.length===1?String(b[0].i.value).split('/').pop():null}
async function wdLookup(name,web){if(!dienst('wd'))return null;const k=firmKey(name);if(k in WD)return WD[k];const wh=webHost(web);
  let id=null;try{id=await wdByWeb(wh)}catch(e){}
  if(!id){const s=await fetch(WD_API+'action=wbsearchentities&language=de&uselang=de&type=item&limit=5&search='+encodeURIComponent(name)).then(r=>r.json());
    const hit=(s.search||[]).find(x=>/unternehmen|hersteller|konzern|firma|gesellschaft|company|bank|versicherung|verein|verband|gmbh|ag\b/i.test(x.description||''))||null;id=hit&&hit.id}
  if(!id){WD[k]=null;return null}const hit={id};
  const e=(await fetch(WD_API+'action=wbgetentities&props=labels|claims|descriptions&languages=de|en&ids='+hit.id).then(r=>r.json())).entities[hit.id];
  const c=p=>(e.claims[p]||[]).map(x=>x.mainsnak&&x.mainsnak.datavalue&&x.mainsnak.datavalue.value).filter(Boolean);
  // Gleichnamige Organisation mit anderer Webseite: nicht unsere, also nichts davon vorschlagen
  if(wh&&c('P856').length&&!c('P856').some(u=>webHost(u)===wh)){WD[k]=null;return null}
  const ids=[...c('P159'),...c('P452'),...c('P1454')].map(v=>v.id).filter(Boolean);
  let lab={};if(ids.length){const r=await fetch(WD_API+'action=wbgetentities&props=labels&languages=de|en&ids='+ids.slice(0,40).join('|')).then(r=>r.json());Object.values(r.entities||{}).forEach(x=>{lab[x.id]=((x.labels||{}).de||(x.labels||{}).en||{}).value||''})}
  const off=c('P1448').find(v=>v.language==='de')||c('P1448')[0];const rfL=c('P1454').map(v=>lab[v.id]).filter(Boolean)[0]||'';
  const rf=(RF_MAP.find(([re])=>re.test(rfL))||[])[1]||((off&&off.text||'').match(/\b(AG|SE|GmbH|KG|e\. ?V\.|eG)$/)||[''])[0];
  const str=c('P6375').find(v=>v.language==='de')||c('P6375')[0];const plz=c('P281')[0];const hq=c('P159').map(v=>lab[v.id]).filter(Boolean)[0]||'';
  const d={name:off?off.text:'',rechtsform:rf,branche:c('P452').map(v=>lab[v.id]).filter(Boolean)[0]||'',adresse:str&&plz?str.text+', '+plz+' '+hq:'',telefon:c('P1329')[0]?fmtTel(c('P1329')[0]):'',web:c('P856')[0]||'',register:'',quelleId:hit.id};
  const lf=c('P154')[0];if(lf){try{const r=await fetch('https://commons.wikimedia.org/w/api.php?format=json&origin=*&action=query&prop=imageinfo&iiprop=url&iiurlwidth=240&titles='+encodeURIComponent('File:'+lf)).then(r=>r.json());const pg=Object.values((r.query||{}).pages||{})[0];const ii=pg&&pg.imageinfo&&pg.imageinfo[0];if(ii)d.logo=ii.thumburl||ii.url}catch(e){}}
  WD[k]=d;return d}
firmLookup=o=>WD[firmKey(o.name)]||null;
let firmCheckWD;{const _fc=firmCheck;firmCheckWD=(o,quiet)=>{const k=firmKey(o.name);const v=_fc(o,quiet);if(v&&WD[k]&&WD[k].quelleId){v.text=v.text.replace('Wikidata','Wikidata (www.wikidata.org/wiki/'+WD[k].quelleId+')');save()}return v};
 firmCheck=function(o,quiet){const k=firmKey(o.name);if(k in WD)return firmCheckWD(o,quiet);
  if(!quiet)toast('Suche öffentliche Organisationsdaten …');wdLookup(o.name,firmWeb(o)).then(d=>{const v=firmCheck(o,quiet);if(v){renderShell();render();if(quiet)toast('Organisationsdaten gefunden: bitte im Eingang prüfen')}else if(!d&&!quiet)toast('Keine öffentlichen Organisationsdaten gefunden')},()=>{const v=firmCheckWD(o,true);if(v){renderShell();render();toast(quiet?'Organisationsdaten gefunden: bitte im Eingang prüfen':'Wikidata nicht erreichbar, Webseite aus der E-Mail-Domain im Eingang')}else if(!quiet)toast('Online-Abfrage nicht möglich')});return null}}
ACT.firmCheck=d=>{const v=firmCheck(O(d.id));if(v)render()};
// Logo: Wikidata, sonst das Symbol der Webseite der Organisation. Nach außen geht nur die Domain der Organisation.
// Ohne Google: Wikidata/Commons, dann das große Symbol direkt von der Webseite der Organisation, dann DuckDuckGo
// Das Symbol liegt mal unter www., mal ohne; beide Adressen und beide üblichen Dateinamen probieren
logoSrc=(d,web)=>{const h=dienst('logo')&&webHost(web);const hs=h?[...new Set(['www.'+h.replace(/^www\./,''),h])]:[];
  return [dienst('wd')&&d&&d.logo,...hs.flatMap(x=>['https://'+x+'/apple-touch-icon.png','https://'+x+'/apple-touch-icon-precomposed.png']),h&&'https://icons.duckduckgo.com/ip3/'+encodeURIComponent(h)+'.ico'].filter(Boolean)};
// Datenpflege für Organisationen ohne Webseite oder Logo: der Reihe nach nachschlagen, Treffer als Vorschlag in den Eingang
firmPflege=async function(quiet,max){if(!dienst('wd')&&!dienst('logo')){if(!quiet)toast('Die Online-Dienste für Organisationen sind ausgeschaltet (Einstellungen › App & Sicherung)');return 0}const l=firmLuecken().slice(0,max||50);if(!l.length){if(!quiet)toast('Keine Organisationen ohne Webseite oder Logo');return 0}
  if(!quiet)toast('Suche Webseite und Logo für '+l.length+(l.length===1?' Organisation':' Organisationen')+' …');let n=0;
  for(const o of l){try{await wdLookup(o.name,firmWeb(o))}catch(e){}if(firmCheckWD(o,true))n++}
  save();renderShell();render();if(!quiet||n)toast(n?n+(n===1?' Organisation':' Organisationen')+' mit Vorschlägen im Eingang':'Keine neuen Organisationsdaten gefunden');return n};
// Postleitzahlen aus OpenPLZ (Deutschland), ergänzt die eingebaute Tabelle. Treffer bleiben im Browser gespeichert,
// damit die Prüfung im Bestand auch ohne Netz weiß, dass z. B. 46397 Bocholt in Deutschland liegt.
const PLZ_KEY='kb-plzort';try{const m=JSON.parse(localStorage.getItem(PLZ_KEY)||'{}')||{};Object.entries(m).forEach(([p,l])=>{if(Array.isArray(l)&&l[0]&&!PLZ_ORT[p]){PLZ_ORT[p]=l[0];PLZ_ALLE[p]=l}})}catch(e){}
// Postleitzahlen, die OpenPLZ in Deutschland nicht kennt (geantwortet, aber leer)
const PLZ_LEER_KEY='kb-plzleer';try{(JSON.parse(localStorage.getItem(PLZ_LEER_KEY)||'[]')||[]).forEach(p=>PLZ_LEER.add(p))}catch(e){}
function plzSave(){try{localStorage.setItem(PLZ_LEER_KEY,JSON.stringify([...PLZ_LEER]))}catch(e){}try{const m=JSON.parse(localStorage.getItem(PLZ_KEY)||'{}')||{};Object.keys(PLZ_ALLE).forEach(p=>{if(PLZ_ALLE[p]&&PLZ_ALLE[p].length)m[p]=PLZ_ALLE[p]});localStorage.setItem(PLZ_KEY,JSON.stringify(m))}catch(e){}}
async function plzFetch(list){if(!dienst('plz'))return 0;const need=[...new Set(list)].filter(p=>/^\d{5}$/.test(p)&&!PLZ_ORT[p]).slice(0,60);
  for(const p of need){try{const r=await fetch('https://openplzapi.org/de/Localities?postalCode='+p).then(r=>r.ok?r.json():null);if(Array.isArray(r)&&!r.length)PLZ_LEER.add(p);if(r&&r[0]&&r[0].name){PLZ_ORT[p]=r[0].name;PLZ_ALLE[p]=r.map(x=>x&&x.name).filter(Boolean)}}catch(e){}}if(need.length)plzSave();return need.length}
// Land zur Adresse online prüfen, wenn PLZ und Ort nicht zu Deutschland passen und der Ort nicht bekannt ist.
// Nominatim (OpenStreetMap), kostenlos; übermittelt nur PLZ und Ort, nie Straße oder Namen. Ergebnis bleibt im Browser gespeichert.
async function landGeoFetch(nur){if(!dienst('geo'))return 0;const seen=new Set();const need=[];
  (nur!=null?[nur]:S.kw.filter(k=>k.art==='Adresse'&&k.status==='aktiv').map(k=>k.wert)).forEach(w=>{const o=adrLandOffen(w);if(o&&!(o.k in LAND_GEO)&&!seen.has(o.k)){seen.add(o.k);need.push(o)}});
  for(const o of need.slice(0,25)){try{const j=await fetch('https://nominatim.openstreetmap.org/search?format=json&limit=1&addressdetails=1&postalcode='+encodeURIComponent(o.plz)+'&city='+encodeURIComponent(o.ort)).then(r=>r.ok?r.json():null);
      if(Array.isArray(j)){const cc=j[0]&&j[0].address&&j[0].address.country_code;const l=cc?ISO_LAND(cc):'';LAND_GEO[o.k]=l&&plzPasstLand(o.plz,l)?l:''}}catch(e){}
    await new Promise(r=>setTimeout(r,1100))}
  try{localStorage.setItem(LAND_GEO_KEY,JSON.stringify(LAND_GEO))}catch(e){}return need.length}
{const _ac=ACT.adrCheck;ACT.adrCheck=()=>{const pl=S.kw.filter(k=>k.art==='Adresse'&&k.status==='aktiv').map(k=>(k.wert.match(/,\s*(\d{5})\s/)||[])[1]).filter(Boolean);toast('Prüfe Postleitzahlen und Länder …');plzFetch(pl).then(()=>landGeoFetch()).then(()=>_ac(),()=>_ac())}}
// Beim Eingeben einer Adresse: unbekannte fünfstellige PLZ erst im deutschen Verzeichnis, dann Land über PLZ und Ort nachschlagen
landOnline=async w=>{const a=adrParts(w);if(!a||a.land||adrLand(a).sicher)return false;const n=await plzFetch([a.plz]);if(adrLand(a).sicher)return true;return (await landGeoFetch(w))+n>0};
// Update: neue Version erkennen
const KB_BUILD=window.KB_BUILD||'';
async function updFetch(){try{const r=await fetch('version.json?ts='+Date.now(),{cache:'no-store'});if(!r.ok)return null;return (await r.json()).build}catch(e){return null}}
async function updApply(){try{await Promise.all(['./','index.html','google.js','store-google.js','store.js','config.js'].map(u=>fetch(u,{cache:'reload'}).catch(()=>null)))}catch(e){}try{const reg=await navigator.serviceWorker.getRegistration();if(reg)await reg.update()}catch(e){}if(KBS&&KBS.flush)await KBS.flush();location.reload()}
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
  else{const t=q.t.trim();const rec=/^BEGIN:VCARD/i.test(t)?(parseVcard(t)[0]||parseText(t)):parseText(t);rec._roh=/^BEGIN:VCARD/i.test(t)?{art:'vcard',t:vcBloecke(t)[0]||t}:{art:'text'};mkVorg(rec,q.k,t,U.user);log('Hinweis aus '+q.k+' im Eingang');save();try{localStorage.removeItem(HK)}catch(e){}go('eingang');toast('Im Eingang: bitte freigeben')}},0)}
/* ---------- Nutzermanagement: Rolle aus Anmeldung und Dateibesitz, Freigaben, Auszug für das Kind, Sperre ---------- */
const ROLE=REAL?KBS.role:'demo';
// Nur lesen (fremdes Konto): alles ansehen und exportieren, nichts ändern. Knöpfe zum Ändern sind ausgeblendet (body.nurlesen);
// was trotzdem etwas ändert, nimmt die App sofort zurück und sagt es, statt die Änderung still zu verlieren.
let RO_S=null;const roSig=()=>JSON.stringify(['per','fam','org','kw','anl','teil','kats','bild','archP','archF','archO','korb'].map(k=>S[k]));
function nurLesen(){if(!RO_S)return;setTimeout(()=>{if(!RO_S||roSig()===RO_S.sig)return;S=JSON.parse(RO_S.alles);closeModal();syncLegacy();render();toast('Nur lesen: Die Änderung wurde nicht gespeichert')},0)}
if(ROLE==='lesen'){document.body.classList.add('nurlesen');setTimeout(()=>{syncLegacy();RO_S={sig:roSig(),alles:JSON.stringify(S)}},1500)}
const KID=()=>USERS[2]||'Kind';
const AUSZUG_NAME=()=>'ABC Kontakte Familie für '+KID()+' (nur lesen).xlsx';
const VORSCHLAG_NAME=()=>'ABC Kontakte Vorschläge von '+KID()+'.xlsx';
const fmtD=d=>d?fmt(String(d).slice(0,10)):'–';
// Wer bearbeitet, ergibt sich aus der Microsoft-Anmeldung; Umschalten gibt es nur in der Demo.
{const _rs2=renderShell;renderShell=function(){_rs2.apply(this,arguments);if(!REAL)return;
  if(ROLE==='lesen'&&!document.getElementById('kbRo')){const d=document.createElement('div');d.id='kbRo';d.setAttribute('role','status');d.style.cssText='position:fixed;bottom:calc('+(innerWidth<760?70:12)+'px + env(safe-area-inset-bottom,0px));left:50%;transform:translateX(-50%);z-index:40;background:var(--gold-soft);color:var(--gold);border:1px solid var(--gold);border-radius:10px;padding:8px 14px;font-size:.86rem;max-width:calc(100vw - 32px)';d.textContent='Nur lesen: Die Mappe gehört einem anderen '+KBS.anbieter+'-Konto.';document.body.appendChild(d)}}}
if(REAL){
  if(ROLE==='eltern')U.user=KBS.user||USERS[0];
  if(ROLE==='kind')U.user=KID();
  if(ROLE==='lesen')U.user=KBS.user||'Gast';
  ACT.asParent=()=>toast('Nicht möglich: Die Rolle kommt aus der Microsoft-Anmeldung');
  CHG.user=()=>{};
}
/* Excel-Datei im Browser schreiben und lesen (SheetJS) */
function xlsxBytes(sheets){const wb=XLSX.utils.book_new();sheets.forEach(([n,aoa])=>XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet(aoa),n.slice(0,31)));return new Uint8Array(XLSX.write(wb,{type:'array',bookType:'xlsx'}))}
function xlsxRows(buf,sheet){const wb=XLSX.read(buf,{type:'array'});const ws=wb.Sheets[sheet]||wb.Sheets[wb.SheetNames[0]];return XLSX.utils.sheet_to_json(ws,{raw:false,defval:''})}
/* Eltern: Auszug für das Kind */
const AZ_COLS=['ID','Vorname','Nachname','Mobil','E-Mail','Geburtstag','Geburtsjahr unbekannt','Adresse','Haushalt'];
function auszugAoa(){const fam=S.per.filter(p=>p.status==='aktiv'&&(p.kreise||[p.kategorie]).some(k=>S.rechte.kats.includes(k)));
  const adr=p=>{const k=prefKw(p.famId,'Adresse')||prefKw(p.id,'Adresse');return k?k.wert:''};
  return [['Familie',[AZ_COLS,...fam.map(p=>[p.id,p.vorname,p.nachname,p.mobil||'',p.email||'',p.geburtstag||'',p.gebOJ?'ja':'',adr(p),p.famId&&F(p.famId)?fname(F(p.famId)):''])]],
    ['Info',[['Stand',new Date().toLocaleString('de-DE')],['Gruppen',S.rechte.kats.join(', ')],['Hinweis','Diese Datei schreibt die App ABC Kontakte der Eltern. Änderungen hier gehen verloren.']]]]}
let AZ_T=null,AZ_SIG='';
async function auszugWrite(force){const r=S.rechte;if(KBS.google||ROLE!=='eltern'||!window.XLSX)return;if(!force&&!r.auszug)return;
  const a=auszugAoa();const sig=JSON.stringify(a[0][1]);if(!force&&sig===AZ_SIG)return;
  const f=await KBS.putBeside(AUSZUG_NAME(),xlsxBytes(a));AZ_SIG=sig;r.auszug=Object.assign({},r.auszug||{},{driveId:f.driveId,id:f.id,name:f.name,stand:new Date().toISOString().slice(0,16)});return f}
if(REAL&&ROLE==='eltern')KBS.afterWrite=()=>{if(!S.rechte.auszug)return;clearTimeout(AZ_T);AZ_T=setTimeout(()=>auszugWrite(false).then(f=>{if(f)save()}).catch(()=>{}),4000)};
ACT.azWrite=()=>{toast('Auszug wird geschrieben …');auszugWrite(true).then(()=>{log('Auszug für '+KID()+' geschrieben ('+S.rechte.kats.join(', ')+')');save();render();toast('Auszug geschrieben')},e=>toast('Fehlgeschlagen: '+e.message))};
ACT.azShare=()=>{const r=S.rechte;const em=($('#az-mail')||{}).value||r.kindKonto||'';if(!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(em.trim())){toast('Bitte die E-Mail-Adresse von '+KID()+'s Microsoft-Konto eintragen');return}
  modal('Auszug mit '+KID()+' teilen',`<div class="s">Microsoft schickt an <b>${esc(em.trim())}</b> eine E-Mail mit dem Link zur Datei <b>${esc(AUSZUG_NAME())}</b>. ${esc(KID())} kann die Datei nur <b>lesen</b>, nur nach Anmeldung mit diesem Konto. Eure Mappe bleibt unberührt.</div><div class="s muted" style="margin-top:8px">${esc(KID())} fügt den Link danach in ihrer App unter Einstellungen ein.</div>`,`<button class="btn" data-act="close">Abbrechen</button><button class="btn primary" data-act="azShareDo" data-m="${esc(em.trim())}">Jetzt teilen</button>`)};
ACT.azShareDo=d=>{const r=S.rechte;r.kindKonto=d.m;closeModal();toast('Wird geteilt …');(r.auszug&&r.auszug.id?Promise.resolve(r.auszug):auszugWrite(true)).then(f=>KBS.inviteRead(f,d.m,true)).then(()=>{r.auszug.geteilt=d.m;log('Auszug nur lesend mit '+d.m+' geteilt');save();render();toast('Geteilt, Microsoft schickt den Link')},e=>toast('Teilen fehlgeschlagen: '+e.message))};
/* Eltern: Freigaben der Mappe prüfen */
let PERM=null;
const permWho=p=>{const g=p.grantedToV2||p.grantedTo||{};const u=g.user||g.siteUser||{};return u.email||u.displayName||(p.invitation&&p.invitation.email)||(p.link?'Link':'unbekannt')};
const permRisk=p=>{if(p.roles&&p.roles.includes('owner'))return '';if(p.link&&p.link.scope==='anonymous')return 'Jeder mit dem Link kommt hinein';if(p.link&&p.link.scope==='organization')return 'Link für eine ganze Organisation';if(p.roles&&p.roles.includes('write')){const w=permWho(p).toLowerCase();const k=(S.rechte.kindKonto||'').toLowerCase();return k&&w===k?'Kinder-Konto mit Schreibrecht':'Schreibrecht für ein weiteres Konto'}return ''};
function permLoad(){if(!REAL||ROLE!=='eltern')return;KBS.permissions().then(v=>{PERM=v;render()},e=>{PERM={err:e.message};render()})}
ACT.permRefresh=()=>{PERM=null;render();permLoad()};
ACT.permDel=d=>{const p=(PERM||[]).find(x=>x.id===d.id);if(!p)return;modal('Freigabe entfernen',`<div class="s">Danach kann <b>${esc(permWho(p))}</b> die Mappe nicht mehr öffnen.</div>`,`<button class="btn" data-act="close">Abbrechen</button><button class="btn primary" data-act="permDelDo" data-id="${esc(p.id)}">Entfernen</button>`)};
ACT.permDelDo=d=>{closeModal();KBS.removePermission(d.id).then(()=>{log('Freigabe der Mappe entfernt: '+permWho((PERM||[]).find(x=>x.id===d.id)||{}));save();toast('Freigabe entfernt');ACT.permRefresh()},e=>toast('Fehlgeschlagen: '+e.message))};
function accessPanel(){if(!REAL)return `<div class="panel"><div class="panel-h"><h3>Zugriff auf die Mappe</h3><span class="chip">Demo</span></div><div class="s">Mit verbundener Mappe zeigt die App hier, welche Microsoft-Konten die Mappe öffnen dürfen, und warnt bei riskanten Freigaben.</div></div>`;
  if(ROLE!=='eltern')return '';if(PERM===null){setTimeout(permLoad,0);return `<div class="panel"><div class="panel-h"><h3>Zugriff auf die Mappe</h3></div><div class="s muted">Wird bei ${KBS.anbieter} abgefragt …</div></div>`}
  if(PERM.err)return `<div class="panel"><div class="panel-h"><h3>Zugriff auf die Mappe</h3></div><div class="s">Konnte nicht abgefragt werden: ${esc(PERM.err)}</div><div class="toolbar end"><button class="btn sm" data-act="permRefresh">Erneut prüfen</button></div></div>`;
  const risky=PERM.filter(permRisk);
  return `<div class="panel"><div class="panel-h"><h3>Zugriff auf die Mappe</h3>${risky.length?`<span class="chip bad">${risky.length} Warnung${risky.length>1?'en':''}</span>`:'<span class="chip ok">in Ordnung</span>'}</div>
   <div class="s muted" style="margin-bottom:6px">So steht es in ${KBS.ort}. Nur das Eltern-Konto soll die Mappe bearbeiten können.</div><div class="rows">${PERM.map(p=>{const rk=permRisk(p);const own=p.roles&&p.roles.includes('owner');
   return `<div class="row"><div class="grow"><div class="t">${esc(own?'Eltern-Konto (Besitzer)':permWho(p))}</div><div class="s">${esc((p.roles||[]).map(x=>({owner:'Besitzer',write:'bearbeiten',read:'lesen'}[x]||x)).join(', '))}${p.link?' · Link':''}${rk?` · <b style="color:var(--bad)">${esc(rk)}</b>`:''}</div></div>${own?'':`<button class="btn sm" data-act="permDel" data-id="${esc(p.id)}">Entfernen</button>`}</div>`}).join('')}</div>
   <div class="toolbar end"><button class="btn sm" data-act="permRefresh">Erneut prüfen</button></div></div>`}
function auszugPanel(){const r=S.rechte;const a=r.auszug;
  return `<div class="panel"><div class="panel-h"><h3>Auszug für ${esc(KID())}</h3>${a&&a.geteilt?'<span class="chip ok">geteilt, nur lesen</span>':a?'<span class="chip">geschrieben</span>':'<span class="chip">noch nicht angelegt</span>'}</div>
   <div class="s">${esc(KID())} bekommt nie Zugriff auf eure Mappe. Die App schreibt die Kontakte der oben gewählten Gruppen in eine eigene Datei neben der Mappe und hält sie bei jedem Speichern aktuell. ${esc(KID())} darf diese Datei nur lesen.</div>
   <div class="form au-form" style="margin-top:8px"><label for="az-mail">Microsoft-Konto von ${esc(KID())}</label><input type="email" id="az-mail" value="${esc(r.kindKonto||'')}" placeholder="E-Mail-Adresse des Kontos" data-chg="azMail"></div>
   <div class="s muted">${a?`Datei: ${esc(a.name)} · Stand ${esc((a.stand||'').replace('T',', '))}`:''}${a&&a.geteilt?` · geteilt mit ${esc(a.geteilt)}`:''}</div>
   <div class="toolbar end">${REAL&&ROLE==='eltern'?`<button class="btn" data-act="azWrite">${a?'Jetzt aktualisieren':'Auszug anlegen'}</button><button class="btn primary" data-act="azShare">${a&&a.geteilt?'Erneut teilen':'Mit '+esc(KID())+' teilen'}</button>`:'<span class="s muted">Nur mit verbundener Familienmappe.</span>'}</div></div>`}
CHG.azMail=el=>{S.rechte.kindKonto=el.value.trim();save()};
/* Eltern: Vorschläge des Kindes übernehmen */
function vorschlagPanel(){const r=S.rechte;return `<div class="panel"><div class="panel-h"><h3>Vorschläge von ${esc(KID())}</h3>${r.vorschlagLink?'<span class="chip ok">verbunden</span>':''}</div>
   <div class="s">${esc(KID())} schreibt Änderungswünsche in eine eigene Datei und teilt sie lesend mit euch. Den Link aus der E-Mail von Microsoft hier einmal einfügen. Neue Vorschläge landen im Eingang zur Freigabe.</div>
   <div class="addrow" style="margin-top:8px"><input type="url" id="vs-link" value="${esc(r.vorschlagLink||'')}" placeholder="Link zur Datei ${esc(VORSCHLAG_NAME())}" aria-label="Link zur Vorschlagsdatei"><button class="btn" data-act="vsSave">${r.vorschlagLink?'Jetzt abholen':'Verbinden'}</button></div>${r.vorschlagStand?`<div class="s muted">Zuletzt abgeholt ${esc(r.vorschlagStand.replace('T',', '))}</div>`:''}</div>`}
async function vorschlagFetch(quiet){const r=S.rechte;if(!REAL||ROLE!=='eltern'||!r.vorschlagLink||!window.XLSX||KBS.google)return 0;
  const {buf}=await KBS.readShared(r.vorschlagLink);const rows=xlsxRows(buf,'Vorschläge');const seen=new Set(S.vorg.map(v=>v.sugId).filter(Boolean));let n=0;
  rows.forEach(x=>{const id=String(x['ID']||'');if(!id||seen.has(id))return;const p=x['Kontakt-ID']&&P(x['Kontakt-ID']);const t=String(x['Text']||'');const rec=parseText(t);if(p){rec.vorname=p.vorname;rec.nachname=p.nachname}
    const v=mkVorg(rec,'Vorschlag von '+KID(),(x['Kontakt']||'')+': '+t,KID(),String(x['Datum']||'').slice(0,10)||T);v.sugId=id;if(p&&v.ziel!==p.id){v.ziel=p.id;v.grund='Vorschlag zu diesem Kontakt';buildItems(v)}n++});
  r.vorschlagStand=new Date().toISOString().slice(0,16);if(n)log(n+' Vorschläge von '+KID()+' in den Eingang übernommen');save();if(!quiet||n){render();toast(n?n+' neue Vorschläge im Eingang':'Keine neuen Vorschläge')}return n}
ACT.vsSave=()=>{const v=($('#vs-link')||{}).value||'';if(!/^https:\/\//.test(v.trim())){toast('Bitte den Link einfügen');return}S.rechte.vorschlagLink=v.trim();save();vorschlagFetch(false).catch(e=>toast('Abholen fehlgeschlagen: '+e.message))};
// Regelmäßige Datenpflege: einmal pro Woche bis zu 30 Organisationen ohne Webseite oder Logo nachschlagen (nur Organisationsdaten gehen nach außen)
if(REAL&&ROLE==='eltern')setTimeout(()=>{if(S.firmAuto&&(!S.firmPflegeAm||days(parse(S.firmPflegeAm),TODAY)>=7)){S.firmPflegeAm=T;save();firmPflege(true,30).catch(()=>{})}},6000);
// Alle vorhandenen Adressen einmal prüfen (landPruef): erst Verzeichnisse abfragen, dann Vorschläge in den Eingang. Frühere Suchen ohne Treffer noch einmal
if(REAL&&ROLE==='eltern'&&S.landGeprueft!==LANDPRUEF_TAG)setTimeout(async()=>{if(navigator.onLine===false)return;try{Object.keys(LAND_GEO).forEach(k=>{if(!LAND_GEO[k])delete LAND_GEO[k]});
  const pl=[...new Set(S.kw.filter(k=>k.art==='Adresse'&&k.status==='aktiv').map(k=>{const a=adrParts(k.wert);return a&&!a.land?a.plz:''}))].filter(p=>/^\d{5}$/.test(p)&&!PLZ_ORT[p]);
  for(let i=0;i<pl.length;i+=60)await plzFetch(pl.slice(i,i+60));
  for(let i=0;i<20;i++){const n=Object.keys(LAND_GEO).length;if(await landGeoFetch()<25||Object.keys(LAND_GEO).length===n)break}}catch(e){console.error(e)}
  // nicht mitten in eine Eingabe hinein neu zeichnen
  const fertig=()=>{if(document.querySelector('.scrim')||/^(INPUT|TEXTAREA|SELECT)$/.test((document.activeElement||{}).tagName||'')){setTimeout(fertig,4000);return}const r=landPruef();if(r){renderShell();render();landPruefMeldung(r)}};fertig()},5000);
if(REAL&&ROLE==='eltern'){setTimeout(()=>vorschlagFetch(true).catch(()=>{}),3000);document.addEventListener('visibilitychange',()=>{if(document.visibilityState==='visible')vorschlagFetch(true).catch(()=>{})})}
/* Kind: eigene Mappe, Familie aus dem Auszug, Vorschläge in eigene Datei */
let AZ_ROWS=null,AZ_ERR='';
function kidAuszugLoad(){const c=S.kidCfg||{};if(!c.auszugLink||!window.XLSX)return;KBS.readShared(c.auszugLink).then(({buf})=>{try{const g=(XLSX.read(buf,{type:'array'}).Sheets.Info||{}).B2;if(g&&g.v!==undefined)S.rechte.kats=String(g.v).split(/,\s*/).filter(Boolean)}catch(e){}AZ_ROWS=xlsxRows(buf,'Familie').map(x=>({id:x['ID'],vorname:x['Vorname'],nachname:x['Nachname'],titel:'',mobil:x['Mobil'],email:x['E-Mail'],geburtstag:String(x['Geburtstag']||'').slice(0,10),gebOJ:x['Geburtsjahr unbekannt']==='ja',adresse:x['Adresse'],haushalt:x['Haushalt'],status:'aktiv'}));AZ_ERR='';render()},e=>{AZ_ERR=e.message;render()})}
if(REAL&&ROLE==='kind'){
  if(!S.kidCfg)S.kidCfg={};if(!S.kidSug)S.kidSug=[];
  kidFam=()=>AZ_ROWS||[];
  setTimeout(kidAuszugLoad,0);
  ACT.kidFam=d=>{const p=(AZ_ROWS||[]).find(x=>x.id===d.id);if(!p)return;modal(pname(p),`<div class="rows">${[['Mobil',p.mobil],['E-Mail',p.email],['Geburtstag',p.geburtstag&&(p.gebOJ?p.geburtstag.slice(8)+'.'+p.geburtstag.slice(5,7)+'.':fmt(p.geburtstag))],['Adresse',p.adresse],['Haushalt',p.haushalt]].map(([l,v])=>`<div class="row"><div class="grow"><div class="s">${l}</div><div>${esc(v||'–')}</div></div></div>`).join('')}</div>
    <label for="kf-t" class="s" style="display:block;margin-top:10px">Änderung vorschlagen (geht an die Eltern)</label><textarea id="kf-t" rows="3" placeholder="z. B. neue Handynummer 0176 …"></textarea>`,`<button class="btn" data-act="close">Schließen</button><button class="btn primary" data-act="kidSugg" data-id="${esc(p.id)}">Vorschlagen</button>`)};
  ACT.kidSugg=d=>{const t=($('#kf-t')||{}).value||'';if(!t.trim()){toast('Bitte etwas eintragen');return}const p=(AZ_ROWS||[]).find(x=>x.id===d.id)||{};
    S.kidSug.push({id:'S-'+Date.now().toString(36),datum:new Date().toISOString().slice(0,16),kontaktId:p.id||'',kontakt:pname(p),text:t.trim()});save();closeModal();vorschlagWrite().then(()=>toast('Vorschlag gespeichert. Die Eltern sehen ihn im Eingang.'),e=>toast('Gespeichert, Datei noch nicht geschrieben: '+e.message))};
  async function vorschlagWrite(){const c=S.kidCfg;const f=await KBS.putBeside(VORSCHLAG_NAME(),xlsxBytes([['Vorschläge',[['ID','Datum','Kontakt-ID','Kontakt','Text','Von'],...S.kidSug.map(s=>[s.id,s.datum,s.kontaktId,s.kontakt,s.text,KID()])]]]));c.vorschlag={driveId:f.driveId,id:f.id};save();return f}
  ACT.kidLink=()=>{const v=($('#kc-az')||{}).value||'';if(!/^https:\/\//.test(v.trim())){toast('Bitte den Link aus der E-Mail einfügen');return}S.kidCfg.auszugLink=v.trim();save();AZ_ROWS=null;kidAuszugLoad();toast('Familienkontakte werden geladen …')};
  ACT.kidShare=()=>{const em=(($('#kc-el')||{}).value||'').trim();if(!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(em)){toast('Bitte die E-Mail-Adresse des Eltern-Kontos eintragen');return}
    S.kidCfg.eltern=em;save();(S.kidCfg.vorschlag?Promise.resolve(S.kidCfg.vorschlag):vorschlagWrite()).then(f=>KBS.inviteRead(f,em,true)).then(()=>{S.kidCfg.geteilt=em;save();render();toast('Geteilt. Die Eltern bekommen eine E-Mail mit dem Link.')},e=>toast('Teilen fehlgeschlagen: '+e.message))};
  vKindSettings=function(){const c=S.kidCfg;return `<section class="view"><div class="view-head"><div><h1>Einstellungen</h1><div class="sub">Deine Rolle: Kind. Das steht fest, weil diese Mappe als deine eigene Mappe angelegt ist.</div></div></div>
   ${KBS.panelHtml(esc)}
   <div class="panel"><div class="panel-h"><h3>Familienkontakte</h3>${AZ_ROWS?`<span class="chip ok">${AZ_ROWS.length} Kontakte</span>`:''}</div><div class="s">Die Eltern teilen eine Datei nur zum Lesen mit dir. Den Link aus der E-Mail von Microsoft hier einmal einfügen.</div>${AZ_ERR?`<div class="s" style="color:var(--bad)">${esc(AZ_ERR)}</div>`:''}
    <div class="addrow" style="margin-top:8px"><input type="url" id="kc-az" value="${esc(c.auszugLink||'')}" placeholder="Link zur Datei ${esc(AUSZUG_NAME())}" aria-label="Link zu den Familienkontakten"><button class="btn" data-act="kidLink">Laden</button></div></div>
   <div class="panel"><div class="panel-h"><h3>Vorschläge an die Eltern</h3>${c.geteilt?'<span class="chip ok">geteilt</span>':''}</div><div class="s">Deine Vorschläge stehen in einer eigenen Datei. Teile sie einmal lesend mit dem Konto der Eltern.</div>
    <div class="addrow" style="margin-top:8px"><input type="email" id="kc-el" value="${esc(c.eltern||'')}" placeholder="E-Mail des Eltern-Kontos" aria-label="E-Mail des Eltern-Kontos"><button class="btn" data-act="kidShare">${c.geteilt?'Erneut teilen':'Teilen'}</button></div></div>
   <div class="panel"><div class="rows"><div class="row"><div class="grow"><div class="t">Apple Kontakte</div><div class="s">Austausch mit deiner eigenen Apple ID, nur deine Mappe.</div></div><button class="btn sm" data-act="kidVcf">vCard holen</button></div></div></div></section>`};
}
// Einstellungen › Personen: Zugriff, Auszug und Vorschläge unter den Namen
{const _up=usersPanel;usersPanel=function(){if(REAL&&ROLE!=='eltern')return _up();if(REAL&&KBS.google)return _up()+accessPanel()+`<div class="panel"><div class="panel-h"><h3>Auszug und Vorschläge für ${esc(KID())}</h3><span class="chip">nur mit OneDrive</span></div><div class="s">Der Auszug der Familienkontakte und die Vorschläge zurück funktionieren nur, wenn eure Mappe in OneDrive liegt.</div></div>`;return _up()+accessPanel()+auszugPanel()+vorschlagPanel()}}
/* Sperre nach 15 Minuten ohne Eingabe (echte App) */
if(REAL){let last=Date.now();['pointerdown','keydown','touchstart'].forEach(e=>document.addEventListener(e,()=>{last=Date.now()},{passive:true}));
  ACT.kbUnlock=()=>{if(window.KB_TEST_TOKEN){document.getElementById('kbLock').remove();last=Date.now();return}KBS.flush().finally(()=>KBS.hooks.ACT.kbRelogin())};
  setInterval(()=>{if(Date.now()-last<15*60*1000||document.getElementById('kbLock'))return;KBS.flush();const d=document.createElement('div');d.id='kbLock';d.setAttribute('role','dialog');d.setAttribute('aria-modal','true');
    d.style.cssText='position:fixed;inset:0;z-index:100;background:var(--bg);display:grid;place-items:center;padding:24px';
    d.innerHTML='<div class="panel" style="max-width:380px;text-align:center"><h2 style="margin:0 0 8px">Gesperrt</h2><div class="s">Nach 15 Minuten ohne Eingabe sperrt sich die App. '+(KBS.google?'Zum Entsperren meldest du dich neu bei Google an.':'Zum Entsperren meldest du dich mit dem Passwort des Microsoft-Kontos an.')+'</div><div class="toolbar" style="justify-content:center;margin-top:12px"><button class="btn primary" data-act="kbUnlock">Entsperren</button></div></div>';document.body.appendChild(d)},30*1000)}
// Für die automatischen Tests (nur mit ?test=1 oder Test-Anmeldung): Zugriff auf Daten und vCard-Funktionen
<<<<<<< HEAD
if(/[?&]test=1\b/.test(location.search)||window.KB_TEST_TOKEN)window.KB_TEST_API={todSuche,todNachtrag,todIssues,eigenTod,ehrAlle,archiveIds,restoreIds,trashContacts,save,ablegen,raHolen,raTakeMany,archHits,kalTage,kalWahl,kalDiff,icsText,nextId,landPruef,landErk,landNorm,LAND_ISO,LAND_ALIAS,LAND_GEO,ORT_LAND,adrLandWahl,altNeuPruef,adrKleinAlt,PLZ_ORT,PLZ_ALLE,vNameSet,entZu,entAuto,amStueck,S:()=>S,U:()=>U,adrParts,adrCompose,adrPostSeg,tabAdr,famTable,datParse,datShow,tagForm:(o,t)=>tagForm(o,t),firmCheck:(o,q)=>firmCheck(o,q),auHits,toVcard,parseVcard,kidsFromNote,noteTidy,noteSuggest,noteVorschlag,nzDiff,nzOrig,noteIssues,noteCheck,nzJoin,takeItem,noteClean,nzVereinen,nzCtxRec,nzImport,nzTok,dateFind,mkVorg,famTake,adrLand,normAdrStr,postAnschrift,auRows,adrIssues,adrCheck,syncLegacy,edHH,edPerson,toHHDlg,volljCheck,elternVon,kinderVon,famRelRepair,famRelSync,hhRolleSet,minor,render,dupDlg,doMerge,auHits,ehrentage,ehrAll,anspracheIssues,quickRes,matchRec,hhAnrede,setOrgGrp,edSave,stFolgeDlg,editOrg,saveOrg,migrate12,isArch,kVisible,kFl,critOK,reachOK,filterHits,vglParse,vglRun,verzRows,absFuer,umsRows,hhNamenAdr,fpostAdr,hhVornamenAdr,wbRows,ohneName,auOrgRow};
=======
if(/[?&]test=1\b/.test(location.search)||window.KB_TEST_TOKEN)window.KB_TEST_API={mId,mergedRein,archiveIds,restoreIds,trashContacts,save,ablegen,raHolen,raTakeMany,archHits,kalTage,kalWahl,kalDiff,icsText,nextId,landPruef,landErk,landNorm,LAND_ISO,LAND_ALIAS,LAND_GEO,ORT_LAND,adrLandWahl,altNeuPruef,adrKleinAlt,PLZ_ORT,PLZ_ALLE,vNameSet,entZu,entAuto,amStueck,S:()=>S,U:()=>U,adrParts,adrCompose,adrPostSeg,tabAdr,famTable,datParse,datShow,tagForm:(o,t)=>tagForm(o,t),firmCheck:(o,q)=>firmCheck(o,q),auHits,toVcard,parseVcard,kidsFromNote,noteTidy,noteSuggest,noteVorschlag,nzDiff,nzOrig,noteIssues,noteCheck,nzJoin,takeItem,noteClean,nzVereinen,nzCtxRec,nzImport,nzTok,dateFind,mkVorg,famTake,adrLand,normAdrStr,postAnschrift,auRows,adrIssues,adrCheck,syncLegacy,edHH,edPerson,toHHDlg,volljCheck,elternVon,kinderVon,famRelRepair,famRelSync,hhRolleSet,minor,render,dupDlg,doMerge,auHits,ehrentage,ehrAll,anspracheIssues,quickRes,matchRec,hhAnrede,setOrgGrp,edSave,stFolgeDlg,editOrg,saveOrg,migrate12,isArch,kVisible,kFl,critOK,reachOK,filterHits,vglParse,vglRun,verzRows,absFuer,umsRows,hhNamenAdr,fpostAdr,hhVornamenAdr,wbRows,ohneName,auOrgRow};
>>>>>>> origin/main
