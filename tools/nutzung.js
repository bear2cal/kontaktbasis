/* ---------- Nutzungsprotokoll: welche Abläufe wie oft genutzt oder abgebrochen werden ----------
   Erfasst nur die Namen von Abläufen und Zähler, nie Kontaktdaten, Suchbegriffe, Namen oder Texte.
   Zählt im Gerät (kb-nutzung-v1) und schreibt die Zähler höchstens alle 30 Minuten mit einem ohnehin
   fälligen Speichern in das Blatt „Nutzung“ der Mappe: eine Zeile je Monat, Gerät und Ablauf.
   Daraus entsteht der Monatsbericht, den die monatliche Workflow-Prüfung auswertet.
   Wird von tools/build.py in die App eingesetzt (gleicher Gültigkeitsbereich wie tools/app-real.js). */
const NZ_KEY='kb-nutzung-v1',NZ_AUS='kb-nutzung-aus';
// Abläufe, die im Bericht einen lesbaren Namen bekommen. Alles andere erscheint mit seinem technischen Namen.
const NZ_NAME={wrStart:'Wochenrunde begonnen',wrDone:'Wochenrunde abgeschlossen',reviewDone:'Prüfung als erledigt markiert',
  importOpen:'Import geöffnet',eingImp:'Import aus dem Eingang',imDo:'Import übernommen',vcard:'vCard geöffnet',vcSave:'vCard gespeichert',
  vTake:'Vorschlag übernommen',vTakeAll:'Alle Vorschläge übernommen',vDrop:'Vorschlag verworfen',vDropAll:'Alle Vorschläge verworfen',
  safeAll:'Sichere Vorschläge gesammelt',safeAllDo:'Sichere Vorschläge übernommen',
  newAny:'Neu (Auswahl)',newPerson:'Neue Person',newFam:'Neuer Haushalt',newOrg:'Neue Organisation',quickNew:'Schnell erfassen',
  savePerson:'Person gespeichert',saveFam:'Haushalt gespeichert',saveOrg:'Organisation gespeichert',editPerson:'Person bearbeiten',editFam:'Haushalt bearbeiten',editOrg:'Organisation bearbeiten',
  dupOpen:'Dubletten geöffnet',dupMerge:'Dubletten zusammengeführt',dupIgnore:'Dublette ignoriert',kwDupCheck:'Dubletten-Suche Kontaktwege',
  export:'Export geöffnet',expFmt:'Exportformat gewählt',copyOut:'Export kopiert',xXlsx:'Excel-Export',appleExp:'Apple-Export geöffnet',appleExpDo:'Apple-Export erstellt',
  createAnlass:'Als Anlass vermerkt',auAnlassDo:'Anlass aus Auswertung',bulkOpen:'Sammeländerung geöffnet',bulkDo:'Sammeländerung ausgeführt',bulkUndo:'Sammeländerung rückgängig',
  loeschDlg:'Löschen geöffnet',loeschDo:'Gelöscht',delUndo:'Löschen rückgängig',bakNow:'Sicherung von Hand',bakDo:'Sicherung wiederhergestellt',bakExtern:'Kopie außerhalb OneDrive',
  adrCheck:'Adressen prüfen',firmPflege:'Organisationen ohne Webseite/Logo',firmCheck:'Organisationsdaten suchen',telDo:'Telefonnummern vereinheitlicht',
  bildDlg:'Bild ändern',cropOk:'Bild zugeschnitten',assignSave:'Organisation zugeordnet',tagSave:'Ehrentag gespeichert',kalDlg:'Kalenderdatei geöffnet',kalSave:'Kalenderdatei gespeichert',kidSave:'Eigener Kontakt gespeichert',
  gSugDo:'Gruppenvorschlag übernommen',gRenDo:'Gruppe umbenannt',gDelDo:'Gruppe gelöscht',kbFlush:'Speichern erneut versucht',confPick:'Gleichzeitige Änderung entschieden',kbReload:'Neu geladen'};
// Klicks ohne Aussagekraft für Abläufe
const NZ_IGN=new Set(['sel','unsel','unselA','nDrag','checked','flToggle','kdir','vMore','dMore','lMore','goMore','nToggle','ehrY','ehrM','themeSet','close','nzBericht','nzKopie','nzAus','nzAn']);
// Ein Dialog gilt als abgeschlossen, wenn darin so ein Knopf gedrückt wurde. Sonst zählt das Schließen als Abbruch.
const NZ_FERTIG=/(Do|Save|save|Ok|Take|TakeAll|Merge|Copy|copy|Xlsx|Done|Exp|Go)$|^(save|imDo|vTake|vDrop|confPick|dupIgnore|kbConnect)/;
const nzMonat=d=>(d||new Date()).toISOString().slice(0,7);
function nzLaden(){let o=null;try{o=JSON.parse(localStorage.getItem(NZ_KEY))}catch(e){}
  if(!o||!o.geraet)o={geraet:'G-'+Math.random().toString(36).slice(2,8).toUpperCase(),m:{}};
  return o}
let NZ=nzLaden(),nzOffen=null,nzFertig=false,nzSync=0;
const nzAn=()=>{try{return localStorage.getItem(NZ_AUS)!=='1'}catch(e){return true}};
function nzSpeichern(){try{const ms=Object.keys(NZ.m).sort();ms.slice(0,Math.max(0,ms.length-3)).forEach(k=>delete NZ.m[k]);localStorage.setItem(NZ_KEY,JSON.stringify(NZ))}catch(e){}}
function nzZaehl(ablauf,abbr){if(!nzAn()||!ablauf)return;const m=NZ.m[nzMonat()]||(NZ.m[nzMonat()]={});const z=m[ablauf]||(m[ablauf]=[0,0]);if(abbr)z[1]++;else z[0]++;nzSpeichern()}
const nzName=a=>NZ_NAME[a]||a;
// Klicks mitzählen (Erfassungsphase, damit es vor der eigentlichen Aktion passiert)
document.addEventListener('click',ev=>{const el=ev.target.closest&&ev.target.closest('[data-act]');if(!el||el.disabled)return;
  const a=el.dataset.act,d=el.dataset;const vorher=!!document.querySelector('.scrim');
  if(a==='close'&&vorher&&nzOffen&&!nzFertig){nzZaehl(nzOffen,true);nzOffen=null;return}
  if(NZ_IGN.has(a)||a==='go')return;
  // Reiter: welcher Reiter, nicht nur dass gewechselt wurde
  const reiter=/tab$/.test(a)&&(d.t||d.v||d.k);nzZaehl(reiter?'Reiter '+a.replace(/tab$/,'')+':'+reiter:a);
  if(vorher&&NZ_FERTIG.test(a))nzFertig=true;
  setTimeout(()=>{const jetzt=!!document.querySelector('.scrim');if(jetzt&&!vorher){nzOffen=a;nzFertig=false}if(!jetzt)nzOffen=null},0)},true);
// Mit Escape oder Tipp daneben geschlossen: ebenfalls Abbruch
document.addEventListener('keydown',ev=>{if(ev.key==='Escape'&&nzOffen&&!nzFertig&&document.querySelector('.scrim')){nzZaehl(nzOffen,true);nzOffen=null}},true);
document.addEventListener('click',ev=>{if(nzOffen&&!nzFertig&&ev.target.classList&&ev.target.classList.contains('scrim'))setTimeout(()=>{if(!document.querySelector('.scrim')&&nzOffen){nzZaehl(nzOffen,true);nzOffen=null}},0)},true);
let nzView='';window.addEventListener('hashchange',()=>{const v=location.hash.slice(1);if(v&&v!==nzView){nzView=v;nzZaehl('Ansicht '+v)}});
// Zeilen für das Blatt „Nutzung“: dieses Gerät schreibt nur seine eigenen Zeilen, daher keine Konflikte
function nzMerge(x){if(!x||!Array.isArray(x.nutz)||!nzAn())return;const wer=(KBS&&KBS.user)||U.user||'';
  Object.entries(NZ.m).forEach(([mon,abl])=>Object.entries(abl).forEach(([a,z])=>{const id=mon+'|'+NZ.geraet+'|'+a;let r=x.nutz.find(o=>o.id===id);
    if(!r){r={id,monat:mon+'-01',geraet:NZ.geraet,nutzer:wer,ablauf:a};x.nutz.push(r)}r.anzahl=z[0];r.abbr=z[1];r.nutzer=wer}))}
if(KBS&&KBS.schedule){const _sch=KBS.schedule;KBS.schedule=function(x){if(x&&Date.now()-nzSync>30*60e3){nzSync=Date.now();nzMerge(x)}return _sch.call(this,x)}}
// Zähler aller Geräte für einen Monat: Mappe plus noch nicht geschriebene Zähler dieses Geräts
function nzSumme(mon){const sum={},ger=new Set(),wer=new Set();
  (S.nutz||[]).filter(r=>String(r.monat).slice(0,7)===mon&&r.geraet!==NZ.geraet).forEach(r=>{const z=sum[r.ablauf]||(sum[r.ablauf]=[0,0]);z[0]+=+r.anzahl||0;z[1]+=+r.abbr||0;ger.add(r.geraet);if(r.nutzer)wer.add(r.nutzer)});
  const eig=NZ.m[mon];if(eig&&Object.keys(eig).length){ger.add(NZ.geraet);if(U.user)wer.add(U.user);Object.entries(eig).forEach(([a,z])=>{const s=sum[a]||(sum[a]=[0,0]);s[0]+=z[0];s[1]+=z[1]})}
  return {sum,geraete:ger.size,nutzer:wer.size}}
const nzTage=d=>d?Math.round((Date.now()-new Date(d))/864e5):null;
function nzBericht(mon){const {sum,geraete,nutzer}=nzSumme(mon);const rows=Object.entries(sum).sort((a,b)=>b[1][0]-a[1][0]);
  const kern=['wrStart','wrDone','importOpen','imDo','vTake','vDrop','dupOpen','dupMerge','export','createAnlass','bakNow','newAny','savePerson','bulkDo','adrCheck','firmPflege'];
  const nie=kern.filter(k=>!sum[k]||!sum[k][0]).map(k=>NZ_NAME[k]||k);
  const offen=(S.vorg||[]).filter(v=>v.status==='offen');const alt=offen.filter(v=>nzTage(v.datum)>14).length;
  const logM=(S.log||[]).filter(l=>String(l.ts).slice(0,7)===mon).length;
  const n=(S.per||[]).length+(S.fam||[]).length+(S.org||[]).length;
  const L=[];L.push('# ABC Kontakte · Nutzungsbericht '+mon,'','Erstellt am '+new Date().toISOString().slice(0,10)+' mit App-Version '+(window.KB_BUILD||'Demo')+'. Enthält nur Zähler, keine Kontaktdaten.','',
    '## Rahmen','',`- Geräte mit Nutzung: ${geraete}, Nutzer: ${nutzer}`,`- Kontakte gesamt (Personen, Haushalte, Organisationen): ${n}`,
    `- Offene Vorgänge im Eingang: ${offen.length}, davon älter als 14 Tage: ${alt}`,`- Änderungen laut Protokoll in diesem Monat: ${logM}`,
    `- Tage seit letzter Wochenrunde: ${nzTage(S.wrLast||S.lastReview)??'–'}, seit letzter Sicherung: ${nzTage(S.backupPlan&&S.backupPlan.last)??'–'}`,'',
    '## Abläufe','','| Ablauf | technischer Name | genutzt | abgebrochen | Abbruchquote |','|---|---|---:|---:|---:|');
  rows.forEach(([a,z])=>L.push(`| ${nzName(a)} | ${a} | ${z[0]} | ${z[1]} | ${z[1]?Math.round(100*z[1]/(z[0]+z[1]))+' %':'–'} |`));
  L.push('','## Kernabläufe ohne Nutzung in diesem Monat','',nie.length?nie.map(x=>'- '+x).join('\n'):'- keine','',
    '## Hinweise für die Prüfung','','Abbruch heißt: ein Dialog wurde geöffnet und ohne Speichern oder Übernehmen geschlossen. „Ansicht …“ zählt Seitenwechsel, „Reiter …“ Reiterwechsel.');
  return L.join('\n')+'\n'}
function nzVormonat(){const d=new Date();d.setDate(1);d.setMonth(d.getMonth()-1);return nzMonat(d)}
function nzPanel(){const mon=nzMonat(),{sum}=nzSumme(mon);const top=Object.entries(sum).sort((a,b)=>b[1][0]-a[1][0]).slice(0,6);const an=nzAn();
  return `<div class="panel" id="nzPanel"><div class="panel-h"><h3>Nutzung der Abläufe</h3><span class="chip ${an?'ok':''}">${an?'wird gezählt':'aus'}</span></div>
   <div class="s">Zählt nur, welche Abläufe wie oft genutzt oder abgebrochen werden. Keine Namen, keine Kontaktdaten, keine Suchbegriffe. Gespeichert im Blatt „Nutzung“ der Mappe. Daraus entsteht einmal im Monat ein Bericht, den du zur Workflow-Prüfung hochlädst.</div>
   ${top.length?`<div class="rows">${top.map(([a,z])=>`<div class="row"><div class="grow"><div class="t">${esc(nzName(a))}</div></div><span class="chip">${z[0]}×${z[1]?' · '+z[1]+' abgebrochen':''}</span></div>`).join('')}</div>`:'<div class="s muted">In diesem Monat noch nichts gezählt.</div>'}
   <div class="toolbar end"><button class="btn" data-act="${an?'nzAus':'nzAn'}">${an?'Nicht mehr zählen':'Wieder zählen'}</button><button class="btn" data-act="nzKopie" data-m="${nzVormonat()}">Bericht kopieren</button><button class="btn primary" data-act="nzBericht" data-m="${nzVormonat()}">Monatsbericht ${nzVormonat()} laden</button></div></div>`}
window.KB_NUTZUNG={panelHtml:()=>nzPanel()};
ACT.nzBericht=d=>{if(KBS&&KBS.mode==='graph'&&S.nutz){nzMerge(S);save()}const t=nzBericht(d.m||nzVormonat());const a=document.createElement('a');a.href=URL.createObjectURL(new Blob([t],{type:'text/markdown'}));a.download='ABC-Kontakte-Nutzung-'+(d.m||nzVormonat())+'.md';document.body.appendChild(a);a.click();setTimeout(()=>{URL.revokeObjectURL(a.href);a.remove()},500);toast('Bericht geladen: bitte im Projekt hochladen')};
ACT.nzKopie=d=>{const t=nzBericht(d.m||nzVormonat());(navigator.clipboard?navigator.clipboard.writeText(t):Promise.reject()).then(()=>toast('Bericht kopiert'),()=>toast('Kopieren nicht möglich, bitte „laden“ nutzen'))};
ACT.nzAus=()=>{try{localStorage.setItem(NZ_AUS,'1')}catch(e){}toast('Nutzung wird auf diesem Gerät nicht mehr gezählt');render()};
ACT.nzAn=()=>{try{localStorage.removeItem(NZ_AUS)}catch(e){}toast('Nutzung wird wieder gezählt');render()};
if(/[?&]test=1\b/.test(location.search)||window.KB_TEST_TOKEN)window.KB_TEST_NUTZUNG={NZ:()=>NZ,bericht:nzBericht,merge:nzMerge,monat:nzMonat};
