/*V15-START*/
/* ---------- V15: nur Gruppen, Person und Haushalt klar getrennt, eine Bearbeitungsseite wie in Apple Kontakte, einfache Filter ---------- */
const grpOf=p=>(p&&p.kreise||[]).filter(Boolean);
const setGrp=(p,g)=>{p.kreise=[...new Set(g.filter(Boolean))];p.kategorie=p.kreise[0]||''};
const hhOthers=p=>{const f=p&&F(p.famId);return f?members(f).filter(x=>x.id!==p.id):[]};
const isHH=f=>!!f&&members(f).length>1;
const grpChips=p=>grpOf(p).map(g=>`<span class="chip acc">${esc(g)}</span>`).join('');
// eine vorhandene eigene Bezeichnung (z. B. aus Apple) bleibt wählbar und geht beim Speichern nicht verloren
const optList=(arr,cur)=>(cur&&!arr.includes(cur)?[...arr,cur]:arr).map(o=>`<option ${o===cur?'selected':''}>${esc(o)}</option>`).join('');
const EDK={
  tel:{t:'Telefon',add:'Telefonnummer',arts:['Mobil','Telefon','Fax'],ph:'+49 …'},
  mail:{t:'E-Mail',add:'E-Mail-Adresse',arts:['E-Mail'],ph:'name@beispiel.de'},
  adr:{t:'Adresse',add:'Adresse',arts:['Adresse'],ph:'Straße Nr., PLZ Ort'},
  web:{t:'Webseite, Social Media, Messenger',add:'Webseite oder Profil',arts:['Web','Social Media','Messenger'],ph:'Link oder @name'}
};
const kindOf=art=>art==='E-Mail'?'mail':art==='Adresse'?'adr':/^(Mobil|Telefon|Fax)$/.test(art)?'tel':'web';
function edRow(kind,k,hh){k=k||{};const d=EDK[kind];const typ=k.typ||(kind==='web'?'privat':'privat');
  return `<div class="ed-row" data-id="${k.id||''}">
   ${d.arts.length>1?`<select class="ed-art" aria-label="Art">${optList(d.arts,k.art||d.arts[0])}</select>`:`<input type="hidden" class="ed-art" value="${d.arts[0]}">`}
   <select class="ed-typ" aria-label="Typ">${optList(KW_TYP,typ)}</select>
   ${kind==='web'?`<select class="ed-dienst" aria-label="Dienst"><option value="">Dienst</option>${optList([...DIENSTE['Social Media'],...DIENSTE.Messenger],k.dienst||'')}</select>`:''}
   <input type="text" class="ed-wert" value="${esc(k.wert||'')}" placeholder="${d.ph}" aria-label="${d.t}">
   ${kind==='mail'?`<label class="ed-chk" title="für die Kontaktaufnahme und Exporte"><input type="radio" name="ed-prim-${hh?'F':'P'}" class="ed-prim" ${k.bev?'checked':''}> primär</label>`:''}
   ${hh?`<span class="chip" title="gilt für alle im Haushalt">Haushalt</span>`:''}
   <button type="button" class="btn ghost sm" data-act="edDel" aria-label="Entfernen">✕</button></div>`}
function edSec(kind,rows,note){const d=EDK[kind];return `<fieldset class="ed-sec" data-kind="${kind}"><legend>${d.t}</legend><div class="ed-rows">${rows.join('')}</div>${note?`<div class="s muted">${note}</div>`:''}<button type="button" class="btn ghost sm" data-act="edAdd" data-k="${kind}">+ ${d.add}</button></fieldset>`}
const tagRow=t=>{t=t||{};return `<div class="ed-row" data-id="${t.id||''}"><select class="ed-tart" aria-label="Art">${optList(TAG_ART,t.art||'Namenstag')}</select><input type="text" class="ed-tlabel" value="${esc(t.label||'')}" placeholder="Bezeichnung (optional)"><input type="date" class="ed-tdat" value="${t.datum?(t.ohneJahr?'2000'+t.datum.slice(4):t.datum):''}" aria-label="Datum"><label class="ed-chk"><input type="checkbox" class="ed-toj" ${t.ohneJahr?'checked':''}> ohne Jahr</label><button type="button" class="btn ghost sm" data-act="edDel" aria-label="Entfernen">✕</button></div>`};
const relRow=r=>{r=r||{};return `<div class="ed-row"><select class="ed-rl" aria-label="Beziehung">${optList(REL_ART,r.label||'Partner/in')}</select><input type="text" class="ed-rn" list="ed-pers" value="${esc(r.ref?ownerName(r.ref):r.name||'')}" placeholder="Name"><button type="button" class="btn ghost sm" data-act="edDel" aria-label="Entfernen">✕</button></div>`};
function edPerson(id,famPre){
  const p=id?P(id):{id:'',anrede:'',titel:'',vorname:'',nachname:'',suffix:'',spitzname:'',geburtsname:'',phonVor:'',phonNach:'',orgId:'',abteilung:'',funktion:'',geburtstag:'',gebOJ:false,status:'aktiv',notiz:'',kreise:[],tage:[],rel:[],famId:famPre||''};
  const own=id?activeKw(id):[];const f=id&&F(p.famId);const fk=f?activeKw(f.id):[];
  const by=(list,kind)=>list.filter(k=>kindOf(k.art)===kind).sort((a,b)=>(b.bev-a.bev));
  const others=hhOthers(p);
  const hhOpts=S.fam.filter(x=>x.id!==p.famId||isHH(x)).filter(x=>members(x).length>(x.id===p.famId?1:0)).sort((a,b)=>a.name.localeCompare(b.name,'de'));
  const curHH=id?(isHH(f)?p.famId:''):(famPre||'');
  const inp=(k,l,ph)=>`<label class="ed-f"><span>${l}</span><input type="text" id="e-${k}" value="${esc(p[k]||'')}" ${ph?`placeholder="${ph}"`:''}></label>`;
  const org=p.orgId&&O(p.orgId);
  const body=`<div class="ed">
   <div class="ed-kind"><span class="chip acc">Person</span><span class="s muted">Ein einzelner Mensch. Wer zusammen wohnt, teilt sich unten einen Haushalt mit gemeinsamer Postadresse.</span></div>
   <fieldset class="ed-sec"><legend>Name</legend><div class="ed-grid">
    <label class="ed-f"><span>Anrede</span><select id="e-anrede">${optList(['','Frau','Herr','Divers'],p.anrede||'')}</select></label>${inp('titel','Titel','Dr.')}
    ${inp('vorname','Vorname')}${inp('nachname','Nachname')}${inp('suffix','Namenszusatz','jun.')}${inp('spitzname','Spitzname')}
    ${inp('geburtsname','Geburtsname')}${inp('phonVor','Vorname (Aussprache)')}${inp('phonNach','Nachname (Aussprache)')}</div></fieldset>
   <fieldset class="ed-sec"><legend>Firma</legend><div class="ed-grid">
    <label class="ed-f"><span>Firma</span><input type="text" id="e-firma" list="ed-orgs" value="${esc(org?org.name:(p.firma||''))}" placeholder="leer lassen, wenn privat"></label><label class="ed-chk" style="grid-column:1/-1"><input type="checkbox" id="e-orgneu"> auch als Firmenkontakt anlegen, falls es die Firma noch nicht gibt</label>${inp('abteilung','Abteilung')}${inp('funktion','Funktion','z. B. Projektleiterin')}</div></fieldset>
   ${edSec('tel',by(own,'tel').map(k=>edRow('tel',k)).concat(by(fk,'tel').map(k=>edRow('tel',k,true))))}
   ${edSec('mail',by(own,'mail').map(k=>edRow('mail',k)).concat(by(fk,'mail').map(k=>edRow('mail',k,true))),'„primär“ ist die E-Mail für Kontaktaufnahme und Exporte. Ohne Auswahl gilt die erste.')}
   ${edSec('adr',by(fk,'adr').map(k=>edRow('adr',k,true)).concat(by(own,'adr').map(k=>edRow('adr',k))),others.length?'Die private Adresse gilt für den ganzen Haushalt, also auch für '+esc(others.map(pname).join(', '))+'.':'Private Adresse: gilt für den Haushalt. Geschäftliche Adressen gehören nur zur Person.')}
   ${edSec('web',by(own,'web').map(k=>edRow('web',k)))}
   <fieldset class="ed-sec"><legend>Geburtstag und Ehrentage</legend><div class="ed-grid">
    <label class="ed-f"><span>Geburtstag</span><input type="date" id="e-geb" value="${p.geburtstag?(p.gebOJ?'2000'+p.geburtstag.slice(4):p.geburtstag):''}"></label>
    <label class="ed-chk" style="align-self:end"><input type="checkbox" id="e-geboj" ${p.gebOJ?'checked':''}> Jahr unbekannt</label></div>
    <div class="ed-rows" data-list="tage">${(p.tage||[]).map(tagRow).join('')}</div><button type="button" class="btn ghost sm" data-act="edAdd" data-k="tag">+ Ehrentag</button></fieldset>
   <fieldset class="ed-sec"><legend>Verwandte und Beziehungen</legend><div class="ed-rows" data-list="rel">${(p.rel||[]).map(relRow).join('')}</div><button type="button" class="btn ghost sm" data-act="edAdd" data-k="rel">+ Beziehung</button></fieldset>
   <fieldset class="ed-sec"><legend>Gruppen</legend><div class="ed-grp">${S.kats.map(g=>`<label class="ed-chk"><input type="checkbox" class="ed-g" value="${esc(g)}" ${grpOf(p).includes(g)?'checked':''}> ${esc(g)}</label>`).join('')}<input type="text" id="e-gneu" placeholder="neue Gruppe"></div></fieldset>
   <fieldset class="ed-sec"><legend>Haushalt</legend>
    <label class="ed-f"><span>Wohnt zusammen mit</span><select id="e-hh"><option value="">niemandem aus ABC Kontakte (eigener Haushalt)</option>${hhOpts.map(x=>`<option value="${x.id}" ${x.id===curHH?'selected':''}>${esc(fname(x))}: ${esc(members(x).filter(m=>m.id!==p.id).map(pname).join(', '))}</option>`).join('')}</select></label>
    <div class="s muted">Ein Haushalt bündelt Personen mit gemeinsamer Postadresse, zum Beispiel für Weihnachtskarten an die ganze Familie.</div></fieldset>
   <fieldset class="ed-sec"><legend>Sonstiges</legend><div class="ed-grid">
    <label class="ed-f"><span>Status</span><select id="e-status">${optList(STATUS,p.status||'aktiv')}</select></label>${inp('beziehung','Wie wir uns kennen','z. B. Studienfreundin')}</div>
    <label class="ed-f"><span>Notiz</span><textarea id="e-notiz" rows="3">${esc(p.notiz||'')}</textarea></label></fieldset>
   <datalist id="ed-orgs">${S.org.map(o=>`<option value="${esc(o.name)}">`).join('')}</datalist>
   <datalist id="ed-pers">${S.per.filter(x=>x.id!==p.id).map(x=>`<option value="${esc(pname(x))}">`).join('')}</datalist></div>`;
  U.edShown=[...own,...fk].map(k=>k.id);
  modal(id?'Person bearbeiten':'Person anlegen',body,`<button class="btn" data-act="close">Abbrechen</button><button class="btn primary" data-act="edSave" data-id="${id||''}">Speichern</button>`);
  const m=document.querySelector('.modal');if(m)m.classList.add('wide');
}
function edRead(sel){return [...document.querySelectorAll(sel+' .ed-row')].map(r=>({id:r.dataset.id||'',art:(r.querySelector('.ed-art')||{}).value,typ:(r.querySelector('.ed-typ')||{}).value,dienst:(r.querySelector('.ed-dienst')||{}).value||'',wert:((r.querySelector('.ed-wert')||{}).value||'').trim(),prim:!!(r.querySelector('.ed-prim')||{}).checked}))}
// Kontaktwege abgleichen: geänderter Wert -> alter ins Archiv, entfernter -> Archiv, neuer -> anlegen. Reihenfolge bestimmt "bevorzugt".
function edApplyKw(name,rows,existing,ownerOf){let n=0;const keep=new Set();const order=[];
  rows.forEach(r=>{if(!r.wert)return;const k=r.id&&existing.find(x=>x.id===r.id);const owner=ownerOf(r,k);
    if(k){keep.add(k.id);
      if(k.wert!==r.wert||k.owner!==owner||k.art!==r.art){k.status='archiviert';k.bis=T;const nk=addKw(owner,r.art,r.typ,r.wert,{dienst:r.dienst});k.bev=false;nk._prim=r.prim;order.push(nk);log(name+': '+k.art+' '+k.wert+' → '+r.wert+' (alter Wert archiviert)');n++}
      else{const ch=[];if(k.typ!==r.typ){k.typ=r.typ;ch.push(r.typ)}if((k.dienst||'')!==r.dienst){k.dienst=r.dienst;ch.push(r.dienst||'ohne Dienst')}
        if(ch.length){log(name+': '+k.art+' '+k.wert+' jetzt '+ch.join(', '));n++}k._prim=r.prim;order.push(k)}}
    else{const nk=addKw(owner,r.art,r.typ,r.wert,{dienst:/Social|Messenger/.test(r.art)?r.dienst:''});nk._prim=r.prim;order.push(nk);log(name+': '+r.art+' '+r.typ+' '+r.wert+' hinzugefügt');n++}});
  existing.forEach(k=>{if(!keep.has(k.id)&&k.status==='aktiv'){k.status='archiviert';k.bis=T;k.bev=false;log(name+': '+k.art+' '+k.wert+' entfernt (im Archiv)');n++}});
  // primär: die angekreuzte E-Mail, sonst die erste je Art
  const grp=new Map();order.forEach(k=>{const g=k.owner+'|'+k.art;if(!grp.has(g))grp.set(g,[]);grp.get(g).push(k)});
  grp.forEach(l=>{const c=l.find(k=>k._prim)||l[0];l.forEach(k=>{const b=k===c;if(k.bev!==b){n++;if(b&&k.art==='E-Mail'&&l.length>1&&!k.bev&&k.id)log(name+': '+k.wert+' ist jetzt die primäre E-Mail');k.bev=b}delete k._prim})});
  return n}
function newHousehold(p,name){const f={id:nextId(S.fam,'F-',3),name:name||p.nachname||p.vorname,eltern:p.vorname||'',briefanrede:'',strasse:'',plz:'',ort:'',land:'Deutschland',email:'',festnetz:'',hochzeitstag:''};S.fam.push(f);return f}
// Leeren Haushalt auflösen: alte Werte bleiben im Archiv der Person
function dropEmptyHH(fid,p){const f=F(fid);if(!f||members(f).length)return;S.kw.filter(k=>k.owner===fid).forEach(k=>{if(k.status==='aktiv'){k.status='archiviert';k.bis=T;k.bev=false}k.owner=p.id});S.teil.forEach(t=>{if(t.typ==='F'&&t.id===fid){t.typ='P';t.id=p.id}});S.fam=S.fam.filter(x=>x.id!==fid)}
function moveToHH(p,fid,why){const old=p.famId;if(old===fid)return false;
  if(!fid){if(!isHH(F(old)))return false;const f=newHousehold(p);p.famId=f.id;log(pname(p)+' wohnt jetzt in einem eigenen Haushalt'+(why?' ('+why+')':''));return true}
  p.famId=fid;const oldF=F(old);if(oldF&&!members(oldF).length){S.kw.filter(k=>k.owner===old&&k.status==='aktiv'&&k.art==='Adresse').forEach(k=>{k.status='archiviert';k.bis=T;k.bev=false});dropEmptyHH(old,p)}
  log(pname(p)+' gehört jetzt zum Haushalt '+fname(F(fid))+(why?' ('+why+')':''));return true}
function edSave(id){
  const g=x=>{const e=$('#e-'+x);return e?e.value.trim():''};
  const v={anrede:g('anrede'),titel:g('titel'),vorname:g('vorname'),nachname:g('nachname'),suffix:g('suffix'),spitzname:g('spitzname'),geburtsname:g('geburtsname'),phonVor:g('phonVor'),phonNach:g('phonNach'),abteilung:g('abteilung'),funktion:g('funktion'),status:g('status'),beziehung:g('beziehung'),notiz:($('#e-notiz')||{}).value||''};
  if(!v.vorname&&!v.nachname){toast('Bitte Vor- oder Nachnamen eintragen');return}
  const gd=g('geb'),oj=!!($('#e-geboj')||{}).checked;v.geburtstag=gd?(oj?'1900'+gd.slice(4):gd):'';v.gebOJ=!!(gd&&oj);
  const firma=g('firma');let orgId='';v.firma='';if(firma){let o=S.org.find(o=>o.name.toLowerCase()===firma.toLowerCase());if(!o&&!($('#e-orgneu')||{}).checked){v.firma=firma}else if(!o){o={id:nextId(S.org,'O-',3),name:firma,rechtsform:(firma.match(/(GmbH|AG|SE|KG|e\.\s?V\.|UG|eG)$/)||[''])[0],branche:'',kategorie:'',status:'aktiv',notiz:''};S.org.push(o);log('Firma „'+firma+'“ angelegt')}if(o)orgId=o.id}v.orgId=orgId;
  const grp=[...document.querySelectorAll('.ed-g:checked')].map(x=>x.value);const gneu=g('gneu');if(gneu){if(!S.kats.includes(gneu))S.kats.push(gneu);grp.push(gneu)}
  const tage=[...document.querySelectorAll('[data-list="tage"] .ed-row')].map(r=>{const d=r.querySelector('.ed-tdat').value;const oj2=r.querySelector('.ed-toj').checked;return d?{id:r.dataset.id||('t'+Date.now().toString(36)+Math.random().toString(36).slice(2,5)),art:r.querySelector('.ed-tart').value,label:r.querySelector('.ed-tlabel').value.trim(),datum:oj2?'1900'+d.slice(4):d,ohneJahr:oj2}:null}).filter(Boolean);
  const rel=[...document.querySelectorAll('[data-list="rel"] .ed-row')].map(r=>{const nm=r.querySelector('.ed-rn').value.trim();if(!nm)return null;const hit=S.per.find(x=>x.id!==id&&pname(x).toLowerCase()===nm.toLowerCase());return hit?{label:r.querySelector('.ed-rl').value,ref:hit.id}:{label:r.querySelector('.ed-rl').value,name:nm}}).filter(Boolean);
  const hh=($('#e-hh')||{}).value||'';
  const rows=[...edRead('.ed-sec[data-kind="tel"]'),...edRead('.ed-sec[data-kind="mail"]'),...edRead('.ed-sec[data-kind="adr"]'),...edRead('.ed-sec[data-kind="web"]')];
  let p,isNew=!id;
  if(isNew){
    if(!U.dupOk){const dupV=Object.assign({},v);const snap=document.querySelector('.modal-b').innerHTML;const vals=[...document.querySelectorAll('.modal-b input,.modal-b select,.modal-b textarea')].map(e=>e.type==='checkbox'?e.checked:e.value);
      const hit=S.per.find(x=>pname(x).toLowerCase()===(v.vorname+' '+v.nachname).trim().toLowerCase());
      if(hit){modal('Gibt es die Person schon?',`<div><b>${esc(pname(hit))}</b> steht schon in ABC Kontakte${F(hit.famId)&&F(hit.famId).ort?' ('+esc(F(hit.famId).ort)+')':''}.</div>`,`<button class="btn" data-act="openRef" data-id="${hit.id}">Vorhandene öffnen</button><button class="btn primary" data-act="edDupGo">Trotzdem neu anlegen</button>`);U.edPending={snap,vals};return}}
    U.dupOk=false;
    p={id:nextId(S.per,'P-',3),famId:'',email:'',mobil:'',geprueft:T,letzter:'',angelegt:T,kreise:[],tage:[],rel:[]};Object.assign(p,v);setGrp(p,grp);p.tage=tage;p.rel=rel;
    if(hh&&F(hh))p.famId=hh;else p.famId=newHousehold(p).id;S.per.push(p);log(pname(p)+' als neue Person angelegt');
  }else{
    p=P(id);const defs=[['anrede','Anrede'],['titel','Titel'],['vorname','Vorname'],['nachname','Nachname'],['suffix','Namenszusatz'],['spitzname','Spitzname'],['geburtsname','Geburtsname'],['phonVor','Vorname (Aussprache)'],['phonNach','Nachname (Aussprache)'],['abteilung','Abteilung'],['funktion','Funktion'],['status','Status'],['beziehung','Wie wir uns kennen'],['notiz','Notiz'],['geburtstag','Geburtstag'],['orgId','Firmenkontakt'],['firma','Firma']];
    const old=pname(p);diffLog(old,defs,p,v);Object.assign(p,v);
    const og=grpOf(p).join(', ');setGrp(p,grp);if(og!==grpOf(p).join(', '))log(pname(p)+': Gruppen '+(og||'keine')+' → '+(grpOf(p).join(', ')||'keine'));
    if(JSON.stringify(p.tage||[])!==JSON.stringify(tage)){p.tage=tage;log(pname(p)+': Ehrentage geändert')}
    if(JSON.stringify(p.rel||[])!==JSON.stringify(rel)){p.rel=rel;log(pname(p)+': Beziehungen geändert')}
    p.geprueft=T}
  const fid=p.famId;const shown=new Set(U.edShown||[]);const existing=S.kw.filter(k=>k.status==='aktiv'&&shown.has(k.id));
  edApplyKw(pname(p),rows,existing,(r,k)=>{if(r.art==='Adresse')return r.typ==='privat'?fid:p.id;if(k&&k.owner===fid&&r.art===k.art&&r.typ===k.typ)return fid;return p.id});
  if(!isNew)moveToHH(p,hh,'');
  syncLegacy();save();closeModal();U.kmode='P';U.sel=p.id;U.view='kontakte';render();toast(isNew?'Person angelegt':'Gespeichert')}
function edHH(id){
  const f=id?F(id):{id:'',name:'',eltern:'',briefanrede:'',land:'Deutschland',hochzeitstag:''};const fk=id?activeKw(id):[];const ms=id?members(f):[];
  const inp=(k,l,ph)=>`<label class="ed-f"><span>${l}</span><input type="text" id="h-${k}" value="${esc(f[k]||'')}" ${ph?`placeholder="${ph}"`:''}></label>`;
  const by=kind=>fk.filter(k=>kindOf(k.art)===kind).sort((a,b)=>(b.bev-a.bev)).map(k=>edRow(kind,k));
  const body=`<div class="ed">
   <div class="ed-kind"><span class="chip gold">Haushalt</span><span class="s muted">Mehrere Personen, die zusammen wohnen: gemeinsame Postadresse, Festnetz und Hochzeitstag. Für Karten und Einladungen an alle zusammen.</span></div>
   <fieldset class="ed-sec"><legend>Haushalt</legend><div class="ed-grid">${inp('name','Familienname')}${inp('eltern','Vornamen (z. B. der Eltern)','Anna und Bernd')}${inp('briefanrede','Ansprache (leer: automatisch)','Hallo Anna und Bernd')}${inp('land','Land')}
    <label class="ed-f"><span>Hochzeitstag</span><input type="date" id="h-hochzeitstag" value="${esc(f.hochzeitstag||'')}"></label></div></fieldset>
   ${edSec('adr',by('adr'))}${edSec('tel',by('tel'))}${edSec('mail',by('mail'))}${edSec('web',by('web'))}
   <fieldset class="ed-sec"><legend>Wer wohnt hier</legend><div class="ed-rows" data-list="mem">${ms.map(p=>`<div class="ed-row" data-pid="${p.id}"><span class="grow">${esc(pname(p))}</span><button type="button" class="btn ghost sm" data-act="edDel" aria-label="Aus dem Haushalt nehmen">✕</button></div>`).join('')}</div>
    <label class="ed-f"><span>Person hinzufügen</span><select id="h-add"><option value="">…</option>${S.per.filter(p=>p.famId!==f.id).sort((a,b)=>a.nachname.localeCompare(b.nachname,'de')).map(p=>`<option value="${p.id}">${esc(pname(p))}${isHH(F(p.famId))?' (jetzt bei '+esc(fname(F(p.famId)))+')':''}</option>`).join('')}</select></label>
    <div class="s muted">Wer hinzukommt, übernimmt die Adresse dieses Haushalts. Wer herausgenommen wird, bekommt einen eigenen Haushalt.</div></fieldset>
   <fieldset class="ed-sec"><legend>Notiz</legend><label class="ed-f"><span class="sr-only">Notiz</span><textarea id="h-notiz" rows="3">${esc(f.notiz||'')}</textarea></label></fieldset></div>`;
  U.edShown=fk.map(k=>k.id);
  modal(id?'Haushalt bearbeiten':'Haushalt anlegen',body,`<button class="btn" data-act="close">Abbrechen</button><button class="btn primary" data-act="edHHSave" data-id="${id||''}">Speichern</button>`);
  const m=document.querySelector('.modal');if(m)m.classList.add('wide');
}
function edHHSave(id){
  const g=x=>{const e=$('#h-'+x);return e?e.value.trim():''};const v={name:g('name'),eltern:g('eltern'),briefanrede:g('briefanrede'),land:g('land')||'Deutschland',hochzeitstag:g('hochzeitstag'),notiz:g('notiz')};
  if(!v.name){toast('Bitte einen Familiennamen eintragen');return}
  let f;if(id){f=F(id);diffLog(fname(f),[['name','Familienname'],['eltern','Vornamen'],['briefanrede','Briefanrede'],['land','Land'],['hochzeitstag','Hochzeitstag'],['notiz','Notiz']],f,v);Object.assign(f,v)}
  else{f={id:nextId(S.fam,'F-',3),strasse:'',plz:'',ort:'',email:'',festnetz:'',...v};S.fam.push(f);log(fname(f)+' als Haushalt angelegt')}
  const keepIds=new Set([...document.querySelectorAll('[data-list="mem"] .ed-row')].map(r=>r.dataset.pid));
  members(f).forEach(p=>{if(!keepIds.has(p.id)){const nf=newHousehold(p);p.famId=nf.id;log(pname(p)+' aus '+fname(f)+' herausgenommen, jetzt eigener Haushalt')}});
  const add=g('add');if(add){const p=P(add);moveToHH(p,f.id,'')}
  const rows=[...edRead('.ed-sec[data-kind="adr"]'),...edRead('.ed-sec[data-kind="tel"]'),...edRead('.ed-sec[data-kind="mail"]'),...edRead('.ed-sec[data-kind="web"]')];
  const shown=new Set(U.edShown||[]);edApplyKw(fname(f),rows,S.kw.filter(k=>k.status==='aktiv'&&shown.has(k.id)),()=>f.id);
  syncLegacy();save();closeModal();U.kmode='F';U.sel=f.id;U.view='kontakte';render();toast(id?'Gespeichert':'Haushalt angelegt')}
// Anzeige: eine Karte mit allen Angaben, wie in Apple Kontakte
// Kontaktweg als Link: Mail, Anruf, Google Maps, Webseite, Profil
function kwHref(k){const w=String(k.wert||'').trim();if(!w)return '';const d=(k.dienst||'').toLowerCase();
  if(k.art==='E-Mail')return 'mailto:'+w;
  if(k.art==='Mobil'||k.art==='Telefon')return 'tel:'+w.replace(/[^\d+]/g,'');
  if(k.art==='Adresse')return 'https://www.google.com/maps/search/?api=1&query='+encodeURIComponent(w.replace(/\n/g,', '));
  const url=/^https?:\/\//i.test(w)?w:/^(www\.)?[a-z0-9-]+(\.[a-z0-9-]+)+\/?/i.test(w)&&!/^@/.test(w)&&!(d==='bluesky'&&!w.includes('/'))?'https://'+w:'';
  if(k.art==='Web')return url||'https://'+w;
  if(url)return url;
  const h=w.replace(/^@/,'');const e=encodeURIComponent;
  if(k.art==='Social Media'){
    if(d==='mastodon'){const m=h.match(/^([^@]+)@(.+)$/);return m?'https://'+m[2]+'/@'+e(m[1]):''}
    const base={instagram:'https://www.instagram.com/',facebook:'https://www.facebook.com/',linkedin:'https://www.linkedin.com/in/',xing:'https://www.xing.com/profile/',x:'https://x.com/',twitter:'https://x.com/',bluesky:'https://bsky.app/profile/',threads:'https://www.threads.net/@',tiktok:'https://www.tiktok.com/@',youtube:'https://www.youtube.com/@',flickr:'https://www.flickr.com/people/'}[d];
    return base?base+e(h):''}
  if(k.art==='Messenger'){const n=w.replace(/[^\d+]/g,'');
    if(d==='whatsapp'&&n.length>6)return 'https://wa.me/'+n.replace(/^\+/,'').replace(/^00/,'');
    if(d==='telegram')return 'https://t.me/'+e(h);
    if(d==='signal'&&n.length>6)return 'https://signal.me/#p/'+(n.startsWith('+')?n:'+'+n.replace(/^00/,''))}
  return ''}
function kwVal(k){const h=kwHref(k);const ext=/^https?:/.test(h);const v=esc(k.wert);
  return (k.dienst?'<b>'+esc(k.dienst)+'</b> · ':'')+(h?`<a href="${esc(h)}"${ext?' target="_blank" rel="noopener"':''} title="${k.art==='Adresse'?'In Google Maps öffnen':ext?'Im Browser öffnen':''}">${v}</a>`:v)}
// Eine Zeile je Kontaktweg, überall gleich: links Art und Bezeichnung, rechts Wert und kompakte Kennzeichen
const IC={star:'<svg viewBox="0 0 24 24" width="14" height="14" aria-hidden="true"><path d="M12 3.5l2.6 5.3 5.8.8-4.2 4.1 1 5.8L12 16.8l-5.2 2.7 1-5.8L3.6 9.6l5.8-.8z" fill="currentColor"/></svg>',
 starO:'<svg viewBox="0 0 24 24" width="14" height="14" aria-hidden="true"><path d="M12 3.5l2.6 5.3 5.8.8-4.2 4.1 1 5.8L12 16.8l-5.2 2.7 1-5.8L3.6 9.6l5.8-.8z" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linejoin="round"/></svg>',
 edit:'<svg viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M4 20h4L19 9l-4-4L4 16z"/><path d="M14 6l4 4"/></svg>',
 arch:'<svg viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="3" y="4" width="18" height="5" rx="1"/><path d="M5 9v10h14V9M10 13h4"/></svg>'};
const kwArtL=a=>a==='Web'?'Webseite':a;
function kwRow(k,o){o=o||{};const prim=k.art==='E-Mail'?'primäre E-Mail':'bevorzugt';const meta=[k.quelle&&k.quelle!=='Bestand'?'Quelle: '+k.quelle:'',k.ab?'seit '+fmt(k.ab):''].filter(Boolean).join(' · ');
  const star=o.many&&k.bev?`<span class="mk-star" title="${prim}" aria-label="${prim}">${IC.star}</span>`:'';
  const flag=k.flag?`<span class="chip bad mk-flag" title="unzustellbar seit ${fmt(k.flagAm)}">unzustellbar</span>${o.edit?`<button class="btn ghost sm" data-act="kwUnflag" data-id="${k.id}">doch zustellbar</button>`:''}`:'';
  const acts=o.edit?`<span class="kwacts">${o.many&&!k.bev?`<button class="ib" data-act="kwBev" data-id="${k.id}" title="Als ${prim} markieren" aria-label="Als ${prim} markieren">${IC.starO}</button>`:''}<button class="ib" data-act="kwEdit" data-id="${k.id}" title="Ändern" aria-label="${esc(k.art)} ändern">${IC.edit}</button><button class="ib" data-act="kwArch" data-id="${k.id}" title="Ins Archiv" aria-label="${esc(k.art)} ins Archiv">${IC.arch}</button></span>`:'';
  return `<dt><span class="kl-a">${esc(kwArtL(k.art))}</span>${k.typ?`<span class="kl-t">${esc(k.typ)}</span>`:''}</dt><dd class="kwdd${o.hh?' hh':''}"${o.hh?' title="Gehört zum Haushalt und wird dort gepflegt"':meta?` title="${esc(meta)}"`:''}><span class="v">${kwVal(k)}</span><span class="mk">${star}${flag}</span>${acts}</dd>`}
function kvRows(list,hh,edit){const n={};list.forEach(k=>{n[k.art]=(n[k.art]||0)+1});return list.map(k=>kwRow(k,{hh,edit,many:n[k.art]>1})).join('')}
const kvSub=(t,btn)=>`<div class="kv-sub"><span>${t}</span>${btn||''}</div>`;
function archToggle(ids){const arch=S.kw.filter(k=>ids.includes(k.owner)&&k.status==='archiviert').sort((a,b)=>(b.bis||'').localeCompare(a.bis||''));if(!arch.length)return '';const key=ids[0];U.arch=U.arch||{};
  return `<button class="btn ghost sm" data-act="kwShowArch" data-o="${key}" style="align-self:flex-start">${U.arch[key]?'Frühere Werte ausblenden':'Frühere Werte ('+arch.length+')'}</button>${U.arch[key]?`<div class="rows archlist">${arch.map(k=>`<div class="row"><div class="kwart">${esc(k.art)}</div><div class="grow"><div class="t" style="white-space:normal">${esc(k.wert)}</div><div class="s">${esc(k.typ)} · bis ${fmt(k.bis)}${k.quelle?' · '+esc(k.quelle):''}</div></div><button class="btn ghost sm" data-act="kwRestore" data-id="${k.id}">Zurückholen</button></div>`).join('')}</div>`:''}`}
personDetail=function(p){
  const f=F(p.famId);const others=hhOthers(p);const o=p.orgId&&O(p.orgId);
  const own=activeKw(p.id).sort((a,b)=>KW_ART.indexOf(a.art)-KW_ART.indexOf(b.art)||(b.bev-a.bev));const fk=f?activeKw(f.id).sort((a,b)=>KW_ART.indexOf(a.art)-KW_ART.indexOf(b.art)||(b.bev-a.bev)):[];
  const old=!p.geprueft||days(parse(p.geprueft),TODAY)>365;const ap=p.appleUid;
  const tage=(p.tage||[]);
  return `<button class="btn ghost back" data-act="unsel">‹ Alle Personen</button>
  <div class="panel"><div class="detail-head">${avBtn(p.id,initials(pname(p)))}<div style="flex:1;min-width:0"><div class="s muted" style="text-transform:uppercase;letter-spacing:.05em;font-size:.7rem">Person</div><h2>${esc([p.anrede,p.titel,pname(p),p.suffix].filter(Boolean).join(' '))}${p.spitzname?` <span class="muted" style="font-size:.9rem;font-weight:400">„${esc(p.spitzname)}“</span>`:''}</h2>
    ${o||p.firma||p.funktion?`<div class="muted">${esc([p.funktion,p.abteilung].filter(Boolean).join(', '))}${o?(p.funktion||p.abteilung?' · ':'')+`<button class="btn ghost sm" style="padding:0" data-act="openRef" data-id="${o.id}">${esc(o.name)}</button>`:p.firma?(p.funktion||p.abteilung?' · ':'')+esc(p.firma):''}</div>`:''}
    <div style="display:flex;gap:6px;flex-wrap:wrap;margin-top:4px">${grpChips(p)||'<span class="chip">keine Gruppe</span>'}${p.status!=='aktiv'?`<span class="chip bad">${esc(p.status)}</span>`:''}${ap?'<span class="chip ok" title="Telefon und E-Mail kommen aus Apple Kontakte">mit Apple verknüpft</span>':''}</div></div>
    <div style="display:flex;gap:6px;flex-wrap:wrap;justify-content:flex-end"><button class="btn" data-act="vcard" data-id="${p.id}">vCard</button><button class="btn primary" data-act="editPerson" data-id="${p.id}">Bearbeiten</button></div></div>
   <dl class="kv">${kvRows(own)}${fk.length?kvSub('Vom Haushalt',`<button class="btn ghost sm" data-act="openRef" data-id="${f.id}">${esc(fname(f))}</button>`)+kvRows(fk,true):''}${own.length||fk.length?kvSub(''):''}
    ${p.geburtstag?`<dt>Geburtstag</dt><dd>${p.gebOJ?p.geburtstag.slice(8)+'.'+p.geburtstag.slice(5,7)+'.':fmt(p.geburtstag)}</dd>`:''}
    ${tage.map(t=>`<dt>${esc(tagTxt(t))}</dt><dd>${t.ohneJahr?t.datum.slice(8)+'.'+t.datum.slice(5,7)+'.':fmt(t.datum)}</dd>`).join('')}
    ${(p.rel||[]).map(r=>`<dt>${esc(r.label)}</dt><dd>${r.ref?`<button class="btn ghost sm" style="padding:0" data-act="openRef" data-id="${r.ref}">${esc(ownerName(r.ref))}</button>`:esc(r.name)}</dd>`).join('')}
    <dt>Haushalt</dt><dd>${others.length?`<button class="btn ghost sm" style="padding:0" data-act="openRef" data-id="${f.id}">${esc(fname(f))}</button> · mit ${others.map(x=>`<button class="btn ghost sm" style="padding:0" data-act="openRef" data-id="${x.id}">${esc(pname(x))}</button>`).join(', ')}`:'wohnt allein (eigener Haushalt)'}</dd>
    ${p.beziehung?`<dt>Wie wir uns kennen</dt><dd>${esc(p.beziehung)}</dd>`:''}
    ${appleDl(p,['titel','spitzname','suffix','abteilung','notiz'])}
    ${p.notiz?`<dt>Notiz</dt><dd style="white-space:pre-line">${esc(p.notiz)}</dd>`:''}
    ${p.geaendert?`<dt>Geändert in der Quelle</dt><dd>${revTxt(p.geaendert)}</dd>`:''}
    <dt>Zuletzt in Kontakt</dt><dd>${lastOf(p)?fmt(lastOf(p)):'–'} <button class="btn ghost sm" data-act="letzterHeute" data-id="${p.id}">heute</button></dd>
    <dt>Zuletzt geprüft</dt><dd>${fmt(p.geprueft)} ${old?'<span class="chip gold">über 12 Monate</span>':''} <button class="btn ghost sm" data-act="checked" data-id="${p.id}">Heute geprüft</button></dd></dl>
   ${archToggle([p.id])}</div>
  ${histPanel(historyFor('P',p.id))}`;
};
famDetail=function(f){
  const m=members(f);const fk=activeKw(f.id).sort((a,b)=>KW_ART.indexOf(a.art)-KW_ART.indexOf(b.art)||(b.bev-a.bev));
  return `<button class="btn ghost back" data-act="unsel">‹ Alle Haushalte</button>
  <div class="panel"><div class="detail-head">${avBtn(f.id,initials(f.name))}<div style="flex:1;min-width:0"><div class="s muted" style="text-transform:uppercase;letter-spacing:.05em;font-size:.7rem">Haushalt · ${m.length} ${m.length===1?'Person':'Personen'}</div><h2>${esc(fname(f))}</h2><div class="muted">${esc(hhVornamen(f)||f.eltern||'')}</div></div><button class="btn primary" data-act="editFam" data-id="${f.id}">Bearbeiten</button></div>
   <dl class="kv">${kvRows(fk)}${f.briefanrede||hhAnrede(f)?`<dt>Ansprache</dt><dd>${esc(f.briefanrede||hhAnrede(f))}${f.briefanrede?'':' <span class="muted">automatisch</span>'}</dd>`:''}${f.hochzeitstag?`<dt>Hochzeitstag</dt><dd>${fmt(f.hochzeitstag)}</dd>`:''}${f.notiz?`<dt>Notiz</dt><dd style="white-space:pre-line">${esc(f.notiz)}</dd>`:''}${f.geaendert?`<dt>Geändert in der Quelle</dt><dd>${revTxt(f.geaendert)}</dd>`:''}</dl>${archToggle([f.id])}</div>
  <div class="panel"><div class="panel-h"><h3>Wer wohnt hier</h3><button class="btn sm" data-act="newPerson" data-fam="${f.id}">Neue Person</button></div>
   <div class="rows">${m.map(p=>`<div class="row clickable" data-act="openRef" data-id="${p.id}">${av(p.id,initials(pname(p)))}<div class="grow"><div class="t">${esc(pname(p))}</div><div class="s">${[p.beziehung,p.geburtstag?'Geb. '+fmt(p.geburtstag):''].filter(Boolean).map(esc).join(' · ')}</div></div>${grpChips(p)}</div>`).join('')||'<div class="empty">Noch niemand.</div>'}</div></div>
  ${histPanel(historyFor('F',f.id))}`;
};
// Einfache Filter für Personen
const FL_FEHLT=[['','–'],['mail','ohne E-Mail'],['tel','ohne Telefon'],['adr','ohne Postadresse'],['geb','ohne Geburtstag'],['grp','ohne Gruppe'],['hh','wohnt allein'],['hhm','in einem Haushalt mit anderen']];
const FL_NEU=[['','–'],['0','heute'],['7','letzte 7 Tage'],['30','letzte 30 Tage']];
function kFl(){return U.fl||(U.fl={ort:'',fehlt:'',neu:'',firma:''})}
function kFlActive(){const f=kFl();return !!(U.kat||f.ort||f.fehlt||f.neu||f.firma)}
function kGrpOk(p){if(!U.kat)return true;if(U.kat==='__ohne')return !grpOf(p).length;if(U.kat[0]==='!')return !grpOf(p).includes(U.kat.slice(1));return grpOf(p).includes(U.kat)}
// Treffer des Filters in der aktuellen Ansicht (Personen; Haushalte, wenn ein Mitglied passt)
const kFlHits=()=>{const pOk=p=>kGrpOk(p)&&kFlOk(p);if(U.kmode==='F')return S.fam.filter(f=>isHH(f)&&members(f).some(pOk)).map(f=>f.id);return S.per.filter(pOk).map(p=>p.id)};
function kFlOk(p){const f=kFl();
  if(f.ort){const q=f.ort.toLowerCase();const fm=F(p.famId);const adr=[fm&&fm.plz,fm&&fm.ort,fm&&fm.land,...activeKw(p.id,'Adresse').map(k=>k.wert),...(fm?activeKw(fm.id,'Adresse').map(k=>k.wert):[])].join(' ').toLowerCase();if(!adr.includes(q))return false}
  if(f.fehlt){const fm=F(p.famId);const has=a=>activeKw(p.id).some(k=>a.includes(k.art))||(fm&&activeKw(fm.id).some(k=>a.includes(k.art)));
    if(f.fehlt==='mail'&&has(['E-Mail']))return false;if(f.fehlt==='tel'&&has(['Mobil','Telefon']))return false;if(f.fehlt==='adr'&&has(['Adresse']))return false;
    if(f.fehlt==='geb'&&p.geburtstag)return false;if(f.fehlt==='grp'&&grpOf(p).length)return false;if(f.fehlt==='hh'&&hhOthers(p).length)return false;if(f.fehlt==='hhm'&&!hhOthers(p).length)return false}
  if(f.neu!==''&&f.neu!=null){const a=p.angelegt||'';if(!a||days(parse(a),TODAY)>+f.neu)return false}
  if(f.firma==='mit'&&!firmOf(p))return false;if(f.firma==='ohne'&&firmOf(p))return false;
  return true}
function kFilterBar(){const f=kFl();const n=kFlHits().length;const w=U.kmode==='F'?(n===1?'Haushalt passt':'Haushalte passen'):(n===1?'Person passt':'Personen passen');
  return `<div class="kfilter">
   <label><span>Gruppe</span><select data-chg="kat"><option value="">alle</option><option value="__ohne" ${U.kat==='__ohne'?'selected':''}>ohne jede Gruppe</option><optgroup label="in Gruppe">${S.kats.map(k=>`<option value="${esc(k)}" ${U.kat===k?'selected':''}>${esc(k)}</option>`).join('')}</optgroup><optgroup label="nicht in Gruppe">${S.kats.map(k=>`<option value="!${esc(k)}" ${U.kat==='!'+k?'selected':''}>nicht in ${esc(k)}</option>`).join('')}</optgroup></select></label>
   <label><span>Ort oder PLZ</span><input type="search" value="${esc(f.ort)}" data-chg="flOrt" placeholder="z. B. Dresden, 01"></label>
   <label><span>Eigenschaft</span><select data-chg="flFehlt">${FL_FEHLT.map(([k,l])=>`<option value="${k}" ${f.fehlt===k?'selected':''}>${l}</option>`).join('')}</select></label>
   <label><span>Neu angelegt</span><select data-chg="flNeu">${FL_NEU.map(([k,l])=>`<option value="${k}" ${String(f.neu)===k?'selected':''}>${l}</option>`).join('')}</select></label>
   <label><span>Firma</span><select data-chg="flFirma">${[['','–'],['mit','mit Firma'],['ohne','ohne Firma']].map(([k,l])=>`<option value="${k}" ${f.firma===k?'selected':''}>${l}</option>`).join('')}</select></label>
   ${kFlActive()?`<div class="kfilter-res"><b>${n}</b>&nbsp;${w} <button class="btn sm primary" data-act="flSelAll">Alle ${n} auswählen</button><button class="btn ghost sm" data-act="flReset">Filter zurücksetzen</button></div>`:''}</div>`}
// Sammelbearbeitung: Haushalte zählen mit ihren Personen, Firmen werden übersprungen
function bulkPer(){const out=[];(U.bulk||[]).forEach(id=>{if(id[0]==='P')out.push(id);else if(id[0]==='F')members(F(id)).forEach(p=>out.push(p.id))});return [...new Set(out)].filter(P)}
function bulk2Dlg(){const ids=bulkPer();const a=U.b2||'gadd';const nF=(U.bulk||[]).filter(id=>id[0]==='F').length,nO=(U.bulk||[]).filter(id=>id[0]==='O').length;
  const acts=[['gadd','Zu Gruppe hinzufügen'],['gdel','Aus Gruppe entfernen'],['hh','Zu einem Haushalt zusammenfassen'],['status','Status setzen'],['geprueft','Als heute geprüft markieren']];
  let field='';
  if(a==='gadd')field=`<label for="b2-v">Gruppe</label><select id="b2-v">${S.kats.map(k=>`<option>${esc(k)}</option>`).join('')}<option value="__neu">Neue Gruppe …</option></select><label for="b2-n">Neue Gruppe</label><input type="text" id="b2-n" placeholder="nur bei „Neue Gruppe“">`;
  if(a==='gdel')field=`<label for="b2-v">Gruppe</label><select id="b2-v">${S.kats.map(k=>`<option>${esc(k)}</option>`).join('')}</select>`;
  if(a==='status')field=`<label for="b2-v">Status</label><select id="b2-v">${optList(STATUS,'aktiv')}</select>`;
  if(a==='hh'){const fams=[...new Set(ids.map(id=>P(id).famId))].map(F).filter(Boolean);field=`<label for="b2-v">Haushalt</label><select id="b2-v">${fams.map(f=>`<option value="${f.id}">${esc(fname(f))}${activeKw(f.id,'Adresse')[0]?' · '+esc(activeKw(f.id,'Adresse')[0].wert):''}</option>`).join('')}<option value="__neu">Neuer Haushalt …</option></select><label for="b2-n">Name</label><input type="text" id="b2-n" placeholder="nur bei „Neuer Haushalt“, z. B. Brandt"><div></div><div class="s muted">Alle Ausgewählten wohnen danach zusammen und haben die Adresse des gewählten Haushalts. Ihre bisherigen privaten Adressen bleiben im Archiv.</div>`}
  modal('Sammelbearbeitung',`<div>${ids.length} Personen ausgewählt: ${esc(ids.slice(0,30).map(id=>pname(P(id))).join(', '))}${ids.length>30?' …':''}</div>${nF||nO?`<div class="s muted">${[nF?nF+(nF===1?' Haushalt zählt':' Haushalte zählen')+' mit allen Personen.':'',nO?nO+(nO===1?' Firma wird':' Firmen werden')+' übersprungen.':''].filter(Boolean).join(' ')}</div>`:''}
   <div class="form"><label for="b2-a">Aktion</label><select id="b2-a" data-chg="b2a">${acts.map(([k,l])=>`<option value="${k}" ${k===a?'selected':''}>${l}</option>`).join('')}</select>${field}</div>`,
   `<button class="btn" data-act="close">Abbrechen</button><button class="btn primary" data-act="bulk2Do">Für ${ids.length} übernehmen</button>`);U.b2ok=false}
const BULK_WARN=20;
// Stand vor einer Sammeländerung, damit „Rückgängig“ sie zurücknehmen kann
function bulkSnap(ids,label){U.undoDel=null;U.undoBulk={label,snap:ids.map(P).filter(Boolean).map(p=>({id:p.id,kreise:[...grpOf(p)],status:p.status,geprueft:p.geprueft}))}}
function bulk2Do(){const ids=bulkPer();const a=$('#b2-a').value;let v=($('#b2-v')||{}).value||'';const nn=(($('#b2-n')||{}).value||'').trim();let n=0;
  if(ids.length>=BULK_WARN&&!U.b2ok){U.b2ok=true;const lbl=($('#b2-a').selectedOptions[0]||{}).textContent||'';const f=document.querySelector('.modal-f');
    document.querySelector('.modal-b').insertAdjacentHTML('beforeend',`<div class="s warnline" style="margin-top:10px"><b>Achtung:</b> „${esc(lbl)}${v&&v!=='__neu'&&a!=='hh'?': '+esc(v):''}“ ändert ${ids.length} Personen auf einmal. Bitte noch einmal bestätigen.</div>`);
    const b=document.querySelector('[data-act="bulk2Do"]');if(b)b.textContent='Ja, '+ids.length+' Personen ändern';return}
  if(a!=='hh')bulkSnap(ids,'Sammeländerung');else U.undoBulk=null;
  BULK++;try{
  if(a==='gadd'){if(v==='__neu'){if(!nn){BULK--;toast('Bitte einen Namen für die neue Gruppe eintragen');BULK++;return}v=nn;if(!S.kats.includes(v))S.kats.push(v)}ids.map(P).forEach(p=>{if(!grpOf(p).includes(v)){setGrp(p,[...grpOf(p),v]);n++}});log(n+' Personen zur Gruppe „'+v+'“ hinzugefügt')}
  if(a==='gdel'){ids.map(P).forEach(p=>{if(grpOf(p).includes(v)){setGrp(p,grpOf(p).filter(x=>x!==v));n++}});log(n+' Personen aus der Gruppe „'+v+'“ entfernt')}
  if(a==='status'){ids.map(P).forEach(p=>{if(p.status!==v){p.status=v;n++}});log(n+' Personen: Status '+v)}
  if(a==='geprueft'){ids.map(P).forEach(p=>{p.geprueft=T;n++});log(n+' Personen als geprüft markiert')}
  if(a==='hh'){let fid=v;if(v==='__neu'){const p0=P(ids[0]);const f=newHousehold(p0,nn||p0.nachname);fid=f.id;log(fname(f)+' als Haushalt angelegt')}ids.map(P).forEach(p=>{if(moveToHH(p,fid,'Sammelbearbeitung'))n++})}
  }finally{BULK--}
  if(U.undoBulk)U.undoBulk.label=n+' geändert';U.bulk=[];U.bulkOn=false;syncLegacy();save();closeModal();render();toast(n+' geändert')}
// Schnell zuordnen direkt aus der Auswahlleiste, ohne Karte und ohne Dialog
function bulkQuick(add){const ids=bulkPer();let g=($('#bq-g')||{}).value||'';if(!ids.length){toast('Bitte zuerst Kontakte auswählen');return}
  if(g==='__neu'){const nn=(($('#bq-n')||{}).value||'').trim();if(!nn){toast('Bitte einen Namen für die neue Gruppe eintragen');return}g=nn;if(!S.kats.includes(g))U.bqNew=g}
  if(!g){toast('Bitte eine Gruppe wählen');return}
  if(g!==U.bqNew)U.bqNew=null;const hit=ids.map(P).filter(p=>add?!grpOf(p).includes(g):grpOf(p).includes(g));if(!hit.length){toast(add?'Alle sind schon in „'+g+'“':'Niemand davon ist in „'+g+'“');return}
  const go=()=>{const nk=U.bqNew===g;U.bqNew=null;if(nk&&!S.kats.includes(g)){S.kats.push(g);log('Gruppe „'+g+'“ angelegt')}bulkSnap(hit.map(p=>p.id),'');if(nk)U.undoBulk.newKat=g;BULK++;try{hit.forEach(p=>setGrp(p,add?[...grpOf(p),g]:grpOf(p).filter(x=>x!==g)))}finally{BULK--}
    log(hit.length+' Personen '+(add?'zur Gruppe „'+g+'“ hinzugefügt':'aus der Gruppe „'+g+'“ entfernt')+' (Sammelbearbeitung)');U.undoBulk.label=hit.length+(add?' zu „'+g+'“ hinzugefügt':' aus „'+g+'“ entfernt');
    U.bulk=[];U.bulkOn=false;save();closeModal();render();toast(U.undoBulk.label)};
  if(hit.length>=BULK_WARN){U.bqGo=go;modal('Viele auf einmal ändern?',`<div>${hit.length} Personen werden ${add?'zur Gruppe':'aus der Gruppe'} <b>${esc(g)}</b> ${add?'hinzugefügt':'entfernt'}:</div><div class="s muted">${esc(hit.slice(0,40).map(pname).join(', '))}${hit.length>40?' …':''}</div><div class="s muted" style="margin-top:6px">Direkt danach kannst du mit „Rückgängig“ alles zurücknehmen.</div>`,`<button class="btn" data-act="close">Abbrechen</button><button class="btn primary" data-act="bqGo">Ja, ${hit.length} ändern</button>`);return}
  go()}
const V15_ACT={
  edAdd:(d,el)=>{const sec=el.closest('fieldset');const box=sec.querySelector('.ed-rows');box.insertAdjacentHTML('beforeend',d.k==='tag'?tagRow():d.k==='rel'?relRow():edRow(d.k,null));const last=box.lastElementChild;const i=last&&last.querySelector('input:not([type=hidden]):not([type=checkbox]),select');if(i)i.focus()},
  edDel:(d,el)=>{const r=el.closest('.ed-row');if(r)r.remove()},
  edSave:d=>edSave(d.id),edHHSave:d=>edHHSave(d.id),
  edDupGo:()=>{const pend=U.edPending;U.edPending=null;U.dupOk=true;edPerson(null);if(pend){document.querySelector('.modal-b').innerHTML=pend.snap;[...document.querySelectorAll('.modal-b input,.modal-b select,.modal-b textarea')].forEach((e,i)=>{if(e.type==='checkbox')e.checked=pend.vals[i];else e.value=pend.vals[i]})}edSave(null)},
  newPerson:d=>edPerson(null,d.fam),editPerson:d=>edPerson(d.id),newFam:()=>edHH(null),editFam:d=>edHH(d.id),
  newAny:()=>modal('Was möchtest du anlegen?',`<div class="rows">
    <button class="row clickable" data-act="newPerson" style="text-align:left;border:0;background:none;width:100%"><div class="avatar">P</div><div class="grow"><div class="t">Person</div><div class="s">Ein einzelner Mensch mit Name, Telefon, E-Mail, Geburtstag, Gruppen.</div></div></button>
    <button class="row clickable" data-act="newFam" style="text-align:left;border:0;background:none;width:100%"><div class="avatar fam">H</div><div class="grow"><div class="t">Haushalt</div><div class="s">Mehrere Personen unter einer Postadresse, z. B. für Weihnachtskarten an die ganze Familie.</div></div></button>
    <button class="row clickable" data-act="newOrg" style="text-align:left;border:0;background:none;width:100%"><div class="avatar fam" style="border-radius:6px">F</div><div class="grow"><div class="t">Firma</div><div class="s">Eine Firma, ein Verein oder eine Behörde mit Zentrale.</div></div></button></div>`,'<button class="btn" data-act="close">Abbrechen</button>'),
  flToggle:()=>{U.flOpen=!U.flOpen;render()},
  flReset:()=>{U.fl={ort:'',fehlt:'',neu:'',firma:''};U.kat='';render()},
  flSelAll:()=>{U.bulkOn=true;U.bulk=kFlHits();render()},
  bulkOpen:()=>{if(!(U.bulk||[]).length){toast('Bitte zuerst Kontakte auswählen');return}if(!bulkPer().length){toast('Sammelbearbeitung gibt es für Personen und Haushalte');return}bulk2Dlg()},
  bulk2Do:()=>bulk2Do(),
  bqAdd:()=>bulkQuick(true),bqDel:()=>bulkQuick(false),bqGo:()=>{const g=U.bqGo;U.bqGo=null;if(g)g()},
  bulkUndo:()=>{const u=U.undoBulk;if(!u)return;BULK++;try{u.snap.forEach(s=>{const p=P(s.id);if(!p)return;setGrp(p,s.kreise);p.status=s.status;p.geprueft=s.geprueft})}finally{BULK--}
    if(u.newKat&&!S.per.some(p=>grpOf(p).includes(u.newKat)))S.kats=S.kats.filter(k=>k!==u.newKat);log('Sammeländerung zurückgenommen ('+u.snap.length+' Personen)');U.undoBulk=null;syncLegacy();save();render();toast('Zurückgenommen')}
};
const V15_CHG={
  flOrt:el=>{kFl().ort=el.value.trim();render()},flFehlt:el=>{kFl().fehlt=el.value;render()},flNeu:el=>{kFl().neu=el.value;render()},flFirma:el=>{kFl().firma=el.value;render()},
  kat:el=>{U.kat=el.value;render()},
  b2a:el=>{U.b2=el.value;bulk2Dlg()},
  bqG:el=>{const n=$('#bq-n');if(n){n.hidden=el.value!=='__neu';if(!n.hidden)n.focus()}}
};

/* ---------- V16: Familien-Einträge beim Import in Haushalt und Personen aufteilen ---------- */
const NAME_RE=/^[A-ZÄÖÜ][a-zäöüßéèáàëïç]+(?:[- ][A-ZÄÖÜ][a-zäöüßéèáàëïç]+)?$/;
const fold=s=>String(s||'').toLowerCase().replace(/ä/g,'ae').replace(/ö/g,'oe').replace(/ü/g,'ue').replace(/ß/g,'ss').replace(/[éèê]/g,'e');
function dateIn(s){s=String(s);let m=s.match(/(\d{4})-(\d{2})-(\d{2})/);if(m)return m[0];m=s.match(/(\d{1,2})\.\s?(\d{1,2})\.\s?(\d{4}|\d{2}(?!\d))?/);if(!m||+m[2]>12||+m[1]>31)return '';let y=m[3]||'1900';if(y.length===2)y=(+y>(TODAY.getFullYear()%100)?'19':'20')+y;return y+'-'+z(m[2])+'-'+z(m[1])}
const gebStr=d=>!d?'':d.startsWith('1900-')?d.slice(8)+'.'+d.slice(5,7)+'.':fmt(d);
const gebParse=t=>{t=String(t||'').trim();return t?dateIn(t):''};
// Kinder aus der Notiz: "Kinder: Lena (12.03.2015), Max", "Tochter Lena", "Sohn Max geb. 2016-04-02",
// "28.07.2021 Jonathan Clemens Emmanuel und Benjamin Konstantin Samuel" (Datum vorn, Zwillinge, mehrere Vornamen)
const EVENT_W='Trauung|Hochzeit|Heirat|Standesamt|Standesamtlich|Kirchlich|Verlobung|Silberhochzeit|Taufe|Kommunion|Erstkommunion|Konfirmation|Firmung|Jugendweihe|Einschulung|Abitur|Abschluss|Umzug|Einzug|Geburt|Tod|Todestag|Beerdigung|Trauerfeier|Jubiläum|Treffen|Besuch|Feier|Fest|Party|Urlaub|Weihnachten|Ostern|Silvester|Termin|Brief|Karte|Anruf|Geschenk';
const NOTE_STOP=new RegExp('^(Geburtstag|Geb|Geboren|Hochzeitstag|Jahrestag|Januar|Februar|März|April|Mai|Juni|Juli|August|September|Oktober|November|Dezember|Kinder|Kind|Tochter|Sohn|Söhne|Töchter|Enkel|Enkelin|Zwillinge|Telefon|Handy|Mobil|Notiz|Stand|Seit|Bis|Namenstag|Adresse|Mail|Hund|Katze|Opa|Oma|Mutter|Vater|Mama|Papa|Tante|Onkel|Cousin|Cousine|Nichte|Neffe|Schwester|Bruder|Schwager|Schwägerin|Pate|Patin|Freund|Freundin|Nachbar|Nachbarin|Kollege|Kollegin|Chef|Chefin|Familie|Neue|Neu|Am|Im|In|Nach|Von|Mit|'+EVENT_W+')$');
const REL_W=/^(Opa|Oma|Mutter|Vater|Mama|Papa|Tante|Onkel|Cousin|Cousine|Nichte|Neffe|Schwester|Bruder|Schwager|Schwägerin|Pate|Patin|Freund|Freundin|Nachbar|Nachbarin|Kollege|Kollegin|Chef|Chefin|Hund|Katze|Herr|Frau)$/;
const WED_RE=/\b(trauung|hochzeit|heirat|standesamt\w*|kirchlich\w*|verheiratet|geheiratet)\b/i;
const NW='[A-ZÄÖÜ][a-zäöüßéèáàëïçñ]+(?:-[A-ZÄÖÜ][a-zäöüßéèáàëïçñ]+)?';
const DT='\\d{1,2}\\.\\s?\\d{1,2}\\.(?:\\s?\\d{2,4})?|\\d{4}-\\d{2}-\\d{2}';
function kidsFromNote(note,nach){const out=[];out.hochzeit='';const nf=fold(nach||'');
  // n: ein oder mehrere Vornamen; d: Datum; sure: ohne Zweifel erkannt
  const add=(n,d,sure)=>{let w=String(n||'').trim().split(/\s+/).filter(Boolean);if(nf&&w.length>1&&fold(w[w.length-1])===nf)w.pop();
    if(!w.length||w.length>4||w.some(x=>!new RegExp('^'+NW+'$').test(x)||NOTE_STOP.test(x)))return;n=w.join(' ');
    const k=out.find(x=>x.vorname===n||x.vorname.split(' ')[0]===w[0]);if(k){if(d&&!k.geb)k.geb=d;if(sure&&k.guess){k.guess=false;k.skip=false}return}
    out.push({vorname:n,kind:true,geb:d||'',guess:!sure,skip:!sure})};
  // nur Namen, Datum und Satzzeichen in der Zeile? Dann ist der Treffer sicher.
  const clean=t=>!String(t).replace(new RegExp(DT,'g'),' ').replace(/\b(und|geb\.?|geboren(\s+am)?|am|kinder|kind|söhne|töchter|tochter|sohn|zwillinge)\b/gi,' ').replace(/[*()\[\]:,;&+\/\-–.\s\d]/g,' ').split(/\s+/).filter(Boolean).some(x=>!new RegExp('^'+NW+'$').test(x)||NOTE_STOP.test(x));
  const parts=t=>t.split(/\s*(?:,(?!\s*\d)|;|\bund\b|&|\/|\+)\s*/);
  String(note||'').replace(/\r/g,'').split(/\n/).forEach(line=>{
    const ev=line.match(new RegExp('\\b('+EVENT_W+')\\b','i'));
    if(ev){if(WED_RE.test(line)&&!out.hochzeit){const d=dateIn(line);if(d&&!d.startsWith('1900-'))out.hochzeit=d}
      if(!/\b(kinder|kind|söhne|töchter|tochter|sohn|zwillinge|geb\.?|geboren)\b/i.test(line))return}
    const ok=clean(line);let m,x;
    if((m=line.match(/\b(?:kinder|kind|söhne|töchter|zwillinge)\b\s*[:\-–]?\s*(.+)/i))){const d0=dateIn(m[1].replace(new RegExp('^\\s*('+NW+'\\s+)*'),''));parts(m[1]).forEach(t=>{const nm=(t.match(new RegExp('^\\s*((?:'+NW+')(?:\\s+'+NW+'){0,3})'))||[])[1];add(nm,dateIn(t)||'',true)});return}
    const re=new RegExp('\\b(?:Tochter|Sohn|Enkel|Enkelin)\\s+((?:'+NW+')(?:\\s+'+NW+'){0,3})([^,;\\n]*)','g');let hit=false;while((x=re.exec(line))){add(x[1],dateIn(x[2]),true);hit=true}if(hit)return;
    // „28.07.2021 Jonathan Clemens und Benjamin“: Datum vorn, dann Namen
    if((m=line.match(new RegExp('^\\s*[*]?\\s*('+DT+')\\s*[:\\-–]?\\s*(.+)$')))){const d=dateIn(m[1]);parts(m[2]).forEach(t=>add(t.replace(/[()*.:]+$/,'').trim(),d,ok));return}
    // „Lena 12.03.2015“, „Lena (geb. 12.03.2015)“, „Lena: *12.3.15“, „Jonathan Clemens 28.07.2021“
    const pr=new RegExp('((?:'+NW+')(?:\\s+'+NW+'){0,3})\\s*[:(,\\-–]?\\s*(?:geb\\.?|geboren(?:\\s+am)?|\\*)?\\s*('+DT+')','g');
    while((x=pr.exec(line))){const w=x[1].split(/\s+/);if(REL_W.test(w[0])||REL_W.test((line.slice(0,x.index).trim().split(/\s+/).pop())||''))continue;let k=0;while(k<w.length-1&&NOTE_STOP.test(w[k]))k++;add(w.slice(k).join(' '),dateIn(x[2]),ok)}});
  return out}
function famSplit(r){
  let vn=(r.vorname||'').trim(),nn=(r.nachname||'').trim();
  if(/^familie\s+/i.test(nn)){nn=nn.replace(/^familie\s+/i,'')}else if(/^familie$/i.test(vn)){vn=''}
  const adults=vn.split(/\s*(?:,|&|\+|\/|\bund\b|\bu\.)\s*/i).map(x=>x.trim()).filter(Boolean);
  const okAdults=adults.length>=2&&adults.every(a=>NAME_RE.test(a));
  const kn=kidsFromNote((r.felder||{}).notiz,nn);const kids=kn.filter(k=>!adults.includes(k.vorname));
  const famWord=/^familie\b/i.test((r.nachname||'')+' ')||/^familie$/i.test(r.vorname||'');
  if(r.famForce){const ps=[...adults.map(a=>({vorname:a,kind:false,geb:'',guess:!NAME_RE.test(a)})),...kids];while(ps.length<2)ps.push({vorname:'',kind:false,geb:'',guess:true,leer:true});return {nach:nn||vn,persons:ps,hochzeit:kn.hochzeit,force:true}}
  if(!okAdults&&!(famWord)&&!(kids.some(k=>!k.guess)&&adults.length===1))return null;
  const persons=[...(okAdults?adults:adults.length===1&&NAME_RE.test(adults[0])?adults:[]).map(a=>({vorname:a,kind:false,geb:''})),...kids];
  if(!persons.length&&!famWord)return null;
  return {nach:nn,persons,hochzeit:kn.hochzeit}}
function famItems(r,persons){const items=[];let n=0;const adults=persons.map((p,i)=>[p,i]).filter(([p])=>!p.kind).map(([,i])=>i);const multi=adults.length>1;
  const hit=s=>{const f=fold(s);const i=persons.findIndex(p=>{const v=fold(p.vorname);return v.length>2&&new RegExp('(^|[^a-z])'+v.replace(/[^a-z]/g,'')+'([^a-z]|$)').test(f)});return i};
  const it=x=>items.push(Object.assign({id:'f'+(++n)},x));const mob=[];
  r.emails.forEach(e=>{const local=e.wert.split('@')[0];const i=hit(local);if(i>=0)it({kind:'kw',art:'E-Mail',typ:e.typ,wert:e.wert,to:i});else it({kind:'kw',art:'E-Mail',typ:e.typ,wert:e.wert,to:'F',guess:multi&&!/familie|fam\b|info|home|kontakt/.test(fold(local))&&!fold(local).includes(fold(r.nachname))})});
  r.phones.forEach(ph=>{if(ph.art==='Mobil'){const free=adults.find(i=>!mob.includes(i));const i=free===undefined?(adults[0]??0):free;mob.push(i);it({kind:'kw',art:'Mobil',typ:ph.typ,wert:ph.wert,to:adults.length?i:'F',guess:multi})}else it({kind:'kw',art:ph.art,typ:ph.typ,wert:ph.wert,to:'F'})});
  r.adressen.forEach(a=>it({kind:'kw',art:'Adresse',typ:a.typ,wert:a.wert,to:a.typ==='privat'?'F':(adults[0]??'F'),guess:a.typ!=='privat'&&multi}));
  if(r.web)it({kind:'kw',art:'Web',typ:'privat',wert:r.web,to:'F'});
  [...(r.social||[]).map(x=>['Social Media',x]),...(r.im||[]).map(x=>['Messenger',x])].forEach(([art,x])=>{const i=hit(x.wert);it({kind:'kw',art,typ:'privat',wert:x.wert,dienst:x.dienst,to:i>=0?i:(adults[0]??'F'),guess:i<0&&multi})});
  if(r.geburtstag)it({kind:'geb',label:'Geburtstag',wert:r.geburtstag,oj:!!r.gebOJ,to:adults[0]??0,guess:multi});
  (r.tage||[]).forEach(t=>{const fam=/hochzeit|jahrestag/i.test(t.art);it({kind:'tag',tag:t,wert:t.datum,to:fam?'F':(adults[0]??'F'),guess:!fam&&multi})});
  if(r.org)it({kind:'org',wert:r.org+(r.funktion?' · '+r.funktion:''),to:adults[0]??0,guess:multi});
  if(r._hochzeit&&!(r.tage||[]).some(t=>/hochzeit/i.test(t.art)))it({kind:'tag',tag:{art:'Hochzeitstag',label:'aus der Notiz',datum:r._hochzeit},wert:r._hochzeit,to:'F',guess:true});
  if((r.felder||{}).notiz)it({kind:'notiz',wert:r.felder.notiz,to:'F'});
  const seen=new Set();return items.filter(i=>{if(i.kind!=='kw')return true;const k=(i.art==='Telefon'?'Mobil':i.art)+'|'+normVal(i.art,i.wert);if(seen.has(k))return false;seen.add(k);return true})}
const famLbl=i=>i.kind==='anrede'?'Ansprache':i.kind==='notiz'?'Notiz':i.kind==='kw'?i.art+(i.dienst?' · '+i.dienst:'')+' ('+i.typ+')':i.kind==='geb'?'Geburtstag':i.kind==='tag'?tagTxt(i.tag):'Firma und Funktion';
const famVal=i=>i.kind==='notiz'?i.wert:i.kind==='geb'?(i.oj?i.wert.slice(8)+'.'+i.wert.slice(5,7)+'.':fmt(i.wert)):i.kind==='tag'?(i.tag.ohneJahr?i.wert.slice(8)+'.'+i.wert.slice(5,7)+'.':fmt(i.wert)):i.wert;
// Bestehenden Haushalt wiederfinden: Apple-ID, sonst gleicher Familienname und gleiche Adresse oder gleiche Vornamen
function famFind(r,sp){if(r.uid){const f=S.fam.find(f=>f.appleUid===r.uid);if(f)return {f,grund:'gleiche Apple-ID'}}
  const nk=fold(sp.nach);if(!nk)return null;const cand=S.fam.filter(f=>fold(f.name)===nk);if(!cand.length)return null;
  const ak=(r.adressen||[]).map(a=>normVal('Adresse',a.wert)).filter(Boolean);
  const byAdr=cand.find(f=>ak.length&&activeKw(f.id,'Adresse').some(k=>ak.includes(normVal('Adresse',k.wert))));if(byAdr)return {f:byAdr,grund:'gleicher Name und gleiche Adresse'};
  const vn=sp.persons.filter(p=>p.vorname).map(p=>fold(p.vorname));const byVn=vn.length&&cand.find(f=>{const ms=members(f).map(m=>fold(m.vorname));return vn.filter(x=>ms.includes(x)).length>=Math.min(2,vn.length)});if(byVn)return {f:byVn,grund:'gleicher Name und gleiche Vornamen'};
  return null}
function famPrep(v){const r=v.rec;const sp=famSplit(r);if(!sp)return false;
  const fx=famFind(r,sp);const ex=fx&&fx.f;if(ex)sp.persons=sp.persons.filter(p=>!p.leer);
  if(ex){members(ex).forEach(m=>{const i=sp.persons.findIndex(p=>fold(p.vorname)===fold(m.vorname));if(i>=0)sp.persons[i].pid=m.id;else sp.persons.push({vorname:m.vorname,kind:false,geb:'',pid:m.id})})}
  r._hochzeit=sp.hochzeit||'';let items=famItems(r,sp.persons);
  if(ex){const have=S.kw.filter(k=>k.status==='aktiv'&&(k.owner===ex.id||members(ex).some(m=>m.id===k.owner)));items=items.filter(i=>!(i.kind==='kw'&&have.some(k=>sameArt(k.art,i.art)&&normVal(k.art,k.wert)===normVal(i.art,i.wert))));
    // Bei erneutem Import nur Neues vorschlagen
    const ms=members(ex);const pOf=i=>i.to==='F'?null:P(sp.persons[i.to]&&sp.persons[i.to].pid);
    items=items.filter(i=>{if(i.kind==='geb')return !ms.some(m=>m.geburtstag===i.wert);if(i.kind==='tag')return !(ex.hochzeitstag===i.wert||[ex,...ms].some(o=>(o.tage||[]).some(t=>t.datum===i.wert)));
      if(i.kind==='notiz')return ![ex,...ms].some(o=>(o.notiz||'').includes(i.wert.trim()));if(i.kind==='org'){const p=pOf(i);return !(p&&p.orgId)}return true})}
  if(ex&&r.briefanrede&&r.briefanrede!==(ex.briefanrede||''))items.push({id:'f'+(items.length+90),kind:'anrede',wert:r.briefanrede,to:'F'});
  v.fam={nach:sp.nach,fid:ex?ex.id:'',persons:sp.persons,items,anrede:ex?'':r.briefanrede||'',land:r.land||'',force:!!sp.force};v.ziel='neu';v.grund=ex?'Haushalt schon vorhanden ('+fx.grund+')':sp.force?'als Haushalt eingelesen':'Familie erkannt';v.items=[];
  if(ex&&!items.length&&sp.persons.every(p=>p.pid)){v.status='erledigt'}
  return true}
const famGuessy=v=>v.fam&&(v.fam.items.some(i=>i.guess)||v.fam.persons.some(p=>p.guess&&!p.pid));
function famCard(v){const fm=v.fam;const ex=fm.fid&&F(fm.fid);const o=v.status==='offen';const id=v.id;
  const opts=(cur)=>`<option value="F" ${cur==='F'?'selected':''}>Haushalt (gemeinsam)</option>${fm.persons.map((p,k)=>`<option value="${k}" ${cur===k?'selected':''}>${esc(p.vorname||'Person '+(k+1))}</option>`).join('')}<option value="x" ${cur==='x'?'selected':''}>nicht übernehmen</option>`;
  return `<div class="panel vorg famv"><div class="panel-h" style="flex-wrap:wrap"><span class="chip acc">${esc(v.quelle)}</span><span class="chip gold">${fm.force?'Haushalt':'Familie erkannt'}</span><span class="mono">${id}</span><span class="muted" style="font-size:.82rem;flex:1">${fmt(v.datum)} · gemeldet von ${esc(v.von)}${v.rec.geaendert?' · in der Quelle geändert am '+revTxt(v.rec.geaendert):''}</span>${o?`<button class="btn sm" data-act="famDrop" data-v="${id}">Verwerfen</button><button class="btn sm" data-act="famAsOne" data-v="${id}" title="Nicht aufteilen, als eine Person behandeln">Nicht aufteilen</button><button class="btn sm primary" data-act="famTake" data-v="${id}">${ex?'Übernehmen':'Haushalt und Personen anlegen'}</button>`:`<span class="chip ok">${esc(v.status)}</span>`}</div>
   <details><summary class="muted" style="cursor:pointer;font-size:.82rem">Original</summary><div class="quote" style="margin-top:6px">${esc(v.text)}${v.rec&&v.rec.felder&&v.rec.felder.notiz?'\n\nNotiz: '+esc(v.rec.felder.notiz):''}</div></details>
   <div class="s">${fm.persons.some(p=>p.leer)?'<b>Vornamen fehlen in der Liste.</b> Bitte unten eintragen, sonst wird nur der Haushalt angelegt. ':''}Dieser Eintrag steht für mehrere Menschen. Die App legt einen <b>Haushalt</b> mit den gemeinsamen Angaben an und dazu <b>jede Person einzeln</b> mit ihren eigenen Angaben. Bitte die Zuordnung prüfen, vor allem die gelb markierten.</div>
   <div class="form" style="grid-template-columns:110px minmax(0,1fr)">${o?`<span class="s muted" style="align-self:center">Gruppen</span><div>${grpPick('vg-'+id,v.grp,['vGrp',id])}<div class="s muted">gilt für alle Personen dieses Haushalts</div></div>`:''}<label for="vf-n-${id}">Haushalt</label>${ex?`<div><b>${esc(fname(ex))}</b> <span class="muted">schon vorhanden</span></div>`:`<input type="text" id="vf-n-${id}" value="${esc(fm.nach)}" placeholder="Familienname">`}</div>
   <div class="rows">${fm.persons.map((p,k)=>`<div class="row${p.guess&&!p.pid?' guess':''}" style="flex-wrap:wrap;gap:6px"><label class="ed-chk"><input type="checkbox" id="vf-pc-${id}-${k}" ${p.pid||p.skip?'':'checked'} ${p.pid?'disabled':''}> ${p.pid?'vorhanden':'anlegen'}</label><input type="text" id="vf-pv-${id}-${k}" value="${esc(p.vorname)}" placeholder="Vorname" style="flex:1 1 120px;min-width:0" ${p.pid?'disabled':''}><input type="text" id="vf-pn-${id}-${k}" value="${esc(fm.nach)}" placeholder="Nachname" style="flex:1 1 120px;min-width:0" ${p.pid?'disabled':''}>${p.kind?(p.guess?'<span class="chip gold">aus der Notiz, unsicher: bitte prüfen</span>':'<span class="chip">Kind, aus der Notiz</span>'):''}<input type="text" id="vf-pg-${id}-${k}" value="${esc(gebStr(p.geb||''))}" placeholder="Geburtstag TT.MM.JJJJ" aria-label="Geburtstag" style="flex:0 1 150px;min-width:0" ${p.pid?'disabled':''}></div>`).join('')}</div>
   <div class="vitems">${fm.items.map(i=>`<div class="vi ${i.guess?'guess':''}"><div class="vi-l"><b>${esc(famLbl(i))}</b>${i.guess?' <span class="chip gold">bitte prüfen</span>':''}</div><div class="vi-v"><span style="overflow-wrap:anywhere${i.kind==='notiz'?';white-space:pre-line':''}">${esc(famVal(i))}</span></div><div class="vi-a">${o?`<select id="vf-to-${id}-${i.id}" class="sm-sel" aria-label="Gehört zu">${opts(i.to)}</select>`:''}</div></div>`).join('')||'<div class="empty">Keine weiteren Angaben.</div>'}</div></div>`}
function famTake(v,quiet){const fm=v.fam;const id=v.id;const src=v.quelle+', Vorgang '+v.id+', gemeldet von '+v.von;const dv=(x,def)=>{const e=document.getElementById(x);return e?(e.type==='checkbox'?e.checked:e.value):def};
  const nach=String(dv('vf-n-'+id,fm.nach)).trim()||fm.nach;let f=fm.fid&&F(fm.fid);
  if(!f){f={id:nextId(S.fam,'F-',3),name:nach,eltern:'',briefanrede:fm.anrede||'',strasse:'',plz:'',ort:'',land:fm.land||'Deutschland',email:'',festnetz:'',hochzeitstag:''};S.fam.push(f);log(fname(f)+' als Haushalt angelegt ('+src+')')}
  if(v.rec.uid&&!f.appleUid)f.appleUid=v.rec.uid;
  const pids=fm.persons.map((p,k)=>{if(p.pid)return p.pid;if(!dv('vf-pc-'+id+'-'+k,true))return null;const vn=String(dv('vf-pv-'+id+'-'+k,p.vorname)).trim();if(!vn)return null;const nn=String(dv('vf-pn-'+id+'-'+k,nach)).trim()||nach;const gIn=dv('vf-pg-'+id+'-'+k,null);const g=gIn===null?(p.geb||''):gebParse(gIn);
    const np={id:nextId(S.per,'P-',3),famId:f.id,anrede:'',vorname:vn,nachname:nn,geburtstag:g,gebOJ:g.startsWith('1900-'),email:'',mobil:'',kategorie:'',beziehung:p.kind?'Kind':'',status:'aktiv',geprueft:T,kreise:[],letzter:T,angelegt:T,tage:[],rel:[]};S.per.push(np);log(pname(np)+' als neue Person im Haushalt '+fname(f)+' angelegt ('+src+')');return np.id});
  const adultsN=fm.persons.filter((p,k)=>!p.kind&&pids[k]).map((p,k)=>p.vorname);if(!f.eltern)f.eltern=fm.persons.map((p,k)=>!p.kind&&pids[k]&&P(pids[k])?P(pids[k]).vorname:'').filter(Boolean).join(' und ');
  fm.items.forEach(i=>{let to=dv('vf-to-'+id+'-'+i.id,String(i.to));if(to==='x')return;const owner=to==='F'?f.id:pids[+to];if(!owner){if(to!=='F')log('Vorgang '+v.id+': '+famLbl(i)+' '+famVal(i)+' nicht übernommen, Person wurde nicht angelegt');return}
    if(i.kind==='kw'){const bev=!prefKw(owner,i.art);addKw(owner,i.art,owner===f.id&&i.art==='Adresse'?'privat':i.typ,i.wert,{bev,quelle:v.quelle,dienst:i.dienst||''});log(ownerName(owner)+': '+i.art+' '+i.wert+' hinzugefügt ('+src+')')}
    else if(i.kind==='geb'){const p=P(owner);if(p){p.geburtstag=i.wert;p.gebOJ=i.oj;log(pname(p)+': Geburtstag '+famVal(i)+' ('+src+')')}}
    else if(i.kind==='tag'){const o=recOf(owner);if(owner===f.id&&/hochzeit/i.test(i.tag.art))f.hochzeitstag=i.wert;else (o.tage=o.tage||[]).push(Object.assign({id:'t'+Date.now().toString(36)+i.id},i.tag));log(ownerName(owner)+': '+famLbl(i)+' '+famVal(i)+' ('+src+')')}
    else if(i.kind==='anrede'){if(owner===f.id){f.briefanrede=i.wert;log(fname(f)+': Ansprache „'+i.wert+'“ ('+src+')')}}
    else if(i.kind==='notiz'){const o=recOf(owner);o.notiz=(o.notiz?o.notiz+'\n\n':'')+i.wert;log(ownerName(owner)+': Notiz übernommen ('+src+')')}
    else if(i.kind==='org'){const p=P(owner);if(!p)return;const [on,fu]=i.wert.split(' · ');let o=S.org.find(o=>o.name.toLowerCase()===on.toLowerCase());if(!o){o={id:nextId(S.org,'O-',3),name:on,rechtsform:(on.match(/(GmbH|AG|SE|KG|e\.\s?V\.|UG|eG)$/)||[''])[0],branche:'',kategorie:'',status:'aktiv',notiz:''};S.org.push(o);log('Firma „'+on+'“ angelegt ('+src+')')}p.orgId=o.id;p.funktion=fu||'';log(pname(p)+': Firma '+i.wert+' ('+src+')')}});
  const rv=v.rec.geaendert;if(rv){stampRev(f,rv);pids.forEach(x=>x&&stampRev(P(x),rv))}
  pids.forEach(x=>x&&grpApply(v,P(x)));
  v.status='erledigt';v.ziel=f.id;syncLegacy();save();if(!quiet){render();toast('Haushalt '+fname(f)+' mit '+pids.filter(Boolean).length+' Personen übernommen')}return true}
Object.assign(V15_ACT,{
  famTake:d=>{const v=S.vorg.find(x=>x.id===d.v);famTake(v)},
  famDrop:d=>{const v=S.vorg.find(x=>x.id===d.v);v.status='erledigt';log('Vorgang '+v.id+' verworfen');save();render()},
  famAsOne:d=>{const v=S.vorg.find(x=>x.id===d.v);delete v.fam;v.rec.famNo=true;const m=matchRec(v.rec);v.ziel=m?m.id:'neu';v.grund=m?m.grund:'kein passender Kontakt gefunden';buildItems(v);save();render()}
});

/* ---------- V17: Änderungsdatum aus der Quelle übernehmen (vCard REV, Excel-Spalte) ---------- */
function revDate(s){s=String(s||'').trim();let m=s.match(/^(\d{4})-?(\d{2})-?(\d{2})(?:[T ](\d{2}):?(\d{2}))?/);if(m)return m[1]+'-'+m[2]+'-'+m[3]+(m[4]?' '+m[4]+':'+m[5]:'');
  m=s.match(/^(\d{1,2})\.(\d{1,2})\.(\d{2,4})(?:,?\s+(\d{1,2}):(\d{2}))?/);if(m){const y=m[3].length===2?'20'+m[3]:m[3];return y+'-'+z(m[2])+'-'+z(m[1])+(m[4]?' '+z(m[4])+':'+m[5]:'')}
  if(/^\d{5}(\.\d+)?$/.test(s)){const d=new Date(Date.UTC(1899,11,30)+parseFloat(s)*864e5);return d.toISOString().slice(0,10)}return ''}
const revTxt=d=>d?fmt(d.slice(0,10))+(d.length>10?', '+d.slice(11)+' Uhr':''):'';
function stampRev(o,d){if(!o||!d)return;if(!o.geaendert||o.geaendert<d)o.geaendert=d}

/* ---------- V18: Gruppen schon beim Import zuordnen ---------- */
function grpPick(pref,sel,chg){sel=sel||[];const c=chg?` data-chg="${chg[0]}" data-v="${chg[1]}"`:'';
  return `<div class="grp-pick" id="${pref}">${[...S.kats,...sel.filter(k=>!S.kats.includes(k))].map(k=>`<label class="chip"><input type="checkbox" class="${pref}-c" value="${esc(k)}" ${sel.includes(k)?'checked':''}${c}> ${esc(k)}${S.kats.includes(k)?'':' <span class="muted">(neu)</span>'}</label>`).join('')}<input type="text" class="${pref}-n" placeholder="neue Gruppe" aria-label="Neue Gruppe"${c}></div>`}
function grpRead(pref){const g=[...document.querySelectorAll('.'+pref+'-c:checked')].map(x=>x.value);const n=((document.querySelector('.'+pref+'-n')||{}).value||'').trim();
  if(n){if(!S.kats.includes(n)){S.kats.push(n);log('Gruppe „'+n+'“ angelegt')}g.push(n)}return [...new Set(g)]}
function grpApply(v,p){if(!p||!v||!(v.grp||[]).length)return;v.grp.forEach(g=>{if(!S.kats.includes(g)){S.kats.push(g);log('Gruppe „'+g+'“ angelegt')}});const before=grpOf(p);const add=v.grp.filter(g=>!before.includes(g));if(!add.length)return;setGrp(p,[...before,...add]);log(pname(p)+': zu Gruppe '+add.join(', ')+' hinzugefügt (Vorgang '+v.id+')')}
Object.assign(V15_CHG,{vGrp:el=>{const v=S.vorg.find(x=>x.id===el.dataset.v);if(!v)return;v.grp=grpRead('vg-'+v.id);save()}});
/*V15-END*/
