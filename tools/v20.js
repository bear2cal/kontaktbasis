/*V20-START*/
/* ---------- V20: Ehrentage (Kalender) und Auswertungen (Karte, Grafiken) ---------- */
const MON_K=['Jan','Feb','Mär','Apr','Mai','Jun','Jul','Aug','Sep','Okt','Nov','Dez'];
const ehrYear=d=>{if(!d)return 0;const y=+d.slice(0,4);return y<=1604||y===1900?0:y};
function ehrAll(){const out=[];const kindOf=a=>/geburt/i.test(a)?'geb':/hochzeit/i.test(a)?'hz':/namenstag/i.test(a)?'nt':'so';
  const push=(id,name,art,d,oj)=>{if(!d||d.length<10)return;out.push({id,name,art,kind:kindOf(art),md:d.slice(5,10),jahr:oj?0:ehrYear(d)})};
  S.per.filter(p=>!p.status||p.status==='aktiv').forEach(p=>{push(p.id,pname(p),'Geburtstag',p.geburtstag,p.gebOJ);(p.tage||[]).forEach(t=>push(p.id,pname(p),t.art==='Hochzeitstag'?'Hochzeitstag':tagTxt(t),t.datum,t.ohneJahr))});
  S.fam.forEach(f=>{const v=hhVornamen(f);const nm=fname(f)+(v?' ('+v+')':'');push(f.id,nm,'Hochzeitstag',f.hochzeitstag,false);(f.tage||[]).forEach(t=>push(f.id,nm,tagTxt(t),t.datum,t.ohneJahr))});
  const k=U.ehrK||'alle';return k==='alle'?out:out.filter(e=>e.kind===k)}
// ein Ehrentag im Jahr y als Datum, mit Jubiläumszahl
const ehrOn=(e,y)=>{const m=+e.md.slice(0,2),d=+e.md.slice(3,5);const dt=new Date(y,m-1,d);if(dt.getMonth()!==m-1)dt.setDate(0);return Object.assign({},e,{date:dt,n:e.jahr?y-e.jahr:0})};
const ehrRund=e=>e.n>0&&(e.kind==='hz'?[1,5,10,12.5,15,20,25,30,40,50,60,65,70].includes(e.n):(e.n%10===0||e.n===18));
const ehrTxt=e=>e.n>0?(e.kind==='geb'?'wird '+e.n:e.n+'. '+e.art):e.art;
function ehrRow(e,showMon){const dd=Math.round((e.date-TODAY)/864e5);
  return `<div class="row clickable" data-act="openRef" data-id="${e.id}"><div class="date-tile"><b>${e.date.getDate()}</b><span>${MON_K[e.date.getMonth()]}</span></div><div class="grow"><div class="t">${esc(e.name)}</div><div class="s">${esc(e.kind==='geb'?'Geburtstag':e.art)}${e.n>0?' · '+esc(ehrTxt(e)):''}${dd===0?' · heute':dd>0&&dd<=60?' · in '+dd+(dd===1?' Tag':' Tagen'):''}</div></div>${ehrRund(e)?'<span class="chip gold">rund</span>':''}</div>`}
function vEhrentage(){const sicht=U.ehrS||'tage';const y0=TODAY.getFullYear();const all=ehrAll();
  const kSeg=`<span class="seg sm-seg" role="group" aria-label="Art" style="flex-wrap:wrap">${[['alle','Alle'],['geb','Geburtstage'],['hz','Hochzeitstage'],['nt','Namenstage'],['so','Weitere']].map(([k,l])=>`<button data-act="ehrK" data-k="${k}" aria-pressed="${(U.ehrK||'alle')===k}">${l}</button>`).join('')}</span>`;
  const sSeg=`<span class="seg" role="group" aria-label="Zeitraum">${[['tage','Nächste Tage'],['monat','Monat'],['jahr','Jahr']].map(([k,l])=>`<button data-act="ehrS" data-k="${k}" aria-pressed="${sicht===k}">${l}</button>`).join('')}</span>`;
  let body='';
  if(sicht==='tage'){const n=U.ehrN||30;const end=new Date(TODAY);end.setDate(end.getDate()+n);
    const l=all.flatMap(e=>[ehrOn(e,y0),ehrOn(e,y0+1)]).filter(e=>e.date>=TODAY&&e.date<end).sort((a,b)=>a.date-b.date);
    body=`<div class="toolbar"><label class="s muted" for="ehrN">Zeitraum</label><select id="ehrN" data-chg="ehrN">${[7,14,30,60,90].map(x=>`<option value="${x}" ${x===n?'selected':''}>${x} Tage</option>`).join('')}</select><span class="s muted">${l.length} Ehrentage</span></div>
      <div class="panel"><div class="rows">${l.map(e=>ehrRow(e)).join('')||'<div class="empty">Keine Ehrentage in diesem Zeitraum.</div>'}</div></div>`}
  else if(sicht==='monat'){const mi=U.ehrM===undefined?y0*12+TODAY.getMonth():U.ehrM;const y=Math.floor(mi/12),m=mi%12;
    const l=all.map(e=>ehrOn(e,y)).filter(e=>e.date.getMonth()===m).sort((a,b)=>a.date-b.date);
    body=`<div class="toolbar"><button class="btn icon" data-act="ehrM" data-d="-1" aria-label="Voriger Monat">‹</button><b style="min-width:150px;text-align:center">${MON_L[m]} ${y}</b><button class="btn icon" data-act="ehrM" data-d="1" aria-label="Nächster Monat">›</button><span class="s muted">${l.length} Ehrentage</span></div>
      <div class="panel"><div class="rows">${l.map(e=>ehrRow(e)).join('')||'<div class="empty">Keine Ehrentage in diesem Monat.</div>'}</div></div>`}
  else{const y=U.ehrY||y0;
    body=`<div class="toolbar"><button class="btn icon" data-act="ehrY" data-d="-1" aria-label="Voriges Jahr">‹</button><b style="min-width:80px;text-align:center">${y}</b><button class="btn icon" data-act="ehrY" data-d="1" aria-label="Nächstes Jahr">›</button></div>
      <div class="ehr-year">${MON_L.map((mn,m)=>{const l=all.map(e=>ehrOn(e,y)).filter(e=>e.date.getMonth()===m).sort((a,b)=>a.date-b.date);
        return `<div class="panel ehr-mon"><div class="panel-h"><h3>${mn}</h3><span class="chip">${l.length}</span></div><div class="ehr-l">${l.map(e=>`<button class="ehr-i${ehrRund(e)?' rund':''}" data-act="openRef" data-id="${e.id}" title="${esc(e.name+' · '+(e.kind==='geb'?'Geburtstag':e.art)+(e.n>0?' · '+ehrTxt(e):''))}"><span class="mono">${String(e.date.getDate()).padStart(2,'0')}.</span> ${esc(e.name)}${e.kind!=='geb'?' <span class="muted">· '+esc(e.kind==='hz'?'Hochzeit':e.art)+'</span>':''}${e.n>0?' <span class="muted">('+e.n+')</span>':''}</button>`).join('')||'<span class="s muted">–</span>'}</div></div>`}).join('')}</div>`}
  return `<section class="view"><div class="view-head"><div><h1>Ehrentage</h1><div class="sub">Geburtstage, Hochzeitstage, Namenstage und weitere Tage aus allen Kontakten. Runde Tage sind markiert.</div></div></div>
   <div class="toolbar" style="flex-wrap:wrap">${sSeg}${kSeg}</div>${body}</section>`}
Object.assign(ACT,{ehrS:d=>{U.ehrS=d.k;render()},ehrK:d=>{U.ehrK=d.k;render()},
  ehrM:d=>{const y0=TODAY.getFullYear();U.ehrM=(U.ehrM===undefined?y0*12+TODAY.getMonth():U.ehrM)+(+d.d);render()},
  ehrY:d=>{U.ehrY=(U.ehrY||TODAY.getFullYear())+(+d.d);render()}});
CHG.ehrN=el=>{U.ehrN=+el.value;render()};

/* Auswertungen */
const awAge=p=>{const y=ehrYear(p.geburtstag);if(!y||p.gebOJ)return null;const b=new Date(y,+p.geburtstag.slice(5,7)-1,+p.geburtstag.slice(8,10));let a=TODAY.getFullYear()-y;if(new Date(TODAY.getFullYear(),b.getMonth(),b.getDate())>TODAY)a--;return a};
// Jede Zeile merkt sich, welche Kontakte dahinterstehen. Antippen öffnet sie als Auswahl unter Gruppen.
let AW_SETS={};
function awBars(title,rows,note){const max=Math.max(1,...rows.map(r=>r[1]));const tot=rows.reduce((s,r)=>s+r[1],0);const sets=AW_SETS[title];
  return `<div class="panel"><div class="panel-h"><h3>${esc(title)}</h3><span class="muted" style="font-size:.8rem">${tot} gesamt</span></div>
   <div class="aw-bars" role="table" aria-label="${esc(title)}">${rows.map(([l,n])=>{const go=sets&&n&&sets[l];return `<div class="aw-r${go?' aw-go':''}" role="row" title="${esc(l)}: ${n}${go?' · antippen für die Auswahl unter Gruppen':''}"${go?` data-act="awPick" data-s="${esc(title)}" data-l="${esc(l)}" tabindex="0"`:''}><span class="aw-l" role="cell">${esc(l)}</span><span class="aw-t" role="cell"><i style="width:${n?Math.max(1.5,n/max*100):0}%"></i></span><span class="aw-v num" role="cell">${n}</span></div>`}).join('')}</div>${note?`<div class="s muted">${note}</div>`:''}</div>`}
// zählt je Schlüssel; mit set (Titel des Diagramms) werden die IDs je Zeile gemerkt. keyFn darf auch eine Liste liefern (z. B. mehrere Gruppen).
const awCount=(list,keyFn,order,set)=>{const m=new Map();const ids=new Map();(order||[]).forEach(k=>m.set(k,0));list.forEach(x=>{[].concat(keyFn(x)).forEach(k=>{if(k===null||k===undefined||k==='')return;m.set(k,(m.get(k)||0)+1);if(set&&x&&x.id){if(!ids.has(k))ids.set(k,[]);ids.get(k).push(x.id)}})});
  if(set){AW_SETS[set]=AW_SETS[set]||{};ids.forEach((v,k)=>{AW_SETS[set][k]=v})}const r=[...m.entries()];r.set=set;return r};
const awTop=(rows,n)=>{const set=rows.set;const s=rows.sort((a,b)=>b[1]-a[1]);if(s.length<=n)return s;const rest=s.slice(n-1).reduce((t,r)=>t+r[1],0);
  if(set&&AW_SETS[set])AW_SETS[set]['Übrige']=[...new Set(s.slice(n-1).flatMap(([k])=>AW_SETS[set][k]||[]))];return [...s.slice(0,n-1),['Übrige',rest]]};
// Ort für die Karte: PLZ und Land aus der bevorzugten Adresse
function awLoc(x){let a='';const t=x.id[0];
  if(t==='F'){if(x.plz)return {plz:x.plz,ort:capW(x.ort||''),iso:landIso(x.land)||'DE'};a=tAdr(x.id)}else if(t==='P')a=pAdr(x);else a=tAdr(x.id);
  const n=a&&normAdrStr(a);return n?{plz:n.plz,ort:n.ort,iso:landIso(n.land)||'DE'}:null}
function awList(){const t=U.awT||'P';return t==='P'?S.per.filter(p=>!p.status||p.status==='aktiv'):t==='F'?S.fam.filter(f=>members(f).length):S.org}
function vAuswertung(){AW_SETS={};const t=U.awT||'P';const l=awList();const locs=l.map(awLoc);const ohne=locs.filter(x=>!x).length;
  const seg=`<span class="seg" role="group" aria-label="Auswertung für">${[['P','Personen'],['F','Haushalte'],['O','Firmen']].map(([k,lb])=>`<button data-act="awT" data-k="${k}" aria-pressed="${t===k}">${lb}</button>`).join('')}</span>`;
  const orte=awTop(awCount(l,x=>{const c=awLoc(x);return c?c.ort||c.plz:null},null,'Orte'),10);
  let charts='';
  if(t==='P'){const ages=l.map(awAge);const unk=ages.filter(a=>a===null).length;const byAge=new Map(l.map(p=>[p.id,awAge(p)]));
    const grp=a=>a===null?null:a<10?'0–9':a<18?'10–17':a<30?'18–29':a<40?'30–39':a<50?'40–49':a<60?'50–59':a<70?'60–69':a<80?'70–79':'80+';
    charts=awBars('Alter',awCount(l,p=>grp(byAge.get(p.id)),['0–9','10–17','18–29','30–39','40–49','50–59','60–69','70–79','80+'],'Alter'),unk?unk+' ohne Geburtsjahr nicht gezählt.':'')+
      awBars('Geburtstage je Monat',awCount(l.filter(p=>p.geburtstag),p=>MON_K[+p.geburtstag.slice(5,7)-1],MON_K,'Geburtstage je Monat'))+
      awBars('Gruppen',awTop(awCount(l,p=>grpOf(p),null,'Gruppen'),10))}
  else if(t==='F'){const y0=TODAY.getFullYear();const hz=l.filter(f=>ehrYear(f.hochzeitstag));
    charts=awBars('Größe der Haushalte',awCount(l,f=>{const n=members(f).length;return n>=5?'5 und mehr':n===1?'1 Person':n+' Personen'},['1 Person','2 Personen','3 Personen','4 Personen','5 und mehr'],'Größe der Haushalte'))+
      awBars('Ehejahre',awCount(hz,f=>{const n=y0-ehrYear(f.hochzeitstag);return n<5?'0–4':n<10?'5–9':n<20?'10–19':n<30?'20–29':n<40?'30–39':n<50?'40–49':'50+'},['0–4','5–9','10–19','20–29','30–39','40–49','50+'],'Ehejahre'),(l.length-hz.length)+' Haushalte ohne Hochzeitstag.')+
      awBars('Hochzeitstage je Monat',awCount(hz,f=>MON_K[+f.hochzeitstag.slice(5,7)-1],MON_K,'Hochzeitstage je Monat'))+
      (()=>{const r=hz.map(f=>({f,n:y0-ehrYear(f.hochzeitstag)})).filter(x=>[10,20,25,30,40,50,60,65,70].includes(x.n)).sort((a,b)=>a.f.hochzeitstag.slice(5).localeCompare(b.f.hochzeitstag.slice(5)));
        return `<div class="panel"><div class="panel-h"><h3>Runde Hochzeitstage ${y0}</h3></div><div class="rows">${r.map(x=>`<div class="row clickable" data-act="openRef" data-id="${x.f.id}"><div class="grow"><div class="t">${esc(fname(x.f))}</div><div class="s">${fmt(y0+x.f.hochzeitstag.slice(4))} · ${x.n}. Hochzeitstag</div></div></div>`).join('')||'<div class="empty">Keine in diesem Jahr.</div>'}</div></div>`})()}
  else{charts=awBars('Branchen',awTop(awCount(l,o=>o.branche||'ohne Angabe',null,'Branchen'),10))+awBars('Ansprechpartner je Firma',awCount(l,o=>{const n=S.per.filter(p=>p.orgId===o.id).length;return n>=3?'3 und mehr':String(n)},['0','1','2','3 und mehr'],'Ansprechpartner je Firma'),'Bei Firmen zeigt die Auswahl unter Gruppen deren Ansprechpartner.')}
  return `<section class="view"><div class="view-head"><div><h1>Auswertungen</h1><div class="sub">${l.length} ${t==='P'?'Personen':t==='F'?'Haushalte':'Firmen'}</div></div></div>
   <div class="toolbar">${seg}</div>
   <div class="panel"><div class="panel-h"><h3>Wo sie wohnen</h3><span class="muted" style="font-size:.8rem" id="awGeo"></span></div>
    <div id="awMap" class="aw-map" role="img" aria-label="Karte mit der Verteilung nach Postleitzahl"></div>
    <div class="s muted">Ein Kreis je Postleitzahl, größer bei mehr Kontakten. Klick auf einen Kreis öffnet den Ort auch in Google Maps. Die App fragt nur Postleitzahl und Land bei OpenStreetMap ab, keine Namen.${ohne?' '+ohne+' ohne lesbare Adresse.':''}</div></div>
   <div class="s muted">Tippe auf eine Zeile, um die Kontakte dahinter unter Gruppen als Auswahl zu öffnen. Dort kannst du sie exportieren, anschreiben oder einer Gruppe zuordnen.</div>
   <div class="aw-grid">${awBars('Orte',orte)}${charts}</div></section>`}
Object.assign(ACT,{awT:d=>{U.awT=d.k;render()},
  awPick:d=>{const ids=(AW_SETS[d.s]||{})[d.l]||[];if(!ids.length)return;const k=U.awT||'P';const a=auDef();
    Object.assign(a,{kats:[],ring:'',dist:'',reach:'',ex:[],rules:[],unit:k==='F'?'fam':'per',pick:{label:d.s+': '+d.l,kind:k,ids:ids.slice()}});
    U.gtab='auswahl';go('gruppen');toast(ids.length+(k==='F'?' Haushalte':k==='O'?' Firmen':' Personen')+' als Auswahl unter Gruppen')},
  auPickOff:()=>{const a=auDef();delete a.pick;a.ex=[];render()}});
let AW_MAP=null,AW_RUN=0;
function awLeaflet(){if(window.L)return Promise.resolve();return new Promise((res,rej)=>{const c=document.createElement('link');c.rel='stylesheet';c.href='vendor/leaflet/leaflet.css';document.head.appendChild(c);const s=document.createElement('script');s.src='vendor/leaflet/leaflet.js';s.onload=res;s.onerror=()=>rej(new Error('Karte nicht geladen'));document.head.appendChild(s)})}
const AW_GKEY='kb-geo-plz';
function awGeoCache(){try{return JSON.parse(localStorage.getItem(AW_GKEY)||'{}')}catch(e){return {}}}
function awAfter(){const el=document.getElementById('awMap');if(!el)return;const run=++AW_RUN;
  awLeaflet().then(()=>{if(run!==AW_RUN||!document.getElementById('awMap'))return;
    if(AW_MAP){try{AW_MAP.remove()}catch(e){}}AW_MAP=L.map('awMap',{scrollWheelZoom:false}).setView([51.2,10.4],6);
    if(dienst('karte'))L.tileLayer('https://tile.openstreetmap.org/{z}/{x}/{y}.png',{maxZoom:18,attribution:'© OpenStreetMap'}).addTo(AW_MAP);else AW_MAP.attributionControl.addAttribution('Kartenbilder ausgeschaltet (Einstellungen › Online-Dienste)');
    const by=new Map();awList().map(awLoc).filter(Boolean).forEach(x=>{const k=x.iso+':'+x.plz;const o=by.get(k)||{k,plz:x.plz,ort:x.ort,iso:x.iso,n:0};o.n++;by.set(k,o)});
    const cache=awGeoCache();const layer=L.layerGroup().addTo(AW_MAP);const pts=[];
    const cs=getComputedStyle(document.documentElement);const col=cs.getPropertyValue('--accent').trim()||'#1D7482';const ring=cs.getPropertyValue('--surface').trim()||'#fff';
    const draw=o=>{const c=cache[o.k];if(!c)return;pts.push(c);const g='https://www.google.com/maps/search/?api=1&query='+encodeURIComponent(o.plz+' '+o.ort+(o.iso!=='DE'?' '+o.iso:''));
      L.circleMarker(c,{radius:5+Math.sqrt(o.n)*4,color:ring,weight:2,fillColor:col,fillOpacity:.75}).bindTooltip(esc(o.plz+' '+o.ort)+': '+o.n).bindPopup(`<b>${esc(o.plz+' '+o.ort)}</b><br>${o.n} ${o.n===1?'Kontakt':'Kontakte'}<br><a href="${g}" target="_blank" rel="noopener">In Google Maps öffnen</a>`).addTo(layer)};
    const fit=()=>{if(pts.length)AW_MAP.fitBounds(pts,{padding:[30,30],maxZoom:10})};
    const todo=dienst('geo')?[...by.values()].filter(o=>!(o.k in cache)):[];[...by.values()].forEach(draw);fit();
    const info=document.getElementById('awGeo');const say=()=>{if(info)info.textContent=todo.length?'Orte werden gesucht: noch '+todo.length:''};say();
    (async()=>{for(const o of todo.slice()){if(run!==AW_RUN)return;
      try{const r=await fetch('https://nominatim.openstreetmap.org/search?format=json&limit=1&postalcode='+encodeURIComponent(o.plz)+'&countrycodes='+o.iso.toLowerCase());const j=await r.json();cache[o.k]=j&&j[0]?[+j[0].lat,+j[0].lon]:0}catch(e){cache[o.k]=0}
      try{localStorage.setItem(AW_GKEY,JSON.stringify(cache))}catch(e){}todo.shift();say();draw(o);fit();await new Promise(r=>setTimeout(r,1100))}})()
  }).catch(e=>{el.innerHTML='<div class="empty">'+esc(e.message)+'</div>'})}
/* ---------- Anlässe gehen in Gruppen auf: beim Export Anlass und Datum mitspeichern ---------- */
function anlBox(){const v=U.av||(U.av={on:false,n:'',d:T});
  // beim Wechsel des Formats steht der alte Dialog noch im DOM: Eingaben übernehmen
  if($('#av-on')){v.on=$('#av-on').checked;v.n=$('#av-n').value;v.d=$('#av-d').value||v.d}
  return `<div class="fieldset anl-box" style="margin-top:10px"><label class="checks" style="display:flex;gap:8px;align-items:center"><input type="checkbox" id="av-on" data-chg="avOn" ${v.on?'checked':''}> <span>Als Anlass vermerken, damit bei jedem Kontakt steht, was er bekommen hat</span></label>
   <div class="form au-form" id="av-f" ${v.on?'':'hidden'}><label for="av-n">Anlass</label><input type="text" id="av-n" data-chg="avN" value="${esc(v.n)}" placeholder="z. B. Weihnachtskarten 2026"><label for="av-d">Datum</label><input type="date" id="av-d" data-chg="avD" value="${esc(v.d||T)}"></div></div>`}
CHG.avOn=el=>{U.av=U.av||{};U.av.on=el.checked;const f=$('#av-f');if(f)f.hidden=!el.checked;if(el.checked&&$('#av-n'))$('#av-n').focus()};
CHG.avN=el=>{U.av=U.av||{};U.av.n=el.value};CHG.avD=el=>{U.av=U.av||{};U.av.d=el.value};
// legt den Anlass mit allen exportierten Empfängern an; je Zeile Haushalt oder Person
function anlVermerk(){const v=U.av||{};const on=$('#av-on');if(!on||!on.checked)return null;const name=(($('#av-n')||{}).value||v.n||'').trim();
  if(!name){toast('Kein Anlass vermerkt: bitte einen Namen eintragen');return null}const datum=(($('#av-d')||{}).value||v.d||T);if(S.anl.some(a=>a.name===name&&a.datum===datum))return null;
  let rows=auRows();if(U.auFmt==='post')rows=rows.filter(x=>x.PLZ);if(U.auFmt==='mail')rows=rows.filter(x=>x['E-Mail']);
  const kanal=U.auFmt==='mail'?'E-Mail':'Post';const ids=[...new Set(rows.map(r=>r.ID))];if(!ids.length)return null;
  const nF=ids.filter(x=>x[0]==='F').length;let id='A-'+datum.slice(0,7);let k=2;while(A(id))id='A-'+datum.slice(0,7)+'-'+(k++);
  S.anl.push({id,name,datum,art:U.auFmt==='mail'?'Rundmail':'Einladung',ebene:nF*2>=ids.length?'F':'P',status:'versendet',von:U.user});
  ids.forEach(x=>S.teil.push({a:id,typ:x[0]==='F'?'F':'P',id:x,kanal,datum,rueck:'offen'}));
  log('Anlass „'+name+'“ vermerkt: '+ids.length+' Empfänger ('+kanal+')');U.av={on:false,n:'',d:T};save();setTimeout(()=>toast('Als Anlass „'+name+'“ vermerkt'),900);return id}
ACT.anlDel=d=>{const a=A(d.id);if(!a)return;const n=S.teil.filter(t=>t.a===a.id).length;
  modal('Vermerk löschen?',`<div>„${esc(a.name)}“ mit ${n} Empfängern und ihren Rückmeldungen wird entfernt. Die Kontakte selbst bleiben.</div>`,`<button class="btn" data-act="close">Abbrechen</button><button class="btn danger" data-act="anlDelDo" data-id="${a.id}">Löschen</button>`)};
ACT.anlDelDo=d=>{const a=A(d.id);if(!a)return;S.anl=S.anl.filter(x=>x.id!==a.id);S.teil=S.teil.filter(t=>t.a!==a.id);log('Anlass „'+a.name+'“ entfernt');U.aSel=null;save();closeModal();render();toast('Entfernt')};
/* ---------- Bilder: Profilbild, Firmenlogo, Haushaltsbild (nur Miniaturen, liegen im Blatt „Bilder“) ---------- */
const BILD_GR={P:[112,112,'cover'],F:[112,112,'cover'],O:[112,112,'contain']};
function bildOf(id){if(!id||!S.bild)return '';const b=S.bild.find(x=>x.id===id);return b&&b.bild||''}
function setBild(id,url){S.bild=S.bild||[];const b=S.bild.find(x=>x.id===id);if(!url){S.bild=S.bild.filter(x=>x.id!==id);return}if(b)b.bild=url;else S.bild.push({id,bild:url})}
// Kreis (Person), abgerundetes Quadrat (Firma), Rechteck (Haushalt); ohne Bild die Initialen wie bisher
function av(id,txt,cls){const b=bildOf(id);const k=(id||'')[0];const c=(cls||(k==='F'?'fam':k==='O'?'fam org':''))+(b?' pic':'');
  return `<div class="avatar ${c}"${k==='O'&&!b?' style="border-radius:6px"':''}>${b?`<img src="${b}" alt="" loading="lazy">`:esc(txt)}</div>`}
function avBtn(id,txt){const k=id[0];const wer=k==='P'?'Profilbild':k==='O'?'Logo':'Bild des Haushalts';
  return `<button type="button" class="avatar-btn" data-act="bildDlg" data-id="${id}" aria-label="${wer} ${bildOf(id)?'ändern':'hinzufügen'}" title="${wer} ${bildOf(id)?'ändern':'hinzufügen'}">${av(id,txt)}<span class="cam" aria-hidden="true"><svg viewBox="0 0 24 24" width="12" height="12" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><path d="M4 8h3l2-2.5h6L17 8h3v11H4z"/><circle cx="12" cy="13" r="3.5"/></svg></span></button>`}
// Datei oder data:-URL auf Miniaturgröße bringen (JPEG, Personen leicht nach oben versetzt, Logos unbeschnitten auf Weiß)
function bildKlein(src,kind,min){return new Promise((res,rej)=>{const img=new Image();const web=typeof src==='string'&&/^https?:/.test(src);if(web)img.crossOrigin='anonymous';img.onload=()=>{try{const [W,H,fit]=BILD_GR[kind]||BILD_GR.P;const c=document.createElement('canvas');c.width=W;c.height=H;const g=c.getContext('2d');g.fillStyle='#fff';g.fillRect(0,0,W,H);
    const iw=img.naturalWidth,ih=img.naturalHeight;if(!iw||!ih)throw new Error('Bild ist leer');if(min&&iw<min&&ih<min)throw new Error('Bild zu klein');let sw=iw,sh=ih,sx=0,sy=0,dx=0,dy=0,dw=W,dh=H;
    if(fit==='cover'){const r=Math.max(W/iw,H/ih);sw=W/r;sh=H/r;sx=(iw-sw)/2;sy=(ih-sh)*(kind==='P'&&ih>iw?.3:.5)}
    else{const r=Math.min(W/iw,H/ih)*.9;dw=iw*r;dh=ih*r;dx=(W-dw)/2;dy=(H-dh)/2}
    g.imageSmoothingQuality='high';g.drawImage(img,sx,sy,sw,sh,dx,dy,dw,dh);res(c.toDataURL('image/jpeg',.74))}catch(e){rej(e)}};img.onerror=()=>rej(new Error('Bild konnte nicht gelesen werden'));
  img.src=typeof src==='string'?src:URL.createObjectURL(src)})}
function bildDlg(id){const o=anyObj(id);if(!o)return;const k=id[0];const b=bildOf(id);const wer=k==='P'?'Profilbild':k==='O'?'Firmenlogo':'Bild des Haushalts';
  const tipp=k==='F'?'Am schönsten ist ein Bild, auf dem möglichst viele aus dem Haushalt zu sehen sind. Es wird quadratisch aus der Mitte zugeschnitten und auf 112 × 112 Pixel verkleinert, damit es in der Liste genauso groß ist wie alle anderen.':k==='O'?'Das Logo wird nicht beschnitten, sondern auf weißem Grund auf 112 × 112 Pixel verkleinert.':'Das Bild wird quadratisch auf 112 × 112 Pixel zugeschnitten.';
  modal(wer+': '+ownerName(id),`<div class="bild-dlg"><div class="bild-prev ${k==='F'?'wide':k==='O'?'org':''}">${b?`<img src="${b}" alt="${esc(wer)}">`:`<span>${esc(initials(ownerName(id)))}</span>`}</div>
    <div class="s muted">${tipp} So bleibt die Mappe klein (wenige KB je Bild).</div>
    <label class="btn primary" style="align-self:flex-start">${b?'Anderes Bild wählen …':'Bild wählen …'}<input type="file" id="bild-file" accept="image/*" data-chg="bildFile" data-id="${id}" hidden></label></div>`,
   `${b?`<button class="btn danger" data-act="bildDel" data-id="${id}">Entfernen</button>`:''}<span class="spacer"></span><button class="btn" data-act="close">Fertig</button>`)}
ACT.bildDlg=d=>bildDlg(d.id);
ACT.bildDel=d=>{setBild(d.id,'');log(ownerName(d.id)+': Bild entfernt');save();closeModal();render();toast('Bild entfernt')};
CHG.bildFile=el=>{const f=el.files&&el.files[0];const id=el.dataset.id;if(!f)return;const url=URL.createObjectURL(f);const img=new Image();
  img.onload=()=>cropDlg(id,img);img.onerror=()=>toast('Bild konnte nicht gelesen werden');img.src=url};
// Ausschnitt wählen: verschieben (ziehen), vergrößern (Regler, Mausrad, zwei Finger); erst danach verkleinert speichern
const CROP_V=240;
function cropDlg(id,img){const k=id[0];const iw=img.naturalWidth,ih=img.naturalHeight;const fit=k==='O'?'contain':'cover';
  const s0=fit==='cover'?Math.max(CROP_V/iw,CROP_V/ih):Math.min(CROP_V/iw,CROP_V/ih)*.9;
  const c=U.crop={id,img,k,s0,z:1,x:0,y:0};if(k==='P'&&ih>iw)c.y=(ih*s0-CROP_V)*.2;cropClamp();
  modal('Ausschnitt wählen',`<div class="crop-wrap"><div class="crop ${k==='P'?'round':''} ${k==='O'?'org':''}" id="crop" role="img" aria-label="Vorschau des Ausschnitts" tabindex="0"><img id="crop-img" src="${img.src}" alt="" draggable="false"></div>
    <label class="crop-z"><span aria-hidden="true">−</span><input type="range" id="crop-z" min="1" max="5" step="0.01" value="1" aria-label="Vergrößern"><span aria-hidden="true">+</span></label>
    <div class="s muted">Bild mit Maus oder Finger verschieben, mit dem Regler, dem Mausrad oder zwei Fingern vergrößern. ${k==='P'?'Am besten so, dass das Gesicht die Fläche gut ausfüllt.':k==='F'?'Am besten so, dass möglichst viele gut zu sehen sind.':'Das Logo darf Rand haben.'}</div></div>`,
   `<button class="btn" data-act="cropBack" data-id="${id}">Abbrechen</button><span class="spacer"></span><button class="btn primary" data-act="cropOk">Übernehmen</button>`);
  cropDraw();const el=$('#crop');const pts=new Map();let last=null,pinch=0;
  el.addEventListener('pointerdown',e=>{el.setPointerCapture(e.pointerId);pts.set(e.pointerId,[e.clientX,e.clientY]);last=[e.clientX,e.clientY];if(pts.size===2){const [a,b]=[...pts.values()];pinch=Math.hypot(a[0]-b[0],a[1]-b[1])}});
  el.addEventListener('pointermove',e=>{if(!pts.has(e.pointerId))return;pts.set(e.pointerId,[e.clientX,e.clientY]);
    if(pts.size===2){const [a,b]=[...pts.values()];const d=Math.hypot(a[0]-b[0],a[1]-b[1]);if(pinch){cropZoom(c.z*d/pinch)}pinch=d;return}
    c.x+=e.clientX-last[0];c.y+=e.clientY-last[1];last=[e.clientX,e.clientY];cropClamp();cropDraw()});
  const up=e=>{pts.delete(e.pointerId);pinch=0;const r=[...pts.values()][0];last=r||null};el.addEventListener('pointerup',up);el.addEventListener('pointercancel',up);
  el.addEventListener('wheel',e=>{e.preventDefault();cropZoom(c.z*(e.deltaY<0?1.08:1/1.08))},{passive:false});
  el.addEventListener('keydown',e=>{const m={ArrowLeft:[-8,0],ArrowRight:[8,0],ArrowUp:[0,-8],ArrowDown:[0,8]}[e.key];if(m){e.preventDefault();c.x+=m[0];c.y+=m[1];cropClamp();cropDraw()}else if(e.key==='+'||e.key==='='){cropZoom(c.z*1.1)}else if(e.key==='-'){cropZoom(c.z/1.1)}});
  $('#crop-z').addEventListener('input',e=>cropZoom(+e.target.value))}
function cropBox(){const c=U.crop;const s=c.s0*c.z;const dw=c.img.naturalWidth*s,dh=c.img.naturalHeight*s;return{dw,dh,l:(CROP_V-dw)/2+c.x,t:(CROP_V-dh)/2+c.y}}
function cropClamp(){const c=U.crop;const s=c.s0*c.z;const dw=c.img.naturalWidth*s,dh=c.img.naturalHeight*s;
  const mx=Math.abs(dw-CROP_V)/2+(c.k==='O'?CROP_V*.3:0),my=Math.abs(dh-CROP_V)/2+(c.k==='O'?CROP_V*.3:0);c.x=Math.max(-mx,Math.min(mx,c.x));c.y=Math.max(-my,Math.min(my,c.y))}
function cropZoom(z){const c=U.crop;if(!c)return;const z0=c.z;c.z=Math.max(1,Math.min(5,z));c.x*=c.z/z0;c.y*=c.z/z0;cropClamp();cropDraw();const r=$('#crop-z');if(r&&+r.value!==c.z)r.value=c.z}
function cropDraw(){const i=$('#crop-img');if(!i||!U.crop)return;const b=cropBox();i.style.width=b.dw+'px';i.style.height=b.dh+'px';i.style.left=b.l+'px';i.style.top=b.t+'px'}
ACT.cropBack=d=>{U.crop=null;bildDlg(d.id)};
ACT.cropOk=()=>{const c=U.crop;if(!c)return;const W=BILD_GR[c.k][0];const r=W/CROP_V;const cv=document.createElement('canvas');cv.width=W;cv.height=W;const g=cv.getContext('2d');g.fillStyle='#fff';g.fillRect(0,0,W,W);
  const b=cropBox();g.imageSmoothingQuality='high';g.drawImage(c.img,b.l*r,b.t*r,b.dw*r,b.dh*r);const url=cv.toDataURL('image/jpeg',.74);const id=c.id;U.crop=null;try{URL.revokeObjectURL(c.img.src)}catch(e){}
  const had=!!bildOf(id);setBild(id,url);log(ownerName(id)+': '+(id[0]==='O'?'Logo':'Bild')+(had?' geändert':' hinzugefügt'));save();bildDlg(id);render();toast('Bild gespeichert ('+Math.max(1,Math.round(url.length*3/4/1024))+' KB)')};
// Profilbild aus einer vCard: wird beim Einlesen verkleinert und im Eingang zur Freigabe angeboten
function vcfFoto(key,val){if(/^data:image\//i.test(val))return val;if(/^https?:/i.test(val))return '';const ty=((key.match(/TYPE=([A-Z]+)/)||[])[1]||'JPEG').toLowerCase();return /ENCODING=B|BASE64/.test(key)||/^[A-Za-z0-9+/=\s]+$/.test(val)?'data:image/'+(ty==='jpg'?'jpeg':ty)+';base64,'+val.replace(/\s+/g,''):''}
function vorgFoto(v,raw){delete v.rec.foto;if(!raw)return;const z=v.ziel;const k=z&&/^O-|neu-org/.test(z)?'O':'P';
  bildKlein(raw,k).then(url=>{v.foto=url;const i=(v.items||[]).find(x=>x.kind==='foto');if(i&&/^[PO]-/.test(z)&&bildOf(z)===url)i.status='gleich';save();if(U.view==='pruefen')render()},()=>{const i=(v.items||[]).find(x=>x.kind==='foto');if(i){i.status='verworfen';i.neu='Bild nicht lesbar'}save()})}
// Firmenlogo aus dem Netz: nur wenn es sich laden und verkleinern lässt, sonst fällt der Vorschlag still weg
// Mehrere Quellen der Reihe nach; das erste Bild, das sich laden lässt und groß genug ist, wird vorgeschlagen
function vorgLogo(v,srcs,o,quiet){srcs=[].concat(srcs).filter(Boolean);let klein=0,fehl=0;const host=u=>/^data:/.test(u)?'Wikidata':/wikimedia/.test(u)?'Wikidata':/apple-touch-icon/.test(u)?'Symbol der Webseite':/duckduckgo/.test(u)?'Symbol der Webseite (über DuckDuckGo)':'Symbol der Webseite';
  const done=()=>{if(typeof renderShell==='function')renderShell();if(U.view==='pruefen'||U.view==='kontakte')render()};
  const next=i=>{if(i>=srcs.length){const why=klein&&!fehl?'nur zu kleine Symbole gefunden':klein?'Symbole zu klein oder nicht ladbar':'Logo nicht ladbar';
      if(o)firmInfo(o,{logo:'kein Logo ('+why+')'});v.items=(v.items||[]).filter(x=>x.kind!=='foto');if(!v.items.length){const n=S.vorg.indexOf(v);if(n>=0)S.vorg.splice(n,1)}
      if(o)log('Firmenrecherche „'+o.name+'“: kein Logo ('+why+')');save();done();if(o&&!quiet)toast('Kein passendes Logo für '+o.name+' gefunden: '+why+'. Bitte von Hand ergänzen.');return}
    bildKlein(srcs[i],'O',32).then(url=>{v.foto=url;const it=(v.items||[]).find(x=>x.kind==='foto');if(it)it.neu='Logo aus '+host(srcs[i]);if(o)firmInfo(o,{logo:'Logo aus '+host(srcs[i])+' vorgeschlagen'});save();done()},e=>{if(/klein/.test(e&&e.message))klein++;else fehl++;next(i+1)})};
  next(0)}
const demoLogo=(t,c)=>'data:image/svg+xml,'+encodeURIComponent(`<svg xmlns="http://www.w3.org/2000/svg" width="240" height="120"><rect width="240" height="120" rx="14" fill="${c}"/><text x="120" y="74" font-family="Helvetica,Arial,sans-serif" font-size="40" font-weight="700" fill="#fff" text-anchor="middle">${t}</text></svg>`);
if(typeof FIRMEN_NETZ!=='undefined')[['audi','Audi','#3d4650'],['siemens','Siemens','#0f7c80'],['bosch','Bosch','#9b1c1c'],['sap','SAP','#1f5fae'],['deutsche bahn','DB','#b3262a']].forEach(([k,n,c])=>{if(FIRMEN_NETZ[k])FIRMEN_NETZ[k].logo=demoLogo(n,c)});
// Viele Bilder auf einmal (z. B. Export aus Lightroom oder Fotos): Zuordnung über den Dateinamen, jedes Bild zur Freigabe
function bilderBody(){return `<input type="file" id="bi-files" accept="image/*" multiple aria-label="Bilder wählen">
  <div class="s muted">Der Dateiname sagt, zu wem ein Bild gehört: „Miriam Brandt.jpg“, „Brandt, Miriam.jpg“, „Familie Brandt.jpg“ oder der Firmenname. Aus Lightroom: Bilder auswählen, Exportieren, Dateibenennung „Titel“ oder „Personen“, Bildgröße klein. Aus Fotos am Mac: Bilder auswählen, Ablage › Exportieren, Dateiname „Titel“. Jedes Bild wird verkleinert und im Eingang einzeln zur Freigabe vorgelegt.</div>
  <div id="bi-res"></div>`}
function bildZiel(datei){const n=fold(datei.replace(/\.[a-z0-9]+$/i,'').replace(/[_]+/g,' ').replace(/\s*[-(]\s*\d+\)?$/,'').replace(/\s+\d+$/,'').trim());if(!n)return null;
  const f2=s=>fold(s).replace(/\s+/g,' ').trim();
  const p=S.per.find(p=>[p.vorname+' '+p.nachname,p.nachname+', '+p.vorname,p.nachname+' '+p.vorname,p.nachname+','+p.vorname,p.spitzname?p.spitzname+' '+p.nachname:''].filter(Boolean).some(x=>f2(x)===n));if(p)return p.id;
  const f=S.fam.find(f=>[fname(f),'familie '+f.name,'family '+f.name,'haushalt '+f.name].some(x=>f2(x)===n));if(f)return f.id;
  const rf=s=>s.replace(/\s+(gmbh|ag|kg|ug|se|e\.?\s?v\.?|gmbh & co\.? kg)$/,'').trim();const o=S.org.find(o=>f2(o.name)===n||rf(f2(o.name))===rf(n));if(o)return o.id;return null}
function bilderDo(){const files=[...((($('#bi-files')||{}).files)||[])];if(!files.length){toast('Bitte Bilder wählen');return}
  const ok=[],nein=[];files.forEach(f=>{const id=bildZiel(f.name);if(id)ok.push([f,id]);else nein.push(f.name)});
  const nid=()=>'V-'+String((S.vorg.length?Math.max(...S.vorg.map(x=>+x.id.slice(2)||0)):0)+1).padStart(3,'0');
  const jobs=ok.map(([f,id])=>{const lbl=id[0]==='O'?'Firmenlogo':id[0]==='F'?'Bild des Haushalts':'Profilbild';
    const v={id:nid(),datum:T,quelle:'Bilder',von:U.user,text:'Bild „'+f.name+'“',rec:{vorname:'',nachname:'',titel:'',org:'',funktion:'',emails:[],phones:[],adressen:[],web:'',geburtstag:''},ziel:id,grund:'Dateiname passt',status:'offen',items:[{id:'i'+(++itN),status:'offen',kind:'foto',label:lbl,neu:f.name}]};S.vorg.push(v);
    return bildKlein(f,id[0]).then(url=>{v.foto=url;if(bildOf(id)===url){v.items[0].status='gleich';v.status='erledigt'}},()=>{v.items[0].status='verworfen';v.status='erledigt'})});
  if(ok.length)log(ok.length+' Bilder in den Eingang gelegt'+(nein.length?', '+nein.length+' ohne Zuordnung':''));
  Promise.all(jobs).then(()=>{save();if(!nein.length){closeModal();U.ptab='neu';go('pruefen');toast(ok.length+' Bilder zur Freigabe im Eingang');return}
    const r=$('#bi-res');if(r)r.innerHTML=`<div class="checkbox-line ${ok.length?'okline':'warnline'}" style="margin-top:8px">${ok.length} Bilder zugeordnet und im Eingang. ${nein.length} ohne passenden Kontakt: ${esc(nein.slice(0,12).join(', '))}${nein.length>12?' …':''}. Bitte diese Dateien umbenennen oder einzeln beim Kontakt hinzufügen.</div>`;render()})}
/* ---------- Online-Dienste: eine Liste mit Zweck und Schalter je Dienst (Einstellungen › App & Sicherung) ---------- */
const NETZDIENSTE=[
 ['plz','OpenPLZ','Ort zur Postleitzahl prüfen (Datenpflege › Adressen)','nur Postleitzahlen'],
 ['geo','Nominatim (OpenStreetMap)','Orte für die Karte unter Auswertungen finden','Postleitzahl und Land'],
 ['karte','OpenStreetMap-Karten','Kartenbilder unter Auswertungen','welcher Kartenausschnitt angesehen wird'],
 ['wd','Wikidata und Wikimedia Commons','Firmendaten und Firmenlogo','nur der Firmenname'],
 ['logo','Firmen-Webseite und DuckDuckGo','Firmensymbol, wenn Wikidata keins hat','nur die Firmen-Domain']];
function dienst(k){return !(S.dienste&&S.dienste[k]===false)}
function dienstePanel(){return `<div class="panel" id="dienste"><div class="panel-h"><h3>Online-Dienste</h3><span class="chip">${NETZDIENSTE.filter(d=>dienst(d[0])).length} von ${NETZDIENSTE.length} an</span></div>
  <div class="s muted">Diese Dienste fragt die App bei Bedarf. Daten über Privatpersonen gehen nie hinaus. Ausgeschaltet gilt für alle, die eure Mappe nutzen.</div>
  <div class="rows">${NETZDIENSTE.map(([k,n,z,w])=>`<label class="row"><div class="grow"><div class="t">${esc(n)}</div><div class="s">${esc(z)} · übermittelt ${esc(w)}</div></div><input type="checkbox" data-chg="dienstSet" data-k="${k}" ${dienst(k)?'checked':''} aria-label="${esc(n)} verwenden"></label>`).join('')}
   <div class="row"><div class="grow"><div class="t">Microsoft</div><div class="s">Anmeldung und eure Mappe in OneDrive · immer an</div></div><span class="chip ok">nötig</span></div></div>
  <div class="s muted" style="margin-top:6px">Schriften und Programmteile liefert die App selbst aus. Links zu Google Maps öffnen sich nur, wenn du sie antippst.</div></div>`}
CHG.dienstSet=el=>{const k=el.dataset.k;S.dienste=Object.assign({},S.dienste||{});if(el.checked)delete S.dienste[k];else S.dienste[k]=false;const d=NETZDIENSTE.find(x=>x[0]===k);log('Online-Dienst „'+d[1]+'“ '+(el.checked?'eingeschaltet':'ausgeschaltet'));save();render()};
{const _up=updPanel;updPanel=function(){return _up.apply(this,arguments)+dienstePanel()}}

/* ---------- Gruppennamen ohne Komma und Semikolon (beides trennt in Excel die Gruppen) ---------- */
document.addEventListener('input',ev=>{const el=ev.target;if(!el||!el.matches||!el.matches('#newKat,#bq-n,#e-gneu,#g-n,.grp-pick input[type=text]'))return;
  if(/[,;]/.test(el.value)){const p=el.selectionStart;el.value=el.value.replace(/[,;]/g,' ');try{el.setSelectionRange(p,p)}catch(e){}toast('Gruppennamen ohne Komma oder Semikolon: beides trennt in Excel die Gruppen')}});

/* ---------- Sicherung: Alter auf der Startseite, Kopie außerhalb von OneDrive ---------- */
function bakAlter(){const l=S.backupPlan&&S.backupPlan.last;return l?days(parse(l),TODAY):null}
function bakExternAlter(){return S.bakExtern?days(parse(S.bakExtern),TODAY):null}
function bakExternFaellig(){const a=bakExternAlter();return a===null||a>=30}
function bakTage(n){return n===null?'noch nie':n===0?'heute':n===1?'gestern':'vor '+n+' Tagen'}
function bakPanel(){const a=bakAlter(),x=bakExternAlter();const warn=a===null||a>=14;
  return `<div class="panel"><div class="panel-h"><h3>Sicherung</h3>${warn?'<span class="chip bad">überfällig</span>':'<span class="chip ok">aktuell</span>'}</div><div class="rows">
   <div class="row"><div class="grow"><div class="t" style="white-space:normal">Letzte Sicherung ${bakTage(a)}</div><div class="s">${a===null?'Noch keine Sicherungskopie.':'Am '+fmt(S.backupPlan.last)+'.'} ${warn?'Bitte jetzt sichern.':'Automatisch beim Öffnen, wenn älter als 7 Tage.'}</div></div><button class="btn sm ${warn?'primary':''}" data-act="bakNow">Jetzt sichern</button></div>
   <div class="row"><div class="grow"><div class="t" style="white-space:normal">Kopie außerhalb von OneDrive: ${bakTage(x)}</div><div class="s">Einmal im Monat die Mappe auf den Mac laden, Time Machine sichert sie dann mit.</div></div>${bakExternFaellig()?'<span class="chip gold">fällig</span>':''}<button class="btn sm" data-act="bakExtern">Herunterladen</button></div>
  </div></div>`}
let bakExternDl=()=>fileSave('ABC Kontakte Demo Kopie '+T+'.json',new Blob([JSON.stringify(S)],{type:'application/json'}));
ACT.bakExtern=()=>{toast('Kopie wird geladen …');Promise.resolve(bakExternDl()).then(ok=>{if(ok===false)return;S.bakExtern=T;log('Kopie außerhalb von OneDrive heruntergeladen');save();render();toast('Kopie gespeichert. Bitte auf dem Mac aufbewahren.')},e=>toast('Herunterladen fehlgeschlagen: '+e.message))};
// einmal im Monat erinnern
function bakExternErinnern(){const m=T.slice(0,7);if(!bakExternFaellig()||S.bakExternHinweis===m||isKind())return;S.bakExternHinweis=m;save();setTimeout(()=>toast('Monatliche Kopie fällig: Start › Sicherung'),1500)}

/* ---------- Wochenrunde: Eingang, Rückläufer, Dubletten, Ehrentage, Sicherung nacheinander ---------- */
const WR=[['eingang','Eingang'],['rueck','Rückläufer'],['dup','Dubletten'],['ehren','Ehrentage'],['sich','Sicherung']];
function wrStep(i){const k=WR[i][0];const row=(t,s,btn)=>`<div class="row"><div class="grow"><div class="t" style="white-space:normal">${t}</div>${s?`<div class="s">${s}</div>`:''}</div>${btn||''}</div>`;
  if(k==='eingang'){const n=openCount();return row(n?n+(n===1?' neuer Vorgang':' neue Vorgänge')+' im Eingang':'<span class="chip ok">Eingang leer</span>','Jede Änderung gibst du einzeln frei.',n?`<button class="btn sm primary" data-act="wrGo" data-v="pruefen" data-t="neu">Eingang öffnen</button>`:'')}
  if(k==='rueck'){const b=bounceList();return b.length?b.slice(0,6).map(x=>row(`<span class="chip bad">Unzustellbar</span> ${esc(ownerName(x.id))}`,esc(x.txt),`<button class="btn sm" data-act="wrRef" data-id="${x.id}">Prüfen</button>`)).join('')+(b.length>6?row('und '+(b.length-6)+' weitere','',`<button class="btn sm" data-act="wrGo" data-v="pruefen" data-t="bestand">Alle</button>`):''):row('<span class="chip ok">keine Rückläufer</span>','Unzustellbare Mails landen hier, sobald du sie in den Eingang teilst.')}
  if(k==='dup'){const d=dupPairs();return d.length?row(d.length+(d.length===1?' mögliche Dublette':' mögliche Dubletten'),d.slice(0,3).map(x=>esc(ownerName(x.a.id)+' und '+ownerName(x.b.id))).join(' · '),`<button class="btn sm primary" data-act="wrGo" data-v="pruefen" data-t="bestand">Vergleichen</button>`):row('<span class="chip ok">keine Dubletten</span>','')}
  if(k==='ehren'){const e=ehrentage(14);return e.length?e.map(x=>row(`${esc(x.name)}`,`${x.typ} · ${esc(x.txt)} · ${x.days===0?'heute':x.days===1?'morgen':'in '+x.days+' Tagen'}`,`<button class="btn sm ghost" data-act="wrRef" data-id="${x.ref}">Öffnen</button>`)).join(''):row('<span class="chip ok">keine Ehrentage in den nächsten 14 Tagen</span>','')}
  const a=bakAlter();return row('Letzte Sicherung '+bakTage(a),a===null||a>=14?'Überfällig: bitte jetzt sichern.':'In Ordnung.',`<button class="btn sm ${a===null||a>=14?'primary':''}" data-act="bakNow">Jetzt sichern</button>`)+row('Kopie außerhalb von OneDrive '+bakTage(bakExternAlter()),bakExternFaellig()?'Fällig: einmal im Monat auf den Mac laden.':'In Ordnung.',`<button class="btn sm" data-act="bakExtern">Herunterladen</button>`)}
function wrDlg(){const i=Math.max(0,Math.min(WR.length-1,U.wr||0));U.wr=i;
  const dots=WR.map(([k,l],j)=>`<button class="wr-dot ${j===i?'on':j<i?'done':''}" data-act="wrTo" data-i="${j}" aria-current="${j===i}">${j<i?'✓ ':''}${l}</button>`).join('');
  modal('Wochenrunde',`<div class="wr-steps" role="group" aria-label="Schritte">${dots}</div><div class="s muted" style="margin:8px 0">Schritt ${i+1} von ${WR.length}: ${WR[i][1]}${S.wrLast?' · letzte Runde am '+fmt(S.wrLast):''}</div><div class="rows">${wrStep(i)}</div>`,
   `<button class="btn" data-act="${i?'wrTo':'close'}" data-i="${i-1}">${i?'Zurück':'Später'}</button>${i<WR.length-1?`<button class="btn primary" data-act="wrTo" data-i="${i+1}">Weiter</button>`:`<button class="btn primary" data-act="wrDone">Runde erledigt</button>`}`)}
ACT.wrStart=()=>{if(U.wr==null)U.wr=0;wrDlg()};
ACT.wrTo=d=>{U.wr=+d.i;wrDlg()};
ACT.wrGo=d=>{closeModal();if(d.t)U.ptab=d.t;go(d.v);toast('Danach weiter mit „Wochenrunde fortsetzen“ auf Start')};
ACT.wrRef=d=>{closeModal();ACT.openRef({id:d.id})};
ACT.wrDone=()=>{const n=openCount();S.lastReview=T;S.wrLast=T;U.wr=null;log('Wochenrunde erledigt'+(n?', '+n+' Vorgänge bleiben offen':''));save();closeModal();render();toast('Wochenrunde erledigt')};
{const _vs=vStart;vStart=function(){let h=_vs.apply(this,arguments);
  const lbl=U.wr!=null?'Wochenrunde fortsetzen ('+(U.wr+1)+'/'+WR.length+')':'Wochenrunde';
  h=h.replace('<div class="quick">','<div class="quick"><button class="btn primary" data-act="wrStart">'+lbl+'</button>');
  // Sicherung: überfällig ganz oben, sonst am Ende
  const a=bakAlter();if(a===null||a>=14)return h.replace('<div class="grid-start">','<div class="grid-start">'+bakPanel());
  const i=h.lastIndexOf('</div></section>');return i<0?h:h.slice(0,i)+bakPanel()+h.slice(i)}}
/*V20-END*/
