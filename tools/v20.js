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
function awBars(title,rows,note){const max=Math.max(1,...rows.map(r=>r[1]));const tot=rows.reduce((s,r)=>s+r[1],0);
  return `<div class="panel"><div class="panel-h"><h3>${esc(title)}</h3><span class="muted" style="font-size:.8rem">${tot} gesamt</span></div>
   <div class="aw-bars" role="table" aria-label="${esc(title)}">${rows.map(([l,n])=>`<div class="aw-r" role="row" title="${esc(l)}: ${n}"><span class="aw-l" role="cell">${esc(l)}</span><span class="aw-t" role="cell"><i style="width:${n?Math.max(1.5,n/max*100):0}%"></i></span><span class="aw-v num" role="cell">${n}</span></div>`).join('')}</div>${note?`<div class="s muted">${note}</div>`:''}</div>`}
const awCount=(list,keyFn,order)=>{const m=new Map();(order||[]).forEach(k=>m.set(k,0));list.forEach(x=>{const k=keyFn(x);if(k===null||k===undefined||k==='')return;m.set(k,(m.get(k)||0)+1)});return [...m.entries()]};
const awTop=(rows,n)=>{const s=rows.sort((a,b)=>b[1]-a[1]);if(s.length<=n)return s;const rest=s.slice(n-1).reduce((t,r)=>t+r[1],0);return [...s.slice(0,n-1),['Übrige',rest]]};
// Ort für die Karte: PLZ und Land aus der bevorzugten Adresse
function awLoc(x){let a='';const t=x.id[0];
  if(t==='F'){if(x.plz)return {plz:x.plz,ort:capW(x.ort||''),iso:landIso(x.land)||'DE'};a=tAdr(x.id)}else if(t==='P')a=pAdr(x);else a=tAdr(x.id);
  const n=a&&normAdrStr(a);return n?{plz:n.plz,ort:n.ort,iso:landIso(n.land)||'DE'}:null}
function awList(){const t=U.awT||'P';return t==='P'?S.per.filter(p=>!p.status||p.status==='aktiv'):t==='F'?S.fam.filter(f=>members(f).length):S.org}
function vAuswertung(){const t=U.awT||'P';const l=awList();const locs=l.map(awLoc);const ohne=locs.filter(x=>!x).length;
  const seg=`<span class="seg" role="group" aria-label="Auswertung für">${[['P','Personen'],['F','Haushalte'],['O','Firmen']].map(([k,lb])=>`<button data-act="awT" data-k="${k}" aria-pressed="${t===k}">${lb}</button>`).join('')}</span>`;
  const orte=awTop(awCount(locs.filter(Boolean),x=>x.ort||x.plz),10);
  let charts='';
  if(t==='P'){const ages=l.map(awAge);const unk=ages.filter(a=>a===null).length;
    const grp=a=>a===null?null:a<10?'0–9':a<18?'10–17':a<30?'18–29':a<40?'30–39':a<50?'40–49':a<60?'50–59':a<70?'60–69':a<80?'70–79':'80+';
    charts=awBars('Alter',awCount(ages,grp,['0–9','10–17','18–29','30–39','40–49','50–59','60–69','70–79','80+']),unk?unk+' ohne Geburtsjahr nicht gezählt.':'')+
      awBars('Geburtstage je Monat',awCount(l.filter(p=>p.geburtstag),p=>MON_K[+p.geburtstag.slice(5,7)-1],MON_K))+
      awBars('Gruppen',awTop(awCount(l.flatMap(p=>grpOf(p).map(g=>({g}))),x=>x.g),10))}
  else if(t==='F'){const y0=TODAY.getFullYear();const hz=l.filter(f=>ehrYear(f.hochzeitstag));
    charts=awBars('Größe der Haushalte',awCount(l,f=>{const n=members(f).length;return n>=5?'5 und mehr':n===1?'1 Person':n+' Personen'},['1 Person','2 Personen','3 Personen','4 Personen','5 und mehr']))+
      awBars('Ehejahre',awCount(hz,f=>{const n=y0-ehrYear(f.hochzeitstag);return n<5?'0–4':n<10?'5–9':n<20?'10–19':n<30?'20–29':n<40?'30–39':n<50?'40–49':'50+'},['0–4','5–9','10–19','20–29','30–39','40–49','50+']),(l.length-hz.length)+' Haushalte ohne Hochzeitstag.')+
      awBars('Hochzeitstage je Monat',awCount(hz,f=>MON_K[+f.hochzeitstag.slice(5,7)-1],MON_K))+
      (()=>{const r=hz.map(f=>({f,n:y0-ehrYear(f.hochzeitstag)})).filter(x=>[10,20,25,30,40,50,60,65,70].includes(x.n)).sort((a,b)=>a.f.hochzeitstag.slice(5).localeCompare(b.f.hochzeitstag.slice(5)));
        return `<div class="panel"><div class="panel-h"><h3>Runde Hochzeitstage ${y0}</h3></div><div class="rows">${r.map(x=>`<div class="row clickable" data-act="openRef" data-id="${x.f.id}"><div class="grow"><div class="t">${esc(fname(x.f))}</div><div class="s">${fmt(y0+x.f.hochzeitstag.slice(4))} · ${x.n}. Hochzeitstag</div></div></div>`).join('')||'<div class="empty">Keine in diesem Jahr.</div>'}</div></div>`})()}
  else{charts=awBars('Branchen',awTop(awCount(l,o=>o.branche||'ohne Angabe'),10))+awBars('Ansprechpartner je Firma',awCount(l,o=>{const n=S.per.filter(p=>p.orgId===o.id).length;return n>=3?'3 und mehr':String(n)},['0','1','2','3 und mehr']))}
  return `<section class="view"><div class="view-head"><div><h1>Auswertungen</h1><div class="sub">${l.length} ${t==='P'?'Personen':t==='F'?'Haushalte':'Firmen'}</div></div></div>
   <div class="toolbar">${seg}</div>
   <div class="panel"><div class="panel-h"><h3>Wo sie wohnen</h3><span class="muted" style="font-size:.8rem" id="awGeo"></span></div>
    <div id="awMap" class="aw-map" role="img" aria-label="Karte mit der Verteilung nach Postleitzahl"></div>
    <div class="s muted">Ein Kreis je Postleitzahl, größer bei mehr Kontakten. Klick auf einen Kreis öffnet den Ort auch in Google Maps. Die App fragt nur Postleitzahl und Land bei OpenStreetMap ab, keine Namen.${ohne?' '+ohne+' ohne lesbare Adresse.':''}</div></div>
   <div class="aw-grid">${awBars('Orte',orte)}${charts}</div></section>`}
Object.assign(ACT,{awT:d=>{U.awT=d.k;render()}});
let AW_MAP=null,AW_RUN=0;
function awLeaflet(){if(window.L)return Promise.resolve();return new Promise((res,rej)=>{const c=document.createElement('link');c.rel='stylesheet';c.href='vendor/leaflet/leaflet.css';document.head.appendChild(c);const s=document.createElement('script');s.src='vendor/leaflet/leaflet.js';s.onload=res;s.onerror=()=>rej(new Error('Karte nicht geladen'));document.head.appendChild(s)})}
const AW_GKEY='kb-geo-plz';
function awGeoCache(){try{return JSON.parse(localStorage.getItem(AW_GKEY)||'{}')}catch(e){return {}}}
function awAfter(){const el=document.getElementById('awMap');if(!el)return;const run=++AW_RUN;
  awLeaflet().then(()=>{if(run!==AW_RUN||!document.getElementById('awMap'))return;
    if(AW_MAP){try{AW_MAP.remove()}catch(e){}}AW_MAP=L.map('awMap',{scrollWheelZoom:false}).setView([51.2,10.4],6);
    L.tileLayer('https://tile.openstreetmap.org/{z}/{x}/{y}.png',{maxZoom:18,attribution:'© OpenStreetMap'}).addTo(AW_MAP);
    const by=new Map();awList().map(awLoc).filter(Boolean).forEach(x=>{const k=x.iso+':'+x.plz;const o=by.get(k)||{k,plz:x.plz,ort:x.ort,iso:x.iso,n:0};o.n++;by.set(k,o)});
    const cache=awGeoCache();const layer=L.layerGroup().addTo(AW_MAP);const pts=[];
    const cs=getComputedStyle(document.documentElement);const col=cs.getPropertyValue('--accent').trim()||'#1D7482';const ring=cs.getPropertyValue('--surface').trim()||'#fff';
    const draw=o=>{const c=cache[o.k];if(!c)return;pts.push(c);const g='https://www.google.com/maps/search/?api=1&query='+encodeURIComponent(o.plz+' '+o.ort+(o.iso!=='DE'?' '+o.iso:''));
      L.circleMarker(c,{radius:5+Math.sqrt(o.n)*4,color:ring,weight:2,fillColor:col,fillOpacity:.75}).bindTooltip(esc(o.plz+' '+o.ort)+': '+o.n).bindPopup(`<b>${esc(o.plz+' '+o.ort)}</b><br>${o.n} ${o.n===1?'Kontakt':'Kontakte'}<br><a href="${g}" target="_blank" rel="noopener">In Google Maps öffnen</a>`).addTo(layer)};
    const fit=()=>{if(pts.length)AW_MAP.fitBounds(pts,{padding:[30,30],maxZoom:10})};
    const todo=[...by.values()].filter(o=>!(o.k in cache));[...by.values()].forEach(draw);fit();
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
  if(!name){toast('Kein Anlass vermerkt: bitte einen Namen eintragen');return null}const datum=(($('#av-d')||{}).value||v.d||T);
  let rows=auRows();if(U.auFmt==='post')rows=rows.filter(x=>x.PLZ);if(U.auFmt==='mail')rows=rows.filter(x=>x['E-Mail']);
  const kanal=U.auFmt==='mail'?'E-Mail':'Post';const ids=[...new Set(rows.map(r=>r.ID))];if(!ids.length)return null;
  const nF=ids.filter(x=>x[0]==='F').length;let id='A-'+datum.slice(0,7);let k=2;while(A(id))id='A-'+datum.slice(0,7)+'-'+(k++);
  S.anl.push({id,name,datum,art:U.auFmt==='mail'?'Rundmail':'Einladung',ebene:nF*2>=ids.length?'F':'P',status:'versendet',von:U.user});
  ids.forEach(x=>S.teil.push({a:id,typ:x[0]==='F'?'F':'P',id:x,kanal,datum,rueck:'offen'}));
  log('Anlass „'+name+'“ vermerkt: '+ids.length+' Empfänger ('+kanal+')');U.av={on:false,n:'',d:T};save();setTimeout(()=>toast('Als Anlass „'+name+'“ vermerkt'),900);return id}
ACT.anlDel=d=>{const a=A(d.id);if(!a)return;const n=S.teil.filter(t=>t.a===a.id).length;
  modal('Vermerk löschen?',`<div>„${esc(a.name)}“ mit ${n} Empfängern und ihren Rückmeldungen wird entfernt. Die Kontakte selbst bleiben.</div>`,`<button class="btn" data-act="close">Abbrechen</button><button class="btn danger" data-act="anlDelDo" data-id="${a.id}">Löschen</button>`)};
ACT.anlDelDo=d=>{const a=A(d.id);if(!a)return;S.anl=S.anl.filter(x=>x.id!==a.id);S.teil=S.teil.filter(t=>t.a!==a.id);log('Anlass „'+a.name+'“ entfernt');U.aSel=null;save();closeModal();render();toast('Entfernt')};
/*V20-END*/
