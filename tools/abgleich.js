/* ---------- Abgleich mit Google Kontakte und Outlook, in beide Richtungen (Wunsch 28.12.2026) ----------
 * Jede Person, jeder Haushalt und jede Organisation wird dort ein eigener Kontakt. Zugeordnet wird über eine unsichtbare
 * Kennung am Kontakt (abc-id), egal, wie er heißt. Kontakte ohne diese Kennung hat die Person dort selbst angelegt. Bei Google
 * werden sie verknüpft, wenn sicher derselbe Kontakt gemeint ist, sonst fragt der Eingang (Wunsch 29.12.2026; abFremde). Bis dahin
 * und in Outlook immer bleiben sie unberührt. Verknüpfte tragen „abc-eigen“: die App löscht sie dort nie und nimmt ihnen nichts weg.
 *
 * Verglichen wird nicht der ganze Kontakt, sondern jede einzelne Angabe (kurz „Angabe“: {f,k,t,s,v,h}):
 *   f Feld (n Name, geb, org, kw Kontaktweg, tag, rel, note, grp, x sonstiges), k Unterart, t Kategorie, s Dienst, v Wert, h Fingerabdruck.
 * abZu* der Dienste legt die Angaben in dessen Felder, abVon* holt sie zurück. Was dort kein eigenes Feld hat, steht lesbar
 * als eigenes Feld (Google) oder als Zeile in der Notiz (Outlook) und findet von dort allein ins richtige Feld zurück.
 *
 * Am Kontakt steht außerdem unsichtbar, welche Angaben zuletzt übergeben wurden (abc-stand). Damit ist bei jeder Abweichung klar:
 *   in ABC Kontakte geändert   → übertragen
 *   unterwegs verloren         → hier bleibt alles, dort still wiederherstellen (istVerlust; abVergleich)
 *   dort wirklich geändert     → Vorschlag im Eingang; bis zur Entscheidung bleibt dort die Änderung stehen
 * Was ein Dienst nachweislich nicht halten kann, merkt sich die App (Echo), sonst schriebe sie es endlos neu. */
const AB_LABEL='ABC Kontakte',AB_Q={g:'Google Kontakte',o:'Outlook-Kontakte'};
const abKern=()=>REAL&&ROLE==='eltern';
const abTxt=v=>String(v==null?'':v).replace(/\r\n?/g,'\n').replace(/[ \t\u00a0\u202f]+/g,' ').replace(/ *\n */g,'\n').trim();
const abEng=s=>fold(s).normalize('NFKD').replace(/[^\p{L}\p{N}]/gu,'');
function abHash(s){let a=0xdeadbeef,b=0x41c6ce57;for(let i=0;i<s.length;i++){const c=s.charCodeAt(i);a=Math.imul(a^c,2654435761);b=Math.imul(b^c,1597334677)}
  a=Math.imul(a^(a>>>16),2246822507)^Math.imul(b^(b>>>13),3266489909);b=Math.imul(b^(b>>>16),2246822507)^Math.imul(a^(a>>>13),3266489909);return (4294967296*(2097151&b)+(a>>>0)).toString(36)}
// Kurzer Fingerabdruck fester Länge: aneinandergehängt ergeben sie den Stand am Kontakt
const abKurz=s=>abHash(s).padStart(5,'0').slice(-5);
const abStand=l=>[...new Set(l.map(a=>a.h))].sort().join('');
const abStandSet=s=>s?new Set(s.match(/.{5}/g)||[]):null;
// Manche Dienste kürzen lange Zusatzwerte: in Stücke teilen
const AB_STUECK=240,abStuecke=s=>s.match(new RegExp('.{1,'+AB_STUECK+'}','g'))||[''];

/* ---------- Eine Angabe ---------- */
const AB_SOZ=['Social Media','Messenger'];
const abKlasse=k=>k==='Mobil'||k==='Telefon'?'Tel':k;
const abAdrN=o=>abEng([o.strasse,o.zusatz].filter(Boolean).join(' '))+'|'+abEng(o.plz)+'|'+abEng(o.ort)+'|'+abEng(o.region)+'|'+abEng(o.land);
function abNorm(a){if(a.f!=='kw')return a.v;
  if(a.k==='Adresse')return a.n||abEng(a.v);if(/^(Mobil|Telefon|Fax)$/.test(a.k))return normPhone(a.v)||a.v;if(a.k==='Web')return normVal('Web',a.v)||a.v.toLowerCase();return a.v.toLowerCase()}
function abA(f,k,v,x){const a=Object.assign({f,k,v:abTxt(v)},x||{});a.h=abKurz([f,k,a.f==='kw'&&!AB_SOZ.includes(k)?a.t||'':'',a.s||'',abNorm(a)].join('|'));return a}
// Datum: JJJJ-MM-TT, ohne Jahr als 1900-MM-TT (wie überall in der App)
const abTag=d=>d.startsWith('1900-')?d.slice(8)+'.'+d.slice(5,7)+'.':fmt(d);
function abTagVon(s){const m=String(s||'').match(/^(\d\d)\.(\d\d)\.(\d{4})?$/);return m&&+m[2]<=12&&+m[1]<=31?(m[3]||'1900')+'-'+m[2]+'-'+m[1]:''}
const abDat=d=>/^\d{4}-\d{2}-\d{2}$/.test(d||'');
const abIso=o=>o&&o.month&&o.day?(o.year&&o.year!==1604?String(o.year).padStart(4,'0'):'1900')+'-'+String(o.month).padStart(2,'0')+'-'+String(o.day).padStart(2,'0'):'';
// Weitere Angaben mit eigenem Feld in ABC Kontakte: lesbarer Name → Feld
const AB_X={P:{Geburtsname:'geburtsname',Anrede:'anrede',Beziehung:'beziehung'},F:{Briefanrede:'briefanrede','Stoffels-Code':'code','Priorität':'prio',Sprache:'sprache','Notiz zum Haushalt':'notiz'},O:{Rechtsform:'rechtsform',Branche:'branche',Handelsregister:'register'}};
// Nur zur Ansicht mitgegeben: Änderungen daran haben keine Bedeutung, sie werden wieder richtiggestellt
const AB_NURZEIG=/^(Veraltet: |Bevorzugt: |Status$|Letzter Kontakt$|Zuletzt geprüft$|Haushalt$|.*\(ungefähr\)$|Hochzeitstag \(früher\)$)/;
const AB_FELD={titel:'Titel / Präfix',vorname:'Vorname',nachname:'Nachname',suffix:'Namenszusatz',phonVor:'Vorname (Aussprache)',phonNach:'Nachname (Aussprache)',spitzname:'Spitzname',firma:'Organisation',abteilung:'Abteilung',funktion:'Funktion'};
const abLabel=a=>a.f==='n'||a.f==='org'?AB_FELD[a.k]:a.f==='geb'?'Geburtstag':a.f==='kw'?a.k+(a.s?' · '+a.s:''):a.f==='tag'?a.k:a.f==='rel'?'Beziehung: '+a.k:a.f==='note'?'Notiz':a.f==='grp'?'Gruppe':a.k;
const abZeig=a=>a.f==='geb'||a.f==='tag'?abTag(a.v):a.v;

/* ---------- Was steht in ABC Kontakte? ---------- */
// Haushalt mit nur einer Person: seine Angaben stehen bei der Person, sonst gäbe es sie dort zweimal
const abEigenHH=f=>members(f).length!==1;
const abMit=id=>{const f=id[0]==='P'&&P(id)&&F(P(id).famId);return f&&!isArch(f.id)&&!abEigenHH(f)?f:null};
function abAdresse(k){const a=adrParts(k.wert);if(!a)return {strasse:abTxt(k.wert)};const d=adrLand(a);
  return {strasse:abTxt(a.strasse),zusatz:landErk(a.zusatz||'')?'':abTxt(a.zusatz),plz:abTxt(a.plz),ort:abTxt(a.ort),region:abTxt(a.region),land:abTxt(d&&d.sicher?d.land:adrLandGesetzt(k.owner)||(d&&d.land)||'Deutschland')}}
function abKontakt(id,kwBy){const art=id[0],x=recOf(id),mit=abMit(id),l=[],seen=new Set();
  const u=(f,k,v,e)=>{if(!abTxt(v))return;const a=abA(f,k,v,e);if(!seen.has(a.h)){seen.add(a.h);l.push(a)}};
  const felder=(o,m)=>Object.entries(m).forEach(([k,f])=>u('x',k,o[f],{o:o.id}));
  u('grp','',AB_LABEL,{d:1});
  if(art==='P'){['titel','vorname','nachname','suffix','phonVor','phonNach','spitzname'].forEach(k=>u('n',k,x[k]));
    if(abDat(x.geburtstag))u('geb','',x.gebOJ?'1900'+x.geburtstag.slice(4):x.geburtstag);else u('x','Geburtstag (ungefähr)',x.gebTeil);
    u('org','firma',firmOf(x));u('org','abteilung',x.abteilung);u('org','funktion',x.funktion);felder(x,AB_X.P);
    const f=F(x.famId);if(f&&!isArch(f.id)&&!mit)u('x','Haushalt',fpost(f));if(!aktivP(x))u('x','Status',x.status);if(x.letzter)u('x','Letzter Kontakt',fmt(x.letzter));if(x.geprueft)u('x','Zuletzt geprüft',fmt(x.geprueft));
    grpOf(x).forEach(g=>u('grp','',g))}
  if(art==='F'){u('n','vorname','Familie',{d:1});u('n','nachname',x.name||'?');members(x).forEach(m=>u('rel','Mitglied',pname(m),{d:1}))}
  if(art==='O'){u('org','firma',x.name);felder(x,AB_X.O);if(x.status&&x.status!=='aktiv')u('x','Status',x.status);orgGrp(x).forEach(g=>u('grp','',g))}
  [art==='F'?x:null,mit].filter(Boolean).forEach(h=>{hhGrp(h).forEach(g=>u('grp','',g,{o:h.id}));const m=Object.assign({},AB_X.F);if(h===x)delete m['Notiz zum Haushalt'];felder(h,m);
    if(!abDat(h.hochzeitstag))u('x','Hochzeitstag (ungefähr)',h.hochzeitTeil);else u('tag','Hochzeitstag',h.hochzeitstag,{o:h.id})});
  [x,mit].filter(Boolean).forEach(o=>(o.tage||[]).forEach(t=>{if(abDat(t.datum))u('tag',tagTxt(t),t.ohneJahr?'1900'+t.datum.slice(4):t.datum,{o:o.id})}));
  (x.rel||[]).forEach(r=>u('rel',r.label||'Sonstige',r.ref?ownerName(r.ref):r.name));
  u('note','',x.notiz);
  const n={};[...(kwBy.get(id)||[]),...(mit&&kwBy.get(mit.id)||[])].forEach(k=>{const w=abTxt(k.wert);if(!w)return;
    if(k.status!=='aktiv'){u('x','Veraltet: '+k.art+(k.typ?' ('+k.typ+')':''),w.replace(/\n/g,', '));return}
    const e={t:k.typ||'privat',o:k.owner,i:k.id};if(k.dienst)e.s=k.dienst;if(k.art==='Adresse'){e.adr=abAdresse(k);e.n=abAdrN(e.adr)}
    u('kw',k.art,w,e);(n[abKlasse(k.art)]=n[abKlasse(k.art)]||[]).push(k)});
  // „bevorzugt“ kennen die Dienste nicht: nur wo es etwas zu unterscheiden gibt, steht es lesbar dabei
  Object.entries(n).forEach(([c,m])=>{const b=m.length>1&&m.find(k=>k.bev);if(b)u('x','Bevorzugt: '+(c==='Tel'?'Telefonnummer':c),abTxt(b.wert).replace(/\n/g,', '))});
  return {id,a:l}}
const abKwBy=()=>{const by=new Map();[...S.kw].sort((a,b)=>(b.bev?1:0)-(a.bev?1:0)).forEach(k=>{const l=by.get(k.owner);if(l)l.push(k);else by.set(k.owner,[k])});return by};
function abSoll(){const by=abKwBy();return [...S.per.map(p=>p.id),...S.fam.filter(abEigenHH).map(f=>f.id),...S.org.map(o=>o.id)].map(id=>{const k=abKontakt(id,by),b=bildOf(id);
  k.bild=/^data:image\/(jpe?g|png|webp);base64,/.test(b)?b.slice(b.indexOf(',')+1):'';k.bildH=k.bild?abKurz(k.bild):'';return k})}
const abGruppen=soll=>[...new Set([AB_LABEL,...S.kats.map(abTxt).filter(Boolean),...soll.flatMap(k=>k.a.filter(a=>a.f==='grp').map(a=>a.v))])];
const abAnzeige=l=>{const g=(f,k)=>(l.find(a=>a.f===f&&a.k===k)||{}).v;return [g('n','vorname'),g('n','nachname')].filter(Boolean).join(' ')||g('org','firma')||'?'};

/* ---------- Google: Angaben ↔ Felder der People-Schnittstelle ---------- */
const G_TYP={privat:'home','geschäftlich':'work',sonstige:'other'},G_TYPR={home:'privat',work:'geschäftlich',other:'sonstige','':'sonstige'};
const gTypZu=t=>G_TYP[t]||t||'other',gTypVon=t=>{t=abTxt(t);return G_TYPR[t]||t};
const G_TEL={'Mobil|privat':'mobile','Mobil|geschäftlich':'workMobile','Telefon|Zentrale':'main','Fax|privat':'homeFax','Fax|geschäftlich':'workFax','Fax|sonstige':'otherFax'},G_TELR=Object.fromEntries(Object.entries(G_TEL).map(([a,b])=>[b,a.split('|')]));
const gTel=a=>G_TEL[a.k+'|'+a.t]||(a.k==='Telefon'?gTypZu(a.t):a.k+' ('+a.t+')');
function gTelR(t){t=abTxt(t);if(G_TELR[t])return G_TELR[t];const m=t.match(/^(Mobil|Fax) \((.+)\)$/);return m?[m[1],m[2]]:['Telefon',gTypVon(t)]}
const G_REL={Mutter:'mother',Vater:'father',Eltern:'parent',Kind:'child','Ehepartner/in':'spouse','Partner/in':'partner',Bruder:'brother',Schwester:'sister','Assistent/in':'assistant','Vorgesetzte/r':'manager','Freund/in':'friend',Sonstige:'other'},G_RELR=Object.assign(Object.fromEntries(Object.entries(G_REL).map(([a,b])=>[b,a])),{domesticPartner:'Partner/in'});
const G_NAME={honorificPrefix:'titel',givenName:'vorname',familyName:'nachname',honorificSuffix:'suffix',phoneticGivenName:'phonVor',phoneticFamilyName:'phonNach'};
const G_ORG={name:'firma',department:'abteilung',title:'funktion'};
const G_FELDER=['names','nicknames','birthdays','emailAddresses','phoneNumbers','addresses','urls','imClients','events','relations','organizations','biographies','userDefined'];
const gDatum=d=>{const [y,m,t]=d.split('-').map(Number);return y===1900?{month:m,day:t}:{year:y,month:m,day:t}};
function abZuGoogle(l){const p={},add=(k,o)=>{(p[k]=p[k]||[]).push(o)},setz=(k,m,a)=>{const f=Object.keys(m).find(x=>m[x]===a.k);if(!p[k])p[k]=[k==='organizations'?{type:'work'}:{}];p[k][0][f]=a.v};
  l.forEach(a=>{const v=a.v;
    if(a.f==='n')a.k==='spitzname'?add('nicknames',{value:v}):setz('names',G_NAME,a);
    else if(a.f==='org')setz('organizations',G_ORG,a);
    else if(a.f==='geb')add('birthdays',{date:gDatum(v)});
    else if(a.f==='tag')add('events',{date:gDatum(v),type:a.k==='Hochzeitstag'?'anniversary':a.k});
    else if(a.f==='rel')add('relations',{person:v,type:G_REL[a.k]||a.k});
    else if(a.f==='note')add('biographies',{value:v,contentType:'TEXT_PLAIN'});
    else if(a.f==='x')add('userDefined',{key:a.k,value:v});
    else if(a.f==='kw'){if(a.k==='E-Mail')add('emailAddresses',{value:v,type:gTypZu(a.t)});else if(/^(Mobil|Telefon|Fax)$/.test(a.k))add('phoneNumbers',{value:v,type:gTel(a)});
      else if(a.k==='Adresse'){const d=a.adr,o={streetAddress:d.strasse,extendedAddress:d.zusatz,city:d.ort,region:d.region,postalCode:d.plz,country:d.land};Object.keys(o).forEach(z=>o[z]||delete o[z]);add('addresses',Object.assign(o,{type:gTypZu(a.t)}))}
      else if(a.k==='Web')add('urls',{value:v,type:gTypZu(a.t)});else if(a.k==='Social Media')add('urls',{value:v,type:a.s?(DIENSTE['Social Media'].includes(a.s)?a.s:'Social Media: '+a.s):'profile'});
      else if(a.k==='Messenger')add('imClients',{username:v,protocol:a.s||'Messenger'});else add('userDefined',{key:a.k+' ('+a.t+')',value:v})}});
  return p}
const abAdrAtom=(t,o)=>{const d={strasse:abTxt(o.strasse).replace(/\n/g,', '),zusatz:abTxt(o.zusatz).replace(/\n/g,', '),plz:abTxt(o.plz),ort:abTxt(o.ort),region:abTxt(o.region),land:abTxt(o.land)?landNorm(abTxt(o.land)):''};if(!Object.values(d).some(Boolean))return null;
  const st=[d.strasse,d.zusatz].filter(Boolean).join(', ');return abA('kw','Adresse',d.ort||d.plz?adrCompose({strasse:st,ort:d.ort,region:d.region,plz:d.plz,land:d.land==='Deutschland'?'':d.land}):st,{t,adr:d,n:abAdrN(d)})};
const abReihe=()=>{const l=[],seen=new Set();return {l,u(a){if(a&&a.v&&!seen.has(a.h)){seen.add(a.h);l.push(a)}}}};
// Nur das Länderkürzel vorhanden: als Land ausschreiben, wenn es bekannt ist
const gLand=c=>{const l=c?landNorm(c):'';return l&&l!==c?l:''};
// gruppen: Namen der Gruppen, die ABC Kontakte kennt (andere Labels gehören der Person bei Google und bleiben unberührt)
function abVonGoogle(p,gruppen){const {l,u}=abReihe(),e=k=>(p[k]||[]).filter(x=>!(x.metadata&&x.metadata.source&&x.metadata.source.type&&x.metadata.source.type!=='CONTACT'));
  // ABC Kontakte kennt keinen eigenen zweiten Vornamen: „Anna“ + „Maria“ ist „Anna Maria“
  e('names').slice(0,1).forEach(n=>{const m=Object.assign({},n,{givenName:[n.givenName,n.middleName].filter(Boolean).join(' '),phoneticGivenName:[n.phoneticGivenName,n.phoneticMiddleName].filter(Boolean).join(' ')});if(!m.givenName&&!m.familyName&&(n.unstructuredName||n.displayName)){const t=nmSplit(n.unstructuredName||n.displayName);m.givenName=t.vorname;m.familyName=t.nachname}Object.entries(G_NAME).forEach(([g,k])=>u(abA('n',k,m[g])))});
  u(abA('n','spitzname',e('nicknames').map(n=>n.value).filter(Boolean).join(', ')));
  e('birthdays').slice(0,1).forEach(b=>{const d=abIso(b.date);u(d?abA('geb','',d):abA('x','Geburtstag (Text)',b.text))});
  e('organizations').forEach((o,i)=>{if(i)u(abA('x','Weitere Organisation',[o.name,o.department,o.title].filter(Boolean).join(', ')));else Object.entries(G_ORG).forEach(([g,k])=>u(abA('org',k,o[g])));u(abA('x','Arbeitsort',o.location));u(abA('x','Tätigkeit',o.jobDescription))});
  e('emailAddresses').forEach(x=>u(abA('kw','E-Mail',x.value,{t:gTypVon(x.type)})));e('phoneNumbers').forEach(x=>{const [k,t]=gTelR(x.type);u(abA('kw',k,x.value,{t}))});
  e('addresses').forEach(x=>u(abAdrAtom(gTypVon(x.type),x.streetAddress||x.city||x.postalCode?{strasse:x.streetAddress,zusatz:[x.extendedAddress,x.poBox].filter(Boolean).join(', '),plz:x.postalCode,ort:x.city,region:x.region,land:x.country||gLand(x.countryCode)}:{strasse:x.formattedValue})));
  e('urls').forEach(x=>{const t=abTxt(x.type),s=t.match(/^Social Media: (.+)$/);if(DIENSTE['Social Media'].includes(t)||s||t==='profile')u(abA('kw','Social Media',x.value,Object.assign({t:t==='LinkedIn'||t==='Xing'?'geschäftlich':'privat'},t==='profile'?{}:{s:s?s[1]:t})));else u(abA('kw','Web',x.value,{t:/^(homePage|blog|ftp|reservations|appInstallPage)$/.test(t)?'sonstige':gTypVon(t)}))});
  e('imClients').forEach(x=>{const s=abTxt(x.formattedProtocol&&!DIENSTE.Messenger.includes(x.protocol)?x.formattedProtocol:x.protocol);u(abA('kw','Messenger',x.username,Object.assign({t:'privat'},s&&s!=='Messenger'?{s}:{})))});
  e('events').forEach(x=>{const t=abTxt(x.type);u(abA('tag',t==='anniversary'?'Hochzeitstag':!t||t==='other'?'Jahrestag':t,abIso(x.date)))});
  e('relations').forEach(x=>{const t=abTxt(x.type);u(abA('rel',G_RELR[t]||t||'Sonstige',x.person))});e('biographies').slice(0,1).forEach(x=>u(abA('note','',x.value)));
  e('userDefined').forEach(x=>{const m=abTxt(x.key).match(/^(.+) \((.+)\)$/);if(m&&(S.kw||[]).some(k=>k.art===m[1])&&!AB_NURZEIG.test(x.key))u(abA('kw',m[1],x.value,{t:m[2]}));else u(abA('x',abTxt(x.key),x.value))});
  gruppen.forEach(g=>u(abA('grp','',g,g===AB_LABEL?{d:1}:{})));return l}

/* ---------- Outlook: feste Felder, der Rest als lesbare Zeilen am Ende der Notiz ---------- */
const O_KOPF='--- Weitere Angaben aus ABC Kontakte ---',O_ENDE='--- Ende ---';
const O_NAME={title:'titel',givenName:'vorname',surname:'nachname',generation:'suffix',yomiGivenName:'phonVor',yomiSurname:'phonNach',nickName:'spitzname'},O_ORG={companyName:'firma',department:'abteilung',jobTitle:'funktion'};
const O_ADR=['homeAddress','businessAddress','otherAddress'];
const O_FELDER=[...Object.keys(O_NAME),...Object.keys(O_ORG),'displayName','birthday','emailAddresses','homePhones','businessPhones','mobilePhone',...O_ADR,'businessHomePage','spouseName','children','assistantName','manager','personalNotes','categories'];
const O_PROP=n=>'String {6b1f0c52-3d0e-4a5e-9c7b-5f4c8a2d7e10} Name '+n;
const oStd=id=>id[0]==='O'?{a:'Zentrale',b:'Zentrale'}:{a:'privat',b:'geschäftlich'}; // Kategorie der Felder „privat“ und „geschäftlich“
const oZeile=s=>abTxt(s).replace(/\n/g,' ⏎ '),oZeileR=s=>s.replace(/ ⏎ /g,'\n');
const oAdrText=o=>[o.strasse,o.zusatz,[o.plz,o.ort].filter(Boolean).join(' ')].filter(Boolean).join(', ').replace(/\n/g,', ');
function abZuOutlook(l,id){const std=oStd(id),z=[],art=[],voll=a=>z.push((AB_SOZ.includes(a.k)?a.k+(a.s?' ('+a.s+')':''):a.k+' ('+a.t+')')+': '+oZeile(a.v)),seen=new Set();
  const c={emailAddresses:[],homePhones:[],businessPhones:[],children:[],categories:[],birthday:null};[...Object.keys(O_NAME),...Object.keys(O_ORG),'mobilePhone','businessHomePage','spouseName','assistantName','manager','personalNotes'].forEach(k=>{c[k]=null});O_ADR.forEach(k=>{c[k]=null});
  const passt=(a,k,t)=>{if(a.k!==k||a.t!==t)art.push('Art von '+(a.k==='Adresse'?oAdrText(a.adr):oZeile(a.v))+': '+a.k+' ('+a.t+')')};
  // Dieselbe Angabe zweimal (z. B. eine Nummer privat und geschäftlich): die zweite steht als Zeile, sonst wäre die Zuordnung nicht eindeutig
  const doppelt=a=>{const w=abKlasse(a.k)+'|'+(a.k==='Adresse'?abEng(oAdrText(a.adr)):abNorm(a));if(seen.has(w))return true;seen.add(w);return false};
  l.forEach(a=>{const v=a.v;
    if(a.f==='n')c[Object.keys(O_NAME).find(x=>O_NAME[x]===a.k)]=v;else if(a.f==='org')c[Object.keys(O_ORG).find(x=>O_ORG[x]===a.k)]=v;
    else if(a.f==='geb'){if(v.startsWith('1900-'))z.push('Geburtstag: '+abTag(v));else c.birthday=v+'T12:00:00Z'}
    else if(a.f==='tag')z.push(a.k+': '+abTag(v));
    else if(a.f==='rel'){if(a.k==='Ehepartner/in'&&!c.spouseName)c.spouseName=v;else if(a.k==='Kind')c.children.push(v);else if(a.k==='Assistent/in'&&!c.assistantName)c.assistantName=v;else if(a.k==='Vorgesetzte/r'&&!c.manager)c.manager=v;else z.push('Beziehung '+a.k+': '+oZeile(v))}
    else if(a.f==='grp')c.categories.push(v);else if(a.f==='note')c.personalNotes=v;else if(a.f==='x')z.push(a.k+': '+oZeile(v));
    else if(a.k==='E-Mail'&&c.emailAddresses.length<3&&!doppelt(a)){c.emailAddresses.push({address:v,name:v});passt(a,'E-Mail',std.a)}
    else if((a.k==='Mobil'||a.k==='Telefon')&&!doppelt(a)){const p=a.t==='privat';
      if(a.k==='Mobil'&&!c.mobilePhone){c.mobilePhone=v;passt(a,'Mobil',std.a)}else{const r=p?['homePhones','businessPhones']:['businessPhones','homePhones'];const f=r.find(x=>c[x].length<2);if(f){c[f].push(v);passt(a,'Telefon',f==='homePhones'?std.a:std.b)}else voll(a)}}
    else if(a.k==='Adresse'&&!doppelt(a)){const r=a.t==='privat'?['homeAddress','otherAddress']:/^(geschäftlich|dienstlich|Zentrale)$/.test(a.t)?['businessAddress','otherAddress']:['otherAddress'];const f=r.find(x=>!c[x]);
      if(f){const d=a.adr;c[f]={street:[d.strasse,d.zusatz].filter(Boolean).join('\n'),city:d.ort||'',state:d.region||'',postalCode:d.plz||'',countryOrRegion:d.land||''};passt(a,'Adresse',f==='homeAddress'?std.a:f==='businessAddress'?std.b:'sonstige')}else voll(a)}
    else if(a.k==='Web'&&!c.businessHomePage&&!doppelt(a)){c.businessHomePage=v;passt(a,'Web',std.b)}
    else voll(a)});
  c.displayName=abAnzeige(l);z.push(...art,'Kennung: '+id);
  c.personalNotes=[c.personalNotes,O_KOPF+'\n'+z.join('\n')+'\n'+O_ENDE].filter(Boolean).join('\n\n');return c}
// Eine Zeile der Notiz zurück in eine Angabe; null = keine solche Zeile
function oZeileVon(z){let m;z=z.trim();if(!z)return null;
  if(m=z.match(/^Kennung: (\S+)$/))return {kenn:m[1]};
  if(m=z.match(/^Art von (.+): ([^:()]+) \(([^)]*)\)$/))return {von:m[1],k:m[2],t:m[3]};
  if(m=z.match(/^((?:Veraltet: [^:(]+(?: \([^)]*\))?)|(?:Bevorzugt: [^:]+)): (.*)$/))return abA('x',m[1],oZeileR(m[2]));
  if(m=z.match(/^Beziehung ([^:]+): (.+)$/))return abA('rel',m[1],oZeileR(m[2]));
  if(m=z.match(/^(Social Media|Messenger)(?: \(([^)]+)\))?: (.+)$/))return abA('kw',m[1],oZeileR(m[3]),Object.assign({t:/^(LinkedIn|Xing)$/.test(m[2]||'')?'geschäftlich':'privat'},m[2]?{s:m[2]}:{}));
  if(m=z.match(/^(E-Mail|Mobil|Telefon|Fax|Adresse|Web) \(([^)]+)\): (.+)$/)){const w=oZeileR(m[3]);if(m[1]!=='Adresse')return abA('kw',m[1],w,{t:m[2]});const o=abAdresse({wert:w,owner:'-'});return abA('kw','Adresse',w,{t:m[2],adr:o,n:abAdrN(o)})}
  if(m=z.match(/^([^:]{2,60}): (.+)$/)){const d=abTagVon(m[2].trim());if(d&&!AB_NURZEIG.test(m[1]))return m[1]==='Geburtstag'?abA('geb','',d):abA('tag',m[1],d);return abA('x',m[1],oZeileR(m[2]))}
  return null}
// Die Notiz trennen: eigener Text der Person und Zeilen der App. soll: zuletzt bekannte Zeilen, falls die Überschrift verloren ging
function oNotiz(t,soll){const zl=abTxt(t).split('\n'),i=zl.findIndex(x=>/Weitere Angaben aus ABC Kontakte/i.test(x)),zeilen=[],frei=[];
  if(i>=0){let e=zl.findIndex((x,n)=>n>i&&/^\W*Ende\W*$/.test(x));if(e<0)e=zl.length;frei.push(...zl.slice(0,i));zl.slice(i+1,e).forEach(x=>{const a=oZeileVon(x);if(a)zeilen.push(a);else if(x.trim())frei.push(x)});frei.push(...zl.slice(e+1))}
  else{const s=new Set((soll||[]).map(abEng));zl.forEach(x=>{const a=x.trim()&&s.has(abEng(x))&&oZeileVon(x);if(a)zeilen.push(a);else if(!/^\W*Ende\W*$/.test(x)||!x.trim())frei.push(x)})}
  return {text:frei.join('\n').replace(/\n{3,}/g,'\n\n').trim(),zeilen}}
const oBlock=(l,id)=>abZuOutlook(l,id).personalNotes.split('\n');
function abVonOutlook(c,id,gruppen,soll){const {l,u}=abReihe(),std=oStd(id),nz=oNotiz(c.personalNotes,soll),von=nz.zeilen.filter(z=>z.von);
  const mit=(k,v,t,wert)=>{const e=abEng(wert||v),x=von.find(y=>abKlasse(y.k)===abKlasse(k)&&(abEng(y.von)===e||abKlasse(k)==='Tel'&&normPhone(y.von)&&normPhone(y.von)===normPhone(v)));return x?[x.k,x.t,1]:[k,t]},
    // Ohne die Zeile „Art von …“ ist die Kategorie nur geraten: E-Mails haben in Outlook keine, und ohne die Zeilen der App fehlt sie überall
    vt=k=>k==='E-Mail'||!nz.zeilen.length?{vt:1}:{};
  const kw=(k,v,t)=>{v=abTxt(v);if(!v)return;const [k2,t2,f]=mit(k,v,t);u(abA('kw',k2,v,Object.assign({t:t2},f?{}:vt(k))))};
  Object.entries(O_NAME).forEach(([o,k])=>u(abA('n',k,c[o])));Object.entries(O_ORG).forEach(([o,k])=>u(abA('org',k,c[o])));
  // Outlook speichert den Geburtstag mit Uhrzeit: Mitternacht in Deutschland ist 22 oder 23 Uhr am Vortag
  if(c.birthday&&!/^(0001|4501)/.test(c.birthday)){const d=new Date(c.birthday);if(!isNaN(d)){if(d.getUTCHours()>=20)d.setUTCDate(d.getUTCDate()+1);const y=d.getUTCFullYear();u(abA('geb','',abIso({year:y===1900?0:y,month:d.getUTCMonth()+1,day:d.getUTCDate()})))}}
  (c.emailAddresses||[]).forEach(x=>kw('E-Mail',x&&x.address,std.a));kw('Mobil',c.mobilePhone,std.a);(c.homePhones||[]).forEach(x=>kw('Telefon',x,std.a));(c.businessPhones||[]).forEach(x=>kw('Telefon',x,std.b));kw('Web',c.businessHomePage,std.b);
  O_ADR.forEach((f,i)=>{const a=c[f]||{},o={strasse:a.street,plz:a.postalCode,ort:a.city,region:a.state,land:a.countryOrRegion};if(!Object.values(o).some(Boolean))return;const [,t,g]=mit('Adresse','',[std.a,std.b,'sonstige'][i],oAdrText({strasse:abTxt(o.strasse),plz:o.plz,ort:o.ort})),y=abAdrAtom(t,o);if(y&&!g)Object.assign(y,vt('Adresse'));u(y)});
  if(c.spouseName)u(abA('rel','Ehepartner/in',c.spouseName));(c.children||[]).forEach(x=>u(abA('rel','Kind',x)));if(c.assistantName)u(abA('rel','Assistent/in',c.assistantName));if(c.manager)u(abA('rel','Vorgesetzte/r',c.manager));
  (c.categories||[]).filter(g=>gruppen.has(abTxt(g))).forEach(g=>u(abA('grp','',g,abTxt(g)===AB_LABEL?{d:1}:{})));
  u(abA('note','',nz.text));nz.zeilen.filter(z=>z.h).forEach(u);return l}

/* ---------- Vergleich je Angabe ---------- */
// Angaben, die Telefone und andere Programme beim Weiterreichen gern fallen lassen: fehlen sie, war es ein Verlust und keine Absicht
const abZart=a=>!!a.d||a.f==='tag'||a.f==='rel'||a.f==='x'||a.f==='n'&&/^(phon|spitz|suffix|titel)/.test(a.k)||a.f==='kw'&&/^(Social Media|Messenger|Web|Fax)$/.test(a.k);
const AB_VAGE=/^(sonstige|sonstiges|other|)$/i;
// r ist nur eine beschädigte Fassung von d (gekürzt, anders geschrieben, Bezeichnung verloren), keine inhaltliche Änderung
function abVerloren(d,r){if(d.f!==r.f)return false;
  if(d.f==='kw'){const nr=/^(Mobil|Telefon|Fax)$/;if(abKlasse(d.k)!==abKlasse(r.k)&&!(nr.test(d.k)&&nr.test(r.k))||(d.s||'')!==(r.s||'')&&r.s)return false;
    let gleich=abNorm(d)===abNorm(r);
    if(!gleich&&d.k==='Adresse'){const a=d.adr||{},b=r.adr||{},g=(x,y)=>abEng(x)===abEng(y);gleich=abEng([a.strasse,a.zusatz,a.plz,a.ort].join(''))===abEng([b.strasse,b.zusatz,b.plz,b.ort].join(''))&&(g(a.land,b.land)||!b.land||!d.v.includes(a.land))&&(!b.region||g(a.region,b.region)||!a.region)}
    if(!gleich&&!/^(E-Mail|Mobil|Telefon|Fax)$/.test(d.k))gleich=istVerlust(d.v,r.v);if(!gleich)return false;
    // dieselbe Nummer, nur die Bezeichnung ist ungenauer geworden
    return d.t===r.t||r.vt||AB_VAGE.test(r.t||'')||r.t==='geschäftlich'&&/^(dienstlich|Zentrale)$/.test(d.t)||!KW_TYP.includes(r.t)&&r.t!=='dienstlich'}
  if(d.f==='geb'||d.f==='tag'){const dat=d.v===r.v||r.v.startsWith('1900-')&&d.v.slice(5)===r.v.slice(5);return dat&&(d.f==='geb'||d.k===r.k||/^(Jahrestag|Sonstiges|other|)$/i.test(r.k)||istVerlust(d.k,r.k))}
  if(d.f==='rel')return (d.v===r.v||istVerlust(d.v,r.v))&&(d.k===r.k||AB_VAGE.test(r.k)||istVerlust(d.k,r.k));
  return d.k===r.k&&istVerlust(d.v,r.v)||d.f==='x'&&(d.v===r.v&&istVerlust(d.k,r.k))}
/* D: jetzt in ABC Kontakte, R: jetzt beim Dienst, B: zuletzt übergeben (Set, null = unbekannt), E: Echo {f,z}, ent: schon Entschiedenes.
   Ergebnis: off = offene Fragen [{op:'neu'|'anders'|'weg',d,r}], verl = Zahl stiller Verluste */
function abVergleich(D,R,B,E,ent,id){const dm=new Set(D.map(a=>a.h)),rm=new Set(R.map(a=>a.h)),f=new Set(E&&E.f||[]),z=new Set(E&&E.z||[]);
  let fehlt=D.filter(a=>!rm.has(a.h)),neu=R.filter(a=>!dm.has(a.h)&&!z.has(a.h)&&!(B&&B.has(a.h))),verl=0;const off=[];
  const raus=(l,x)=>{const i=l.indexOf(x);if(i>=0)l.splice(i,1)};
  // Vor- und Nachname zusammengezogen oder anders verteilt, sonst gleich
  const nm=l=>abEng(['titel','vorname','nachname','suffix'].map(k=>(l.find(a=>a.f==='n'&&a.k===k)||{}).v||'').join(''));
  if(neu.some(a=>a.f==='n')&&nm(D)===nm(R)){const w=a=>a.f==='n'&&/^(titel|vorname|nachname|suffix)$/.test(a.k);if(fehlt.some(w)&&!neu.some(r=>w(r)&&D.some(d=>d.f==='n'&&d.k===r.k&&abEng(d.v)===abEng(r.v)))){neu=neu.filter(a=>!w(a));fehlt=fehlt.filter(a=>!w(a));verl++}}
  neu.slice().forEach(r=>{const d=fehlt.find(d=>abVerloren(d,r));if(d){raus(neu,r);raus(fehlt,d);verl++}});
  neu=neu.filter(r=>{if(ent.has(r.h)){fehlt=fehlt.filter(d=>!ent.has(r.h+'|'+d.h));return false}
    if(r.d||r.f==='x'&&AB_NURZEIG.test(r.k)||r.f==='rel'&&r.k==='Mitglied'&&D.some(d=>d.f==='rel'&&d.k==='Mitglied'&&abVerloren(d,r))){verl++;return false}
    // dieselbe Angabe steht in ABC Kontakte schon als veraltet: dort nur noch nicht entfernt
    if(r.f==='kw'&&altSchon([id,(abMit(id)||{}).id].filter(Boolean),r.k,r.v))return false;
    // doppelt mit anderer Bezeichnung, z. B. dieselbe Nummer noch einmal
    if(r.f==='kw'&&D.some(d=>rm.has(d.h)&&abVerloren(d,r)))return false;return true});
  const war=d=>!!B&&B.has(d.h)&&!f.has(d.h)&&!d.d;
  const paar=(r,q)=>{const d=fehlt.find(q);if(d)raus(fehlt,d);raus(neu,r);off.push({op:d?(d.f==='kw'&&abNorm(d)===abNorm(r)&&abKlasse(d.k)===abKlasse(r.k)?'typ':'anders'):'neu',d,r})};
  neu.slice().filter(r=>['n','geb','org','note','x'].includes(r.f)).forEach(r=>paar(r,d=>d.f===r.f&&d.k===r.k));
  neu.slice().filter(r=>r.f==='kw').forEach(r=>{const g=d=>d.f==='kw'&&abKlasse(d.k)===abKlasse(r.k)&&(d.s||'')===(r.s||'')&&war(d);const q=[d=>d.f==='kw'&&abKlasse(d.k)===abKlasse(r.k)&&(d.s||'')===(r.s||'')&&abNorm(d)===abNorm(r),d=>g(d)&&d.k===r.k&&d.t===r.t,d=>g(d)&&d.t===r.t,g].find(q=>fehlt.some(q))||(()=>false);paar(r,q)});
  neu.slice().filter(r=>r.f==='tag'||r.f==='rel').forEach(r=>paar(r,d=>d.f===r.f&&d.k===r.k&&war(d)));
  neu.slice().forEach(r=>paar(r,()=>false));
  const weg=fehlt.filter(d=>war(d)&&!ent.has('-'+d.h));
  const still=weg.filter(abZart),frag=weg.filter(d=>!abZart(d));verl+=still.length;
  // gleich mehrere Angaben auf einmal weg: so löscht niemand, das war ein Programm
  if(frag.length>=4)verl+=frag.length;else frag.forEach(d=>off.push({op:'weg',d}));
  return {off,verl}}
// Fehlt dieselbe Art Angabe bei vielen Kontakten zugleich, hat sie ein Programm verloren und niemand gelöscht
function abMassenverlust(l){const n={},da={};l.forEach(({D,off})=>{const s=new Set();D.forEach(a=>s.add(a.f+a.k+(a.t||'')));s.forEach(k=>da[k]=(da[k]||0)+1);off.forEach(o=>{if(o.op==='weg'){const k=o.d.f+o.d.k+(o.d.t||'');n[k]=(n[k]||0)+1}})});
  l.forEach(x=>{const o=x.off.filter(y=>{if(y.op!=='weg')return true;const k=y.d.f+y.d.k+(y.d.t||'');return !(n[k]>=5&&n[k]>da[k]*.2)});x.verl+=x.off.length-o.length;x.off=o})}
// Was beim Dienst stehen soll: Stand aus ABC Kontakte, aber noch nicht Entschiedenes bleibt dort, wie es ist
/* Verknüpfte Kontakte: Angaben, die nur dort stehen und dort bleiben sollen (nd). K bleibt am Kontakt dort, D und R sind der Rest zum Vergleichen.
   Gibt es das Feld nur einmal (Name, Geburtstag, Notiz …), tritt der Wert aus ABC Kontakte zurück, bis er hier geändert wird. */
const abNm=a=>a.f==='n'&&/^(titel|vorname|nachname|suffix)$/.test(a.k);
const abEinzel=a=>abNm(a)?'n':/^(kw|tag|rel|grp)$/.test(a.f)?'':a.f+a.k;
function abBehalten(D,R,nd,B){const da=new Set(D.map(a=>a.h)),alle=new Set(R.filter(a=>nd.has(a.h)&&!da.has(a.h)));let K=[...alle];const weg=new Set();
  [...new Set(K.map(abEinzel))].forEach(s=>{if(!s)return;const ds=D.filter(a=>abEinzel(a)===s);if(!ds.length)return;if(B&&ds.some(d=>!B.has(d.h))){K=K.filter(a=>abEinzel(a)!==s);return}
    ds.forEach(d=>weg.add(d));if(s==='n')R.filter(a=>abNm(a)&&!K.includes(a)).forEach(a=>{K.push(a);alle.add(a)})});
  return {D:D.filter(a=>!weg.has(a)),R:R.filter(a=>!alle.has(a)),K}}
const abZiel=(D,off)=>{const weg=new Set(off.filter(o=>o.d).map(o=>o.d));return [...D.filter(a=>!weg.has(a)),...off.filter(o=>o.r).map(o=>o.r)]};

/* ---------- Offene Fragen in den Eingang, Entscheidungen von dort ---------- */
const abSk=o=>(o.r?o.r.h:'')+'|'+(o.d?o.d.h:'');
function abEnt(ds){const m=new Map();S.vorg.forEach(v=>{if(!v.sync||v.sync.d!==ds)return;const id=entId(v.ziel);(v.items||[]).forEach(i=>{if(i.status==='offen'||!i.sk)return;let s=m.get(id);if(!s)m.set(id,s=new Set());const [r,d]=i.sk.split('|');s.add(r||'-'+d);if(r&&d)s.add(i.sk);if(r&&(!d||i.feld==='notiz')&&i.status==='verworfen')s.add('!'+r)})});return m}
const abSchlank=a=>{if(!a)return undefined;const o={};['f','k','t','s','v','o','i'].forEach(k=>{if(a[k])o[k]=a[k]});return o};
function abZeile(o,ds){const {op,d,r}=o,a=r||d,base={id:'i'+(++itN),status:'offen',sk:abSk(o)};
  if(a.f==='kw'&&(op==='neu'||op==='anders')&&/^(E-Mail|Mobil|Telefon|Fax|Adresse|Web|Social Media|Messenger)$/.test(a.k))return Object.assign(base,{kind:'kw',art:a.k,typ:a.t||'privat',dienst:a.s||'',neu:r.v,alt:d?d.v:'',altId:d&&d.i||'',mode:d?'ersetzen':'neu',label:abLabel(a)});
  return Object.assign(base,{kind:'abg',op,feld:a.f==='note'?'notiz':'',label:op==='typ'?a.k+' '+r.v+': Kategorie':abLabel(a),alt:!d?'':op==='typ'?(d.k===r.k?'':d.k+' ')+d.t:abZeig(d),neu:op==='weg'?'dort gelöscht':op==='typ'?(d.k===r.k?'':r.k+' ')+r.t:o.beide?d.v+'\n\n'+r.v:abZeig(r),d:abSchlank(d),r:abSchlank(r),bei:AB_Q[ds]})}
function abInEingang(ds,id,off,verb){const v0=S.vorg.find(v=>v.status==='offen'&&v.sync&&v.sync.d===ds&&entId(v.ziel)===id),soll=new Map(off.map(o=>[abSk(o),o]));
  if(!v0&&!off.length)return 0;
  if(v0){v0.items=v0.items.filter(i=>i.status!=='offen'||!i.sk||soll.has(i.sk));const da=new Set(v0.items.map(i=>i.sk));let n=0;soll.forEach((o,k)=>{if(!da.has(k)){v0.items.push(abZeile(o,ds));n++}});
    if(!v0.items.some(i=>i.status==='offen')){if(v0.items.length)v0.status='erledigt';else S.vorg=S.vorg.filter(v=>v!==v0)}return n}
  const x=recOf(id),p=id[0]==='P'?x:null;
  S.vorg.push({id:vId(),datum:T,quelle:AB_Q[ds],von:U.user,text:AB_Q[ds]+': '+ownerName(id),rec:{vorname:p&&p.vorname||'',nachname:p&&p.nachname||'',titel:'',org:id[0]==='O'?x.name:'',funktion:'',emails:[],phones:[],adressen:[],web:'',geburtstag:''},
    ziel:id,zielFest:true,erk:ERK(),grund:verb?'dort schon vorhanden':'dort geändert',status:'offen',sync:{d:ds},items:[...soll.values()].map(o=>abZeile(o,ds))});return soll.size}
// Zeile im Eingang für „dort gelöscht“
function abWegHtml(v,i,head){const at=`data-v="${esc(v.id)}" data-i="${esc(i.id)}"`,st=i.status;
  return `<div class="vi ${esc(st)}">${head}<div class="vi-v"><div class="vi-n" translate="no">${esc(i.alt)}</div><div class="s muted">${st==='offen'?`Fehlt bei ${esc(i.bei)}. „Behalten“ stellt die Angabe dort wieder her.`:st==='verworfen'?'Bleibt in ABC Kontakte.':'Gilt nicht mehr.'}</div></div><div class="vi-a">${st==='offen'?`<button class="btn sm" data-act="vDrop" ${at}>Behalten</button><button class="btn sm primary" data-act="vTake" ${at}>${i.d&&i.d.f==='kw'?'Als veraltet markieren':'Auch hier entfernen'}</button>`:`<span class="chip">${st==='verworfen'?'behalten':'übernommen'}${i.von?' · '+esc(i.von):''}</span>`}</div></div>`}
// Entscheidung „übernehmen“ in die richtigen Felder schreiben
function abNimm(v,i,neu,quiet){const id=v.ziel,x=recOf(id),d=i.d,r=i.r,a=r||d,weg=i.op==='weg',own=d&&d.o&&anyObj(d.o)?anyObj(d.o):null,mit=abMit(id),q=t=>{if(!quiet)toast(t);return false};if(!x)return false;
  let w=weg?'':neu;const lg=t=>log(ownerName(id)+': '+t+' ('+i.bei+', Vorgang '+v.id+')');
  if(a.f==='geb'||a.f==='tag'){if(!weg){w=gebParse(neu);if(!w)return q('Datum bitte als TT.MM.JJJJ oder TT.MM.')}}
  if(a.f==='kw'){const k=S.kw.find(k=>k.id===d.i&&k.status==='aktiv');if(k){if(weg){k.status='archiviert';k.bis=T;k.bev=false}else{const m=neu.match(/^(Mobil|Telefon) (.+)$/);k.typ=m?m[2]:neu;if(m)k.art=m[1]}}}
  else if(a.f==='n'){if(id[0]==='F'){if(!w||a.k!=='nachname')return q('Bitte einen Namen eintragen');x.name=w}else{if(!w&&(a.k==='vorname'&&!x.nachname||a.k==='nachname'&&!x.vorname))return q('Bitte einen Namen eintragen');x[a.k]=w}}
  else if(a.f==='geb'){x.geburtstag=w;x.gebOJ=w.startsWith('1900-')}
  else if(a.f==='org'){if(a.k!=='firma')x[a.k]=w;else if(id[0]==='O'){if(!w)return q('Bitte einen Namen eintragen');x.name=w}else{const o=w&&S.org.find(o=>fold(o.name)===fold(w));x.orgId=o?o.id:'';x.firma=o?'':w}}
  else if(a.f==='tag'){const o=own||x,hh=a.k==='Hochzeitstag'&&(id[0]==='F'?x:F(x.famId)),alt=d&&(o.tage||[]).find(t=>tagTxt(t)===d.k&&t.datum.slice(5)===d.v.slice(5));
    if(alt){if(weg)o.tage=o.tage.filter(t=>t!==alt);else{alt.datum=w;alt.ohneJahr=w.startsWith('1900-')}}else if(hh)hh.hochzeitstag=w;
    else if(!weg){const art=TAG_ART.find(t=>t===a.k||a.k.startsWith(t+' ('));(x.tage=x.tage||[]).push({id:'t'+Date.now().toString(36)+i.id,art:art||'Jahrestag',label:art?a.k.slice(art.length).replace(/^ \((.*)\)$/,'$1'):a.k,datum:w,ohneJahr:w.startsWith('1900-')})}}
  else if(a.f==='rel'&&id[0]==='P'){const alt=(x.rel||[]).slice(),nm=z=>z.ref?ownerName(z.ref):z.name;x.rel=alt.filter(z=>!(d&&(z.label||'Sonstige')===d.k&&abTxt(nm(z))===d.v));if(!weg){const p=S.per.find(p=>pname(p).toLowerCase()===w.toLowerCase());x.rel.push({label:a.k,name:w,ref:p?p.id:''})}famRelSync(x,alt)}
  else if(a.f==='note')x.notiz=w;
  else if(a.f==='grp'){const o=own||x,g=o.id[0]==='O'?orgGrp(o):o.id[0]==='F'?hhGrp(o):grpOf(o),n=weg?g.filter(y=>abTxt(y)!==d.v):[...g,w];if(!weg&&!S.kats.includes(w))S.kats.push(w);if(o.id[0]==='O')setOrgGrp(o,n);else if(o.id[0]==='F')o.kreise=[...new Set(n)];else setGrp(o,n)}
  else{const m=a.f==='x'&&(AB_X[id[0]][a.k]?[x,AB_X[id[0]][a.k]]:AB_X.F[a.k]&&(id[0]==='F'?x:mit)?[id[0]==='F'?x:mit,AB_X.F[a.k]]:null);
    if(m)m[0][m[1]]=w;else x.notiz=[abTxt(x.notiz),abLabel(a).replace(/^Beziehung: /,'')+': '+w].filter(Boolean).join('\n')} // kein Feld dafür: lesbar in die Notiz, nie verloren
  lg(i.label+(weg?' '+i.alt+(a.f==='kw'?' als veraltet markiert':' entfernt'):' '+(i.alt||'–')+' → '+neu));return true}

/* ---------- Echo: was ein Dienst nach dem Schreiben anders zurückgibt (acht Teile, eine Excel-Zelle fasst 32.767 Zeichen) ---------- */
const abEimer=(ds,id)=>'abgE'+ds+[...id].reduce((a,c)=>a+c.charCodeAt(0),0)%8;
const abEcho=(ds,id)=>(S[abEimer(ds,id)]||{})[id]||null;
function abEchoSet(ds,id,e){const k=abEimer(ds,id),alt=abEcho(ds,id),leer=!e||!(e.f||[]).length&&!(e.z||[]).length&&!(e.d||[]).length&&!e.n&&!e.b;if(leer?!alt:JSON.stringify(alt)===JSON.stringify(e))return;const o=Object.assign({},S[k]||{});if(leer)delete o[id];else o[id]=e;S[k]=o}
function abZurueck(ds,x,R){const w=new Set(x.W.map(a=>a.h)),r=new Set(R.map(a=>a.h)),alt=abEcho(ds,x.k.id)||{},e={};const f=[...w].filter(h=>!r.has(h)),z=[...r].filter(h=>!w.has(h));if(f.length)e.f=f;if(z.length)e.z=z;if(x.verl)e.n=(alt.n||0)+1;if(alt.b)e.b=alt.b;const da=new Set(x.k.a.map(a=>a.h)),nd=(x.nd||[]).filter(h=>r.has(h)&&!da.has(h));if(nd.length)e.d=nd;abEchoSet(ds,x.k.id,e)}

/* ---------- Kontakte, die die Person bei Google selbst angelegt hat (Wunsch 29.12.2026) ----------
   Ein gleicher Name allein beweist nicht, dass es dieselbe Person ist. Darum:
     gleicher Name und eine gemeinsame Nummer, E-Mail, Adresse oder der Geburtstag, nichts spricht dagegen → verknüpfen
     gleicher Name, sonst nichts Gemeinsames → Eingang fragt; so lange legt die App dort nichts doppelt an (pl.halt)
     sonst → neuer Kontakt im Eingang; v.gvon merkt sich, welcher es war, und verknüpft ihn nach dem Übernehmen */
const abKind=l=>l.some(a=>a.f==='n'&&/^(vor|nach)name$/.test(a.k))?'n':l.some(a=>a.f==='org'&&a.k==='firma')?'o':'';
// Was in ABC Kontakte beim Haushalt oder bei der Organisation steht, gehört auch zur Person
function abUmfeld(id,idx){const p=id[0]==='P'&&P(id);return p?[p.famId,p.orgId].flatMap(x=>x&&idx.has(x)?idx.get(x).a:[]):[]}
const abGebAnders=(a,b)=>{const g=l=>(l.find(x=>x.f==='geb')||{}).v,x=g(a),y=g(b);return !!x&&!!y&&(x.slice(5)!==y.slice(5)||!x.startsWith('1900-')&&!y.startsWith('1900-')&&x!==y)};
// Belege, dass zwei gleichnamige Kontakte derselbe sind: 0 = keine, -1 = etwas spricht dagegen
function abBelege(k,R,idx){if(abGebAnders(k.a,R))return -1;const D=[...k.a,...abUmfeld(k.id,idx)],kw=a=>a.f==='kw'&&/^(E-Mail|Mobil|Telefon|Adresse)$/.test(a.k);
  let n=R.filter(r=>kw(r)&&D.some(d=>kw(d)&&abKlasse(d.k)===abKlasse(r.k)&&(abNorm(d)===abNorm(r)||d.k==='Adresse'&&abVerloren(Object.assign({},d,{t:r.t}),r)))).length;
  if(k.id[0]==='P'&&R.some(r=>r.f==='geb')&&k.a.some(a=>a.f==='geb'))n++;return n}
// Merkliste der Kontakte, die bewusst nur bei Google bleiben (Fingerabdrücke in vier Teilen)
const abIgn=()=>new Set([0,1,2,3].flatMap(i=>(S['abgF'+i]||'').match(/.{5}/g)||[]));
function abIgnSet(l){const t=['','','',''];l.forEach(h=>{t[h.charCodeAt(4)%4]+=h});t.forEach((s,i)=>{if(s)S['abgF'+i]=s;else delete S['abgF'+i]})}
// Datensatz für den Eingang: jede Angabe bekommt ihr Feld, was keins hat, steht lesbar in der Notiz
function abRec(R){const r={vorname:'',nachname:'',titel:'',org:'',abteilung:'',funktion:'',emails:[],phones:[],adressen:[],web:'',geburtstag:'',social:[],im:[],tage:[],rel:[],felder:{},grp:[]},nz=[],XP=AB_X.P;let note='';
  R.forEach(a=>{const v=a.v,t=a.t||'privat';
    if(a.f==='n'){if(/^(vorname|nachname|titel)$/.test(a.k))r[a.k]=v;else r.felder[a.k]=v}
    else if(a.f==='org')r[a.k==='firma'?'org':a.k]=v;
    else if(a.f==='geb'){r.geburtstag=v;if(v.startsWith('1900-'))r.gebOJ=true}
    else if(a.f==='kw'&&a.k==='E-Mail')r.emails.push({wert:v,typ:t});
    else if(a.f==='kw'&&/^(Mobil|Telefon|Fax)$/.test(a.k))r.phones.push({wert:v,art:a.k==='Telefon'?phoneArt(v):a.k,typ:t});
    else if(a.f==='kw'&&a.k==='Adresse')r.adressen.push({wert:v,typ:t});
    else if(a.f==='kw'&&a.k==='Web'&&!r.web)r.web=v;
    else if(a.f==='kw'&&a.k==='Social Media')r.social.push({dienst:a.s||'',wert:v});
    else if(a.f==='kw'&&a.k==='Messenger')r.im.push({dienst:a.s||'',wert:v});
    else if(a.f==='tag'){const art=a.k==='Hochzeitstag'?a.k:TAG_ART.find(t=>t===a.k||a.k.startsWith(t+' ('));r.tage.push({art:art||'Jahrestag',label:art?a.k.slice(art.length).replace(/^ \((.*)\)$/,'$1'):a.k,datum:v,ohneJahr:v.startsWith('1900-')})}
    else if(a.f==='rel')r.rel.push({label:a.k,name:v});
    else if(a.f==='grp'){if(!a.d)r.grp.push(v)}
    else if(a.f==='note')note=v;
    else if(a.f==='x'&&XP[a.k])XP[a.k]==='anrede'?r.anrede=v:r.felder[XP[a.k]]=v;
    else nz.push(abLabel(a)+': '+v)});
  if(!r.vorname&&!r.nachname&&r.org)r.firma=true;if(!r.grp.length)delete r.grp;
  note=[note,...nz].filter(Boolean).join('\n');if(note)r.felder.notiz=note;return r}
const abText=R=>R.filter(a=>!a.d).map(a=>abLabel(a)+': '+abZeig(a)).join('\n');
// Derselbe Eintrag lag schon im Eingang: es gilt, was dort entschieden wird
function abVorgVon(v){for(let n=0;v&&v.entDop&&n<9;n++){const o=S.vorg.find(x=>x.id===v.entDop);if(!o)break;v=o}return v}
/* Ordnet die Kontakte ohne Kennung zu. Liefert die, die jetzt verknüpft werden: {k,e,R,nd bleibt dort, zu schon entschieden}.
   pl.imp kommt in den Eingang, pl.halt wird dort vorerst nicht angelegt, pl.fremd bleibt unberührt. */
function abFremde(pl,A,idx,da,fremde){const out=[],vby=new Map(),ign=abIgn(),frei=[],weg=new Set();
  S.vorg.forEach(v=>{if(v.gvon)vby.set(v.gvon,v)});
  const zuK=z=>{z=entId(z||'');if(idx.has(z))return idx.get(z);const m=z[0]==='F'&&F(z)&&members(F(z));return m&&m.length===1?idx.get(m[0].id):null};
  const name=l=>abEng(abAnzeige(l)),halt=k=>{if(k&&!da.has(k.id))pl.halt.add(k.id)},nimm=x=>{out.push(x);weg.add(x.k.id)};
  fremde.forEach(e=>{const R=e.R=A.von(e,'',pl);if(!R.some(a=>!a.d)){pl.fremd++;return}
    const v0=vby.get(e.rid),v=abVorgVon(v0);if(!v){frei.push({e,R});return}
    if(v.status==='offen'){(v.gleich||[]).concat(v.ziel||'',v.fam&&v.fam.fid||'').forEach(z=>halt(zuK(z)));pl.fremd++;return}
    // Entschieden: übernommen (oder nichts Neues) → verknüpfen; verworfen nur, wenn es sicher derselbe Kontakt ist
    const k=v.status==='abgelegt'?null:zuK(/^[PFO]-/.test(v.ziel||'')?v.ziel:v.fam&&v.fam.fid),nein=vVerw(v)||v.fam&&famVerw(v);
    if(!k||da.has(k.id)||weg.has(k.id)||nein&&(name(k.a)!==name(R)||abGebAnders(k.a,R))){pl.fremd++;return}
    const kannt=new Set((v0.gstand||'').match(/.{5}/g)||[]),hier=new Set(k.a.map(a=>a.h)),nd=[],zu=[];
    // von Hand Berichtigtes und als veraltet Abgelegtes gilt auch dort, alles andere bleibt dort stehen
    const berichtigt=new Set((v.items||[]).filter(i=>i.status==='übernommen'&&abEng(vW(i))!==abEng(i.neu)).map(i=>abEng(i.neu)));
    R.forEach(r=>{if(!kannt.has(r.h)||hier.has(r.h))return;zu.push(r.h);const s=abEinzel(r),streit=s&&k.a.some(d=>abEinzel(d)===s);
      if(nein||(streit?s==='n'&&!v.nameHand&&name(k.a)!==name(R):!berichtigt.has(abEng(r.v))))nd.push(r.h)});
    nimm({k,e,R,nd,zu})});
  // Gleichnamige: je Kontakt in ABC Kontakte der passende dort
  const nach=new Map();pl.soll.forEach(k=>{if(da.has(k.id)||weg.has(k.id))return;const n=name(k.a);if(n.length<3)return;const l=nach.get(n);if(l)l.push(k);else nach.set(n,[k])});
  const paare=[];frei.forEach(x=>{const n=abKind(x.R)?name(x.R):'';x.gl=nach.get(n)||[];x.sicher=x.gl.filter(k=>(k.id[0]==='O')===(abKind(x.R)==='o')&&!pl.halt.has(k.id)&&(()=>{const b=abBelege(k,x.R,idx);
      // steht dort außer dem Namen nichts, gibt es auch nichts zu verwechseln
      return b>0||b===0&&x.gl.length===1&&x.R.every(a=>a.f==='n'||a.f==='grp')})());if(x.sicher.length===1)paare.push(x)});
  paare.sort((a,b)=>b.R.length-a.R.length).forEach(x=>{const k=x.sicher[0];if(weg.has(k.id))return;x.fertig=true;nimm({k,e:x.e,R:x.R})});
  frei.forEach(x=>{if(x.fertig)return;x.gl=x.gl.filter(k=>!weg.has(k.id));
    if(!x.gl.length&&ign.has(abKurz(x.e.rid))){pl.ign++;pl.fremd++;return}
    x.gl.forEach(halt);pl.fremd++;pl.imp.push(x)});
  // Auch anders Benannte können schon da sein („Mama“ mit derselben Nummer): erst fragen, dann anlegen
  pl.imp.forEach(x=>{const m=matchRec(abRec(x.R));if(m&&/^P-|^O-/.test(m.id)){const k=idx.get(entId(m.id));if(k&&!weg.has(k.id)&&!da.has(k.id)){halt(k);if(!x.gl.includes(k))x.gl.push(k)}}});
  return out}
// Neue Kontakte von dort in den Eingang legen. Bringt einer nichts Neues, schließt sich sein Vorgang gleich
function abHolen(pl){let n=0;pl.zu=0;if(!pl.imp.length)return 0;const belegt=new Set();
  amStueck(()=>pl.imp.forEach(({e,R,gl})=>{const v=mkVorg(abRec(R),'Google',abText(R),U.user);v.teile=R.filter(a=>!a.d).map(a=>({feld:abLabel(a),wert:abZeig(a)}));v.gvon=e.rid;v.gstand=abStand(R);if(gl.length)v.gleich=gl.map(k=>k.id);
    const o=/^[PO]-/.test(v.ziel||'')&&anyObj(v.ziel),anders=o&&abEng(ownerName(v.ziel))!==abEng(abAnzeige(R));
    // Gleiche Nummer, anderer Name („Mama“, „Zuhause“): auch ohne Neues erst fragen, ob es dieselbe Person ist
    if(v.status==='offen'&&(anders||!entZu(v)&&!vClose(v)))n++;
    const w=abVorgVon(v),z=[w.ziel,w.fam&&w.fam.fid].map(z=>entId(z||'')).filter(z=>/^[PFO]-/.test(z));z.forEach(z=>{belegt.add(z);if(z[0]==='F'&&F(z)&&members(F(z)).length===1)belegt.add(members(F(z))[0].id)});if(z.length&&w.status!=='offen')pl.zu++}));
  // Was gerade im Eingang geklärt wird, entsteht dort noch nicht
  pl.neu=pl.neu.filter(x=>{if(!belegt.has(x.k.id))return true;pl.halt.add(x.k.id);return false});ENT=null;return n}

/* ---------- Plan: was ist zu tun? Schreibt noch nichts beim Dienst. ---------- */
let AL={an:'',text:'',f:{},plan:null};
const abCfg=ds=>S['abg'+ds]||{};
const abLok=ds=>{try{return JSON.parse(localStorage.getItem('kb-abgleich-'+ds))||{}}catch(e){return {}}};
const abLokSet=(ds,o)=>{try{localStorage.setItem('kb-abgleich-'+ds,JSON.stringify(Object.assign(abLok(ds),o)))}catch(e){}};
// Hat sich seit dem letzten Abgleich hier etwas geändert (auch Entscheidungen im Eingang)?
function abSig(ds,soll){soll=soll||abSoll();const n=S.vorg.reduce((n,v)=>n+(v.sync&&v.sync.d===ds?v.items.filter(i=>i.status!=='offen').length:0)+(ds==='g'&&v.gvon&&v.status!=='offen'?1:0),0);return abHash(n+'|'+abGruppen(soll).sort().join('|')+soll.map(k=>k.id+abStand(k.a)+k.bildH).sort().join())}
async function abPlanen(ds){const A=AB_DIENST[ds],G=await A.lesen(),soll=abSoll(),namen=abGruppen(soll),ent=abEnt(ds),leer=new Set();
  const pl={ds,G,soll,namen,neu:[],upd:[],foto:[],del:[],bleibt:[],gleich:0,fremd:0,namensgleich:0,verl:0,verb:[],imp:[],halt:new Set(),ign:0};if(A.gruppen)A.gruppen(pl);
  const idx=new Map(soll.map(k=>[k.id,k])),da=new Map(),fremdN=new Set(),rest=[],fremde=[];
  G.kontakte.forEach(e=>{if(!e.ids.length){if(A.verknuepfen){fremde.push(e);return}pl.fremd++;const n=e.name.toLowerCase();if(n)fremdN.add(n);return}e.ids=e.ids.map(entId);rest.push(e)});
  // Gibt es einen Kontakt dort zweimal, gilt der mit dem frischesten Stand; der andere ist überzählig
  const frisch=e=>{const i=e.ids.find(i=>idx.has(i));return i&&e.stand===abStand(idx.get(i).a)?0:e.stand?1:2};rest.sort((a,b)=>frisch(a)-frisch(b));
  const l=[];rest.forEach(e=>{const id=e.ids.find(i=>idx.has(i)&&!da.has(i)),k=id&&idx.get(id);e.id=id||e.ids[0];const B=abStandSet(e.stand);
    const R=e.R=A.von(e,e.id,pl,k||idx.get(e.id));
    if(!k){const E=abEcho(ds,e.id)||{},kenn=new Set([...(B||[]),...(E.z||[]),...(idx.get(e.id)?idx.get(e.id).a.map(a=>a.h):[])]);e.art=idx.has(e.id)?'doppelt':e.eigen?'eigen':'weg';(!e.eigen&&B&&R.every(a=>kenn.has(a.h)||a.d)?pl.del:pl.bleibt).push(e);return}
    da.set(id,e);mach(k,e,R,B);
  });
  if(A.verknuepfen)abFremde(pl,A,idx,da,fremde).forEach(({k,e,R,nd,zu})=>{da.set(k.id,e);e.id=k.id;e.eigen=true;e.neuVerb=true;e.R=R;pl.verb.push({k,e});mach(k,e,R,null,nd,zu)});
  function mach(k,e,R,B,nd,zu){const id=k.id,E=abEcho(ds,id);
    // dort zusammengeführte Kontakte: was zum anderen gehört, ist hier keine Neuigkeit
    const andere=new Set(e.ids.filter(i=>i!==id&&idx.has(i)).flatMap(i=>idx.get(i).a.map(a=>a.h)));
    const en=new Set([...(ent.get(id)||leer),...(zu||[])]),weit=e.eigen?abUmfeld(id,idx):[],hier=new Set(k.a.map(a=>a.h));
    // Verknüpfte Kontakte verlieren dort nichts: Verworfenes und was in ABC Kontakte beim Haushalt oder bei der Organisation steht, bleibt
    const dort=new Set([...(E&&E.d||[]),...(nd||[]),...(e.eigen?R.filter(r=>!hier.has(r.h)&&!(B&&B.has(r.h))&&(en.has('!'+r.h)&&(r.f==='note'||!k.a.some(d=>abEinzel(r)&&abEinzel(d)===abEinzel(r)))||(r.f==='kw'||r.f==='tag')&&weit.some(u=>u.f===r.f&&(u.h===r.h||abVerloren(u,r))))).map(r=>r.h):[])]);
    const b=abBehalten(k.a,R,dort,B);
    const x=Object.assign({k,e,D:b.D,R,K:b.K,nd:[...dort],E},abVergleich(b.D,b.R.filter(a=>!andere.has(a.h)),B,E,en,id));
    // Beim Verknüpfen: andere Kategorie derselben Nummer ist keine Frage wert, zwei Notizen gehören hintereinander
    if(e.neuVerb)x.off=x.off.filter(o=>o.op!=='typ').map(o=>o.op==='anders'&&o.r.f==='note'?Object.assign(o,{beide:true}):o);l.push(x)}
  abMassenverlust(l);
  soll.forEach(k=>{if(!da.has(k.id)&&!pl.halt.has(k.id)){pl.neu.push({k,W:k.a});if(fremdN.has(abAnzeige(k.a).toLowerCase()))pl.namensgleich++}});
  l.forEach(x=>{x.W=[...abZiel(x.D,x.off),...x.K];const E=x.E||{},f=new Set(E.f||[]),z=new Set(E.z||[]),w=new Set(x.W.map(a=>a.h)),r=new Set(x.R.map(a=>a.h));
    // dreimal wiederhergestellt und dreimal wieder verloren: der Dienst oder ein Gerät kann es nicht halten
    if(x.verl&&(E.n||0)>=3&&x.e.stand===abStand(x.k.a)&&!x.off.length){abEchoSet(ds,x.k.id,Object.assign({},E,{f:[...w].filter(h=>!r.has(h)),z:[...r].filter(h=>!w.has(h)),n:0}));x.verl=0;pl.gleich++;return}
    // Ein Bild, das die Person dort selbst gewählt hat, bleibt
    if(x.e.neuVerb&&!x.e.bildFehlt||x.e.eigen&&!x.k.bild)x.e.bildH=x.k.bildH;
    const fot=x.k.bildH!==(x.e.bildH||'')||x.k.bild&&(x.e.bildFehlt||E.b&&Date.now()-E.b>7*864e5);if(fot)pl.foto.push(x);
    const anders=x.verl||x.e.ids.length>1||x.e.stand!==abStand(x.k.a)||x.k.bildH!==(x.e.bildH||'')||[...w].some(h=>!r.has(h)&&!f.has(h))||[...r].some(h=>!w.has(h)&&!z.has(h));
    if(anders){pl.upd.push(x);pl.verl+=x.verl}else if(!fot)pl.gleich++});
  pl.off=l;pl.offN=l.reduce((n,x)=>n+x.off.length,0);pl.sig=abSig(ds,soll);if(A.gruppenWeg)A.gruppenWeg(pl);return pl}
// Viele Löschungen auf einmal macht die App nie von allein
const abVielWeg=pl=>pl.del.length>Math.max(10,pl.soll.length*.05);
const abTeile=(l,n)=>{const r=[];for(let i=0;i<l.length;i+=n)r.push(l.slice(i,i+n));return r};
const abFehler=(R,k,e)=>R.fehl.push({id:k.id,t:String(e.message||e).slice(0,160)});
const abWart=ms=>new Promise(r=>setTimeout(r,window.KB_TEST_TOKEN?Math.min(ms,20):ms));
const abPacken=(x,id)=>({'abc-id':id,'abc-stand':abStand(x.k.a),'abc-bild':x.k.bildH||''});

/* ---------- Dienst Google (People-Schnittstelle, Anmeldung in google.js) ---------- */
const GG=window.KB_GOOGLE,G_API='https://people.googleapis.com/v1/',G_MASKE=[...G_FELDER,'memberships','clientData'].join(','),G_FRISCH='kb-google-frisch';
const gRuf=(m,p,b,e)=>GG.ruf(m,G_API+p,b,e);
const gCd=(o,k)=>((o.clientData||[]).filter(c=>c.key===k).map(c=>c.value));
const gFrisch=()=>{let o={};try{o=JSON.parse(localStorage.getItem(G_FRISCH))||{}}catch(e){}const t=Date.now()-30*60e3;Object.keys(o).forEach(k=>o[k]<t&&delete o[k]);return o};
const gFrischSet=rns=>{const o=gFrisch();rns.forEach(r=>{o[r]=Date.now()});try{localStorage.setItem(G_FRISCH,JSON.stringify(o))}catch(e){}};
const gRnGrp=p=>(p.memberships||[]).map(m=>m.contactGroupMembership&&m.contactGroupMembership.contactGroupResourceName).filter(Boolean);
const gFotoFehlt=p=>{const f=(p.photos||[]).filter(x=>!x.metadata||!x.metadata.source||x.metadata.source.type==='CONTACT');return !f.length||f.every(x=>x.default)};
const gStandVon=p=>{let s='';for(let i=0;i<20;i++){const t=gCd(p,'abc-stand'+(i||''))[0];if(!t)break;s+=t}return s};
const gVon=(p,pl)=>abVonGoogle(p,gRnGrp(p).map(r=>pl.nameOf.get(r)).filter(Boolean));
function gKoerper(x,pl){const p=abZuGoogle(x.W.filter(a=>a.f!=='grp')),e=x.e&&x.e.roh,rn=n=>(pl.lab.get(n)||{}).resourceName;
  // Labels, die ABC Kontakte nicht kennt, hat die Person bei Google vergeben: bleiben
  const fremd=e?gRnGrp(e).filter(r=>!pl.nameOf.has(r)):[];
  p.memberships=[...new Set(['contactGroups/myContacts',...fremd,...x.W.filter(a=>a.f==='grp').map(a=>rn(a.v)).filter(Boolean)])].map(r=>({contactGroupMembership:{contactGroupResourceName:r}}));
  const m=abPacken(x,x.k.id);p.clientData=[...(e?(e.clientData||[]).filter(c=>!/^abc-/.test(c.key)).map(c=>({key:c.key,value:c.value})):[]),{key:'abc-id',value:m['abc-id']},...abStuecke(m['abc-stand']).map((value,i)=>({key:'abc-stand'+(i||''),value})),...(m['abc-bild']?[{key:'abc-bild',value:m['abc-bild']}]:[]),...(x.e&&x.e.eigen?[{key:'abc-eigen',value:'1'}]:[])];
  if(e){p.resourceName=e.resourceName;p.etag=e.etag;p.metadata={sources:((e.metadata||{}).sources||[]).filter(s=>s.type==='CONTACT').map(s=>({type:s.type,id:s.id,etag:s.etag}))}}
  return p}
// Lehnt Google ein Paket ab, wird es geteilt, bis der eine unpassende Kontakt gefunden ist; alle anderen kommen durch
// nochmal: auch Störungen bei Google werden so eingegrenzt, wenn einfaches Wiederholen nicht half. Ein Fehler in der App selbst (ohne code) hält nie alle auf
async function gPaket(l,tu,fehl,nochmal){if(!l.length)return;try{await tu(l)}catch(e){if(e.code&&!(e.status>=500&&nochmal)&&![400,404,409,412,413].includes(e.status))throw e;if(!e.code)console.error(e);if(l.length===1){fehl(l[0].k,e);return}const h=l.length>>1;await gPaket(l.slice(0,h),tu,fehl,nochmal);await gPaket(l.slice(h),tu,fehl,nochmal)}}
const G_PAKET=50; // klein genug für eine schwache Verbindung am Telefon
// Die Antwort auf ein geglücktes Schreiben auswerten: ein Fehler hier darf es nicht wiederholen
const gDanach=fn=>{try{fn()}catch(e){console.error(e)}};
const AB_G={name:'Google Kontakte',kurz:'Google',verknuepfen:true,
  eingerichtet:()=>!!abCfg('g').an&&!!GG.zugang().clientId,bereit:()=>!!GG&&GG.hat(GG.RECHT.kontakte),
  zugang(zweck,still){GG.anmelden({zweck:'abgleich-'+zweck,rechte:[GG.RECHT.kontakte],still,ansicht:{view:U.view,kmode:U.kmode,sel:U.sel,stab:U.stab}})},
  link:e=>'https://contacts.google.com/person/'+encodeURIComponent(e.rid.replace('people/','')),
  async lesen(){const per=new Map(),grp=[];let t='';
    do{const r=await gRuf('GET','contactGroups?pageSize=1000&groupFields=name,groupType,clientData'+(t?'&pageToken='+encodeURIComponent(t):''));grp.push(...(r.contactGroups||[]).filter(g=>g.groupType==='USER_CONTACT_GROUP'));t=r.nextPageToken||''}while(t);
    const q='personFields='+G_MASKE+',metadata,photos&sources=READ_SOURCE_TYPE_CONTACT';
    do{const r=await gRuf('GET','people/me/connections?pageSize=1000&'+q+(t?'&pageToken='+encodeURIComponent(t):''));(r.connections||[]).forEach(p=>per.set(p.resourceName,p));t=r.nextPageToken||'';abSagt(per.size+' Kontakte gelesen')}while(t);
    // Die Liste hinkt frisch Geschriebenem einige Minuten hinterher: diese Kontakte einzeln nachlesen, sonst entstünden sie doppelt
    for(const s of abTeile(Object.keys(gFrisch()),200)){const r=await gRuf('GET','people:batchGet?'+s.map(x=>'resourceNames='+encodeURIComponent(x)).join('&')+'&'+q);
      (r.responses||[]).forEach(x=>{if(x.person&&x.person.resourceName)per.set(x.person.resourceName,x.person);else if(x.requestedResourceName)per.delete(x.requestedResourceName)})}
    return {grp,kontakte:[...per.values()].map(p=>({rid:p.resourceName,roh:p,ids:gCd(p,'abc-id'),eigen:gCd(p,'abc-eigen').length>0,stand:gStandVon(p),bildH:gCd(p,'abc-bild')[0]||'',bildFehlt:gFotoFehlt(p),name:abAnzeige(abVonGoogle(p,[])).replace(/^\?$/,'')}))}},
  // Gruppe erkennen: an der eigenen Kennung, sonst am gleichen Namen (dann nutzt die App das vorhandene Label mit)
  gruppen(pl){const lab=pl.lab=new Map(),nameOf=pl.nameOf=new Map();pl.G.grp.forEach(g=>{const m=gCd(g,'abc-gruppe')[0];if(m&&!lab.has(m)){lab.set(m,g);nameOf.set(g.resourceName,m)}});
    pl.G.grp.forEach(g=>{if(nameOf.has(g.resourceName))return;const nm=pl.namen.find(n=>n.toLowerCase()===abTxt(g.name).toLowerCase());if(nm&&!lab.has(nm)){lab.set(nm,g);nameOf.set(g.resourceName,nm)}});
    pl.grpNeu=pl.namen.filter(n=>!lab.has(n));pl.grpName=pl.G.grp.filter(g=>{const m=gCd(g,'abc-gruppe')[0];return m&&pl.namen.includes(m)&&lab.get(m)===g&&abTxt(g.name)!==m})},
  // Eigene Labels ohne Gruppe in ABC Kontakte: nur entfernen, wenn kein Kontakt darin bleibt, den die App nicht führt
  gruppenWeg(pl){const bleibt=new Set();pl.G.kontakte.forEach(e=>{if(!e.ids.length)gRnGrp(e.roh).forEach(r=>bleibt.add(r))});pl.bleibt.forEach(e=>gRnGrp(e.roh).forEach(r=>bleibt.add(r)));
    pl.grpWeg=pl.G.grp.filter(g=>{const m=gCd(g,'abc-gruppe')[0];return m&&!pl.namen.includes(m)&&!bleibt.has(g.resourceName)});
    // Bruchstücke eines Gruppennamens mit Komma sind nie eigene Gruppen: weg damit, auch ohne Kennung und auch wenn noch jemand darin steht (Kontakte bleiben)
    const K=window.KB_GRUPPEN,nm=g=>gCd(g,'abc-gruppe')[0]||abTxt(g.name),kn=new Set([...pl.namen,...(S.kats||[])].map(n=>n.toLowerCase())),in_=new Map();pl.grpBruch=[];if(!K)return;
    pl.G.kontakte.forEach(e=>gRnGrp(e.roh).forEach(r=>{if(!in_.has(r))in_.set(r,[]);in_.get(r).push(e)}));
    pl.namen.filter(n=>/[;,]/.test(n)).forEach(n=>{const t=K.stuecke(n).map(x=>x.toLowerCase()),l=pl.G.grp.filter(g=>!kn.has(nm(g).toLowerCase())&&t.includes(nm(g).toLowerCase())),br=l.filter(g=>K.bruch(nm(g)));if(!br.length)return;
      const drin=new Set(br.flatMap(g=>(in_.get(g.resourceName)||[]).map(e=>e.rid)));
      // Ein Stück ohne offene Klammer („Handwerk“) könnte ein eigenes Label der Person sein: nur mit denselben Kontakten wie die Bruchstücke
      l.forEach(g=>{const m=in_.get(g.resourceName)||[];if(!pl.grpBruch.includes(g)&&(br.includes(g)||(gCd(g,'abc-gruppe').length?m.every(e=>e.ids.length||drin.has(e.rid)):m.length&&m.every(e=>drin.has(e.rid)))))pl.grpBruch.push(g)})});
    const b=new Set(pl.grpBruch.map(g=>g.resourceName));pl.grpWeg=pl.grpWeg.filter(g=>!b.has(g.resourceName));
    // Kontakte darin zuerst schreiben, dann die Bruchstücke löschen: so räumt auch eine später abbrechende Übertragung auf
    const h=x=>gRnGrp(x.e.roh).some(r=>b.has(r));pl.bruchN=pl.upd.filter(h).length;pl.upd=[...pl.upd.filter(h),...pl.upd.filter(x=>!h(x))]},
  von:(e,id,pl)=>gVon(e.roh,pl),
  async tun(pl,o,R){const fehl=(k,e)=>abFehler(R,k,e);
    for(const n of pl.grpNeu){try{const g=await gRuf('POST','contactGroups',{contactGroup:{name:n,clientData:[{key:'abc-gruppe',value:n}]},readGroupFields:'name,groupType,clientData'},true);pl.lab.set(n,g);pl.nameOf.set(g.resourceName,n);R.grp++}catch(e){if(e.status!==400&&e.status!==409)throw e;R.fehl.push({grp:n,t:e.message.slice(0,160)})}}
    for(const g of pl.grpName)await gRuf('PUT',g.resourceName,{contactGroup:{resourceName:g.resourceName,etag:g.etag,name:gCd(g,'abc-gruppe')[0],clientData:g.clientData},updateGroupFields:'name'});
    const setzFoto=async(k,p)=>{try{const r=k.bild?await gRuf('PATCH',p.resourceName+':updateContactPhoto',{photoBytes:k.bild,personFields:'metadata'}):gFotoFehlt(p)?{}:await gRuf('DELETE',p.resourceName+':deleteContactPhoto?personFields=metadata');if(r.person)Object.assign(p,{etag:r.person.etag,metadata:r.person.metadata});R.foto++}catch(e){if(e.status!==400&&e.status!==404)throw e;fehl(k,e)}};
    // Bild zuerst: es ändert die Fassung des Kontakts, die beim Schreiben genannt werden muss
    for(const x of pl.foto){await setzFoto(x.k,x.e.roh);o.schritt(1)}
    const labWeg=async g=>{try{await gRuf('DELETE',g.resourceName+'?deleteContacts=false')}catch(e){if(e.status!==404)throw e}};
    const bruchWeg=async()=>{for(const g of pl.grpBruch.splice(0)){await labWeg(g);R.lab=(R.lab||0)+1}};if(!pl.bruchN)await bruchWeg();
    for(const s of [...abTeile(pl.upd.slice(0,pl.bruchN),G_PAKET),null,...abTeile(pl.upd.slice(pl.bruchN),G_PAKET)]){if(!s){await bruchWeg();continue}await gPaket(s,async l=>{const m={};l.forEach(x=>{const b=gKoerper(x,pl);m[b.resourceName]=b});
        const r=await gRuf('POST','people:batchUpdateContacts',{contacts:m,updateMask:G_MASKE,readMask:G_MASKE+',metadata',sources:['READ_SOURCE_TYPE_CONTACT']});
        l.forEach(x=>gDanach(()=>{const a=(r.updateResult||{})[x.e.rid];if(a&&a.person)abZurueck('g',x,gVon(a.person,pl))}));R.upd+=l.length;gFrischSet(l.map(x=>x.e.rid))},fehl,o.versuch>1);o.schritt(s.length)}
    const mitBild=[];
    for(const s of abTeile(pl.neu,G_PAKET)){await gPaket(s,async l=>{const r=await gRuf('POST','people:batchCreateContacts',{contacts:l.map(x=>({contactPerson:gKoerper(x,pl)})),readMask:G_MASKE+',metadata',sources:['READ_SOURCE_TYPE_CONTACT']},true);
        const by=new Map(l.map(x=>[x.k.id,x]));(r.createdPeople||[]).forEach(y=>{const p=y.person,x=p&&by.get(gCd(p,'abc-id')[0]);if(!x)return;gDanach(()=>abZurueck('g',x,gVon(p,pl)));gFrischSet([p.resourceName]);if(x.k.bild)mitBild.push([x.k,p])});R.neu+=l.length},fehl,o.versuch>1);o.schritt(s.length)}
    for(let i=0;i<mitBild.length;i++){abSagt('Bilder werden übertragen: '+(i+1)+' von '+mitBild.length);await setzFoto(...mitBild[i])}
    if(o.loeschen)await this.weg(pl.del,R);
    if(o.loeschen||!pl.del.length)for(const g of pl.grpWeg)await labWeg(g)},
  async weg(l,R){for(const s of abTeile(l,500)){await gRuf('POST','people:batchDeleteContacts',{resourceNames:s.map(e=>e.rid)});R.del+=s.length;gFrischSet(s.map(e=>e.rid))}},
  // Beim Trennen: Kontakte, die vorher schon da waren, bleiben. Nur Kennung und Gruppen der App gehen wieder ab
  async loesen(l,R){const eig=new Set(this.labels||[]);for(const s of abTeile(l,200))await gPaket(s.map(e=>({k:{id:e.id},e})),async t=>{const m={};t.forEach(({e})=>{const p=e.roh;m[e.rid]={resourceName:e.rid,etag:p.etag,metadata:{sources:((p.metadata||{}).sources||[]).filter(q=>q.type==='CONTACT').map(q=>({type:q.type,id:q.id,etag:q.etag}))},
      clientData:(p.clientData||[]).filter(c=>!/^abc-/.test(c.key)).map(c=>({key:c.key,value:c.value})),memberships:gRnGrp(p).filter(g=>!eig.has(g)).map(g=>({contactGroupMembership:{contactGroupResourceName:g}}))}});
    await gRuf('POST','people:batchUpdateContacts',{contacts:m,updateMask:'clientData,memberships',readMask:'names',sources:['READ_SOURCE_TYPE_CONTACT']})},(k,e)=>abFehler(R,k,e))},
  async aufraeumen(pl,weg){const w=new Set(weg.map(e=>e.rid)),inn=new Set();pl.G.kontakte.forEach(e=>{if(!w.has(e.rid))gRnGrp(e.roh).forEach(r=>inn.add(r))});for(const g of pl.G.grp)if(gCd(g,'abc-gruppe').length&&!inn.has(g.resourceName))await gRuf('DELETE',g.resourceName+'?deleteContacts=false');try{localStorage.removeItem(G_FRISCH)}catch(e){}}};

/* ---------- Dienst Outlook (Microsoft Graph, Anmeldung in store.js) ---------- */
const O_API='https://graph.microsoft.com/v1.0',O_STUECKE=6,O_PROPS=['abcId','abcBild',...Array.from({length:O_STUECKE},(_,i)=>'abcStand'+i)];
const O_ABFRAGE='$select=id,'+O_FELDER.join(',')+'&$expand=singleValueExtendedProperties($filter='+encodeURIComponent(O_PROPS.map(n=>"id eq '"+O_PROP(n)+"'").join(' or '))+')';
const oFehler=(m,code,status)=>Object.assign(new Error(m),{code,status});
async function oRuf(method,pfad,body,einmalig,typ){for(let n=0;;n++){const tk=await KBS.auth.kontakte(true);let r;
    try{r=await fetch(/^https:/.test(pfad)?pfad:O_API+pfad,{method,headers:Object.assign({Authorization:'Bearer '+tk},body?{'Content-Type':typ||'application/json'}:{}),body:body?(typ?body:JSON.stringify(body)):undefined})}
    catch(e){if(einmalig||n>=2)throw oFehler('Keine Verbindung zu Microsoft','netz');await abWart(1500*(n+1));continue}
    if(r.ok){const t=await r.text();return t?JSON.parse(t):{}}
    let m='';try{m=((await r.json()).error||{}).message||''}catch(e){}
    if((r.status===429||r.status>=500&&!einmalig)&&n<6){await abWart((+r.headers.get('Retry-After')||4*2**n)*1000);continue}
    if(r.status===401||r.status===403)throw oFehler('Microsoft braucht noch einmal deine Zustimmung für die Kontakte','anmelden',r.status);
    throw oFehler('Microsoft meldet: '+(m||r.status),'microsoft',r.status)}}
// Vier Aufrufe zugleich, mehr lässt Microsoft je Postfach nicht zu. Gedrosselte kommen noch einmal
async function oPaket(l,mach,fertig,fehl,einmalig){for(const s of abTeile(l,4)){let rest=s;
    for(let n=0;rest.length;n++){const r=await oRuf('POST','/$batch',{requests:rest.map((x,i)=>Object.assign({id:String(i)},mach(x)))},einmalig);const wieder=[];let w=0;
      (r.responses||[]).forEach(a=>{const x=rest[+a.id];if(a.status<300)fertig(x,a.body||{});else if((a.status===429||a.status>=500&&!einmalig)&&n<6){wieder.push(x);w=Math.max(w,+((a.headers||{})['Retry-After'])||4*2**n)}else fehl(x,oFehler('Microsoft meldet: '+(((a.body||{}).error||{}).message||a.status),'microsoft',a.status))});
      rest=wieder;if(w)await abWart(w*1000)}}}
const oProps=c=>Object.fromEntries((c.singleValueExtendedProperties||[]).map(p=>[(p.id||'').split(' Name ')[1],p.value]));
const oGekuerzt=c=>{const t=c.personalNotes||'';return t.length>=250&&t.length<=260&&!t.includes(O_ENDE)};
function oKoerper(x){const c=abZuOutlook(x.W,x.k.id),e=x.e&&x.e.roh,m=abPacken(x,x.k.id),st=abStuecke(m['abc-stand']);
  c.categories=[...new Set([...(e&&e.categories||[]).filter(g=>!x.kennt.has(abTxt(g))),...c.categories])]; // eigene Farbkategorien der Person bleiben
  if(!e)Object.keys(c).forEach(k=>{if(c[k]===null||Array.isArray(c[k])&&!c[k].length)delete c[k]});else O_ADR.forEach(k=>{if(!c[k])c[k]={street:'',city:'',state:'',postalCode:'',countryOrRegion:''}});
  c.singleValueExtendedProperties=[['abcId',m['abc-id']],['abcBild',m['abc-bild']||'-'],...Array.from({length:O_STUECKE},(_,i)=>['abcStand'+i,st[i]||'-'])].filter(([n,v])=>e||v!=='-').map(([n,value])=>({id:O_PROP(n),value}));return c}
const AB_O={name:'Outlook-Kontakte',kurz:'Outlook',
  eingerichtet:()=>!!abCfg('o').an,bereit:()=>!!KBS&&!!KBS.auth&&KBS.auth.kontakteDa(),
  zugang(zweck,still){if(still)return;try{sessionStorage.setItem('kb-ms-weg',JSON.stringify({zweck}))}catch(e){}return KBS.auth.kontakte(false)},
  link:()=>'https://outlook.live.com/people/',
  async lesen(){const l=[];let u='/me/contacts?$top=100&'+O_ABFRAGE;while(u){const r=await oRuf('GET',u);l.push(...(r.value||[]));u=r['@odata.nextLink']||'';abSagt(l.length+' Kontakte gelesen')}
    for(let i=0;i<l.length;i++)if(oGekuerzt(l[i]))l[i]=await oRuf('GET','/me/contacts/'+encodeURIComponent(l[i].id)+'?'+O_ABFRAGE);
    return {kontakte:l.map(c=>{const p=oProps(c),ok=v=>v&&v!=='-'?v:'';let st='';for(let i=0;i<O_STUECKE;i++)st+=ok(p['abcStand'+i]);
      // Geht die unsichtbare Kennung verloren (z. B. über ein Telefon neu angelegt), steht sie noch als Zeile in der Notiz
      const id=ok(p.abcId)||(oNotiz(c.personalNotes).zeilen.find(z=>z.kenn)||{}).kenn;
      return {rid:c.id,roh:c,ids:id&&/^[PFO]-/.test(id)?[id]:[],stand:st,bildH:ok(p.abcBild),name:[c.givenName,c.surname].filter(Boolean).join(' ')||c.companyName||''}})}},
  gruppen(pl){pl.kennt=new Set(pl.namen)},
  von:(e,id,pl,k)=>abVonOutlook(e.roh,id,pl.kennt,k&&oBlock(k.a,id)),
  async tun(pl,o,R){const fehl=(x,e)=>abFehler(R,x.k,e),foto=pl.foto.map(x=>[x,x.e.rid]);[...pl.neu,...pl.upd].forEach(x=>{x.kennt=pl.kennt});
    const zur=(x,c)=>abZurueck('o',x,abVonOutlook(c,x.k.id,pl.kennt,oBlock(x.k.a,x.k.id))),kopf={'Content-Type':'application/json'};
    await oPaket(pl.upd,x=>({method:'PATCH',url:'/me/contacts/'+encodeURIComponent(x.e.rid),headers:kopf,body:oKoerper(x)}),(x,c)=>{zur(x,c);R.upd++;o.schritt(1)},fehl);
    await oPaket(pl.neu,x=>({method:'POST',url:'/me/contacts',headers:kopf,body:oKoerper(x)}),(x,c)=>{zur(x,c);R.neu++;if(x.k.bild&&c.id)foto.push([x,c.id]);o.schritt(1)},fehl,true);
    for(let i=0;i<foto.length;i++){const [x,rid]=foto[i];if(!x.k.bild)continue;abSagt('Bilder werden übertragen: '+(i+1)+' von '+foto.length);const E=Object.assign({},abEcho('o',x.k.id)||{});
      try{await oRuf('PUT','/me/contacts/'+encodeURIComponent(rid)+'/photo/$value',new Blob([Uint8Array.from(atob(x.k.bild),c=>c.charCodeAt(0))]),false,'image/jpeg');R.foto++;delete E.b}catch(e){if(e.code==='anmelden'||e.code==='netz')throw e;fehl(x,Object.assign(e,{message:'Bild nicht übertragen. '+e.message}));E.b=Date.now()}abEchoSet('o',x.k.id,E)}
    if(o.loeschen)await this.weg(pl.del,R)},
  async weg(l,R){await oPaket(l,e=>({method:'DELETE',url:'/me/contacts/'+encodeURIComponent(e.rid)}),()=>{R.del++},(e,f)=>{if(f.status!==404)throw f})},
  async aufraeumen(){}};
const AB_DIENST={g:AB_G,o:AB_O};

/* ---------- Ausführen ---------- */
function abSagt(t){AL.text=t;const e=document.getElementById('abStatus');if(e)e.textContent=t}
const abZahl=(n,a,b)=>n+' '+(n===1?a:b);
const abKurzBericht=r=>[r.neu&&r.neu+' neu angelegt',r.verb&&r.verb+' verknüpft',r.upd-(r.verb||0)>0&&r.upd-(r.verb||0)+' aktualisiert',r.del&&r.del+' entfernt',r.lab&&abZahl(r.lab,'zerrissenes Label','zerrissene Labels')+' bei Google entfernt',r.off&&abZahl(r.off,'Vorschlag','Vorschläge')+' im Eingang',r.hol&&abZahl(r.hol,'neuer Kontakt','neue Kontakte')+' im Eingang'].filter(Boolean).join(' · ')||'alles aktuell';
async function abLauf(ds,fn){if(AL.an)return;AL.an=ds;delete AL.f[ds];abLokSet(ds,{fehler:null});render();
  try{return await fn()}catch(e){AL.f[ds]={t:e.message,code:e.code||'',am:Date.now()};abLokSet(ds,{fehler:AL.f[ds]});if(!e.code)console.error(e);else if(e.code==='anmelden')abLokSet(ds,{hand:true})}finally{AL.an='';AL.text='';if(!document.querySelector('.scrim')&&!/^(INPUT|TEXTAREA)$/.test((document.activeElement||{}).tagName||''))render()}}
/* Eine lange Übertragung wird am Telefon leicht unterbrochen: Bildschirm aus, andere App, Funkloch. Darum gilt der Dienst ab dem ersten Schreiben
   als verbunden (mitten = noch nicht fertig), Störungen wiederholt die App selbst, und beim nächsten Öffnen macht sie dort weiter.
   Ging bei einer Störung doch etwas doppelt hinaus, entfernt der nächste Vergleich das Überzählige (e.art 'doppelt'). */
const abStoerung=e=>e.code==='netz'||e.code==='viel'||e.status===429||e.status>=500;
const abSichtbar=async()=>{while(document.hidden)await new Promise(r=>setTimeout(r,500))};
async function abAusfuehren(pl,o){const ds=pl.ds,sum={};let wach=null;const wache=async()=>{try{if(!document.hidden)wach=await navigator.wakeLock.request('screen')}catch(e){}};
  const setz=m=>{const c=Object.assign({},abCfg(ds),{an:true,erst:abCfg(ds).erst||T});if(m)c.mitten=m;else delete c.mitten;S['abg'+ds]=c};
  setz({n:0,ges:pl.neu.length+pl.upd.length});abLokSet(ds,{lauf:Date.now(),hand:false});save();wache();document.addEventListener('visibilitychange',wache);
  try{for(let v=0;;v++){try{
      if(!pl){pl=await abPlanen(ds);o=Object.assign({},o,{loeschen:o.loeschen&&!abVielWeg(pl),nurDort:false})}
      const r=await abRunde(pl,Object.assign({},o,{versuch:v}));Object.keys(sum).forEach(k=>{r[k]=(r[k]||0)+sum[k]});setz(null);abLokSet(ds,{lauf:0});save();return r}
    catch(e){const R=e.R||{};['neu','upd','del','lab'].forEach(k=>{sum[k]=(sum[k]||0)+(R[k]||0)});const fertig=(sum.neu||0)+(sum.upd||0),ges=Math.max(fertig,abCfg(ds).mitten?abCfg(ds).mitten.ges:0);setz({n:fertig,ges});
      if(!abStoerung(e)||v>=5){if(!abStoerung(e)&&e.code!=='anmelden')abLokSet(ds,{lauf:0});log('Abgleich mit '+AB_DIENST[ds].name+' unterbrochen nach '+fertig+' von '+ges+': '+e.message);save();throw e}
      save();pl=null;abSagt('Kurz unterbrochen, es geht gleich weiter ('+fertig+' von '+ges+' übertragen)');await abWart(5000*2**v);await abSichtbar()}}}
  finally{document.removeEventListener('visibilitychange',wache);if(wach)wach.release().catch(()=>{})}}
async function abRunde(pl,o){const ds=pl.ds,R={neu:0,upd:0,del:0,foto:0,grp:0,fehl:[]};let n=0;
  // Vorschläge zuerst sichern: bricht das Schreiben ab, ist keine Änderung von dort verloren
  let neuE=0;amStueck(()=>pl.off.forEach(x=>{if(anyObj(x.k.id))neuE+=abInEingang(ds,x.k.id,x.off,x.e.neuVerb)}));
  if(o.nurDort){abIgnSet([...abIgn(),...pl.imp.filter(x=>!x.gl.length).map(x=>abKurz(x.e.rid))]);pl.imp=pl.imp.filter(x=>x.gl.length)}
  const geholt=abHolen(pl),ges=pl.neu.length+pl.upd.length+pl.foto.length;
  o.schritt=x=>{n+=x;abSagt(n+' von '+ges+' übertragen')};if(ges)o.schritt(0);
  try{await AB_DIENST[ds].tun(pl,o,R)}catch(e){e.R=R;throw e}
  if(o.loeschen)pl.del.forEach(e=>{if(!pl.soll.some(k=>k.id===e.id))abEchoSet(ds,e.id,null)});
  const res={neu:R.neu,upd:R.upd,del:R.del,lab:R.lab||0,off:neuE,hol:geholt,verb:pl.verb.length,halt:pl.halt.size,ign:abIgn().size,verl:pl.verl,fehl:R.fehl.slice(0,40),bleibt:pl.bleibt.slice(0,40).map(e=>({n:e.name||e.id,art:e.art,u:AB_DIENST[ds].link(e)})),wart:o.loeschen?0:pl.del.length};
  S['abg'+ds]=Object.assign({},abCfg(ds),{an:true,sig:pl.sig,last:new Date().toISOString(),erst:abCfg(ds).erst||T,n:pl.soll.length,res});
  AL.plan=null;abLokSet(ds,{hand:false}); // sig vom Zeitpunkt des Vergleichs: inzwischen Geändertes kommt beim nächsten Mal dran
  if(R.neu||R.upd||R.del||R.lab||neuE||geholt||R.fehl.length||!o.auto)log('Abgleich mit '+AB_DIENST[ds].name+(o.auto?' (automatisch)':'')+': '+abKurzBericht(res)+(pl.verl?', '+abZahl(pl.verl,'verlorene Angabe','verlorene Angaben')+' wiederhergestellt':'')+(R.fehl.length?', '+R.fehl.length+' nicht übertragen':''));
  save();
  // Kontakte, die nichts Neues brachten, gleich verknüpfen
  if(pl.zu&&!o.zwei){const r2=await abRunde(await abPlanen(ds),Object.assign({},o,{zwei:true,nurDort:false}));['neu','upd','verb','del','lab','off','hol','verl'].forEach(k=>{r2[k]=(r2[k]||0)+(res[k]||0)});r2.fehl=[...res.fehl,...r2.fehl].slice(0,40);save();return r2}
  return res}
const abAuto=ds=>abLauf(ds,async()=>{const pl=await abPlanen(ds);await abAusfuehren(pl,{auto:true,loeschen:!abVielWeg(pl)})});

/* ---------- Wann läuft es von allein? Nur solange die App offen ist ---------- */
function abFaellig(ds){const c=abCfg(ds);if(!abKern()||!AB_DIENST[ds].eingerichtet()||!c.erst||!abLok(ds).auto)return false;return !c.last||Date.now()-new Date(c.last)>3*36e5||abSig(ds)!==c.sig}
const abFrei=()=>!AL.an&&KBS.hooks.ruhig()&&!KBS.pending&&!KBS.busy&&!KBS.streit.size&&navigator.onLine!==false;
let abEingabe=Date.now(),abTimer=null;
async function abPruefen(start){if(!abKern()||!abFrei())return;
  for(const ds of Object.keys(AB_DIENST)){const f=AL.f[ds],l=abLok(ds);if(!l.auto||l.hand||f&&Date.now()-f.am<30*60e3||!abFrei()||!abFaellig(ds))continue;
    if(AB_DIENST[ds].bereit()){await abAuto(ds);continue}
    // Neuer Google-Zugang geht nur über eine kurze Weiterleitung: beim Öffnen der App oder wenn gerade niemand etwas tut, höchstens einmal je Stunde
    if(ds!=='g'||Date.now()-(l.versuch||0)<60*60e3||!(start||Date.now()-abEingabe>10*60e3))continue;
    abLokSet(ds,{versuch:Date.now()});AB_G.zugang('auto',true);return}}
// Eine unterbrochene Übertragung dieses Geräts fortsetzen; ist die App gerade beschäftigt, etwas später
function abWeiter(){const d=Object.keys(AB_DIENST).find(d=>abLok(d).lauf&&abCfg(d).mitten);if(!d||AL.an)return false;
  if(!AB_DIENST[d].bereit())toast('Der Abgleich mit '+AB_DIENST[d].name+' ist noch nicht fertig: Einstellungen › Konten');else if(abFrei())abAuto(d);else setTimeout(abWeiter,window.KB_TEST_TOKEN?300:5000);return true}
function abStart(){if(!abKern())return;['pointerdown','keydown','scroll'].forEach(e=>document.addEventListener(e,()=>{abEingabe=Date.now()},{passive:true,capture:true}));
  const _aw=KBS.afterWrite;KBS.afterWrite=function(){if(_aw)_aw.apply(this,arguments);clearTimeout(abTimer);abTimer=setTimeout(()=>abPruefen(false),window.KB_TEST_TOKEN?300:20e3)};
  setInterval(()=>abPruefen(false),5*60e3);
  const zeigKonten=()=>{U.view='einstellungen';U.stab='konten'};
  let m=null;try{m=JSON.parse(sessionStorage.getItem('kb-ms-weg'));sessionStorage.removeItem('kb-ms-weg')}catch(e){}
  if(m){zeigKonten();setTimeout(()=>KBS.auth.kontakte(true).then(()=>abVorschau('o'),e=>{AL.f.o={t:e.code==='netz'?e.message:'Microsoft hat die Zustimmung nicht erteilt',code:e.code||'anmelden',am:Date.now()};render()}),0);return}
  const r=GG&&GG.rueck;if(!r||!/^abgleich-/.test(r.zweck||'')){setTimeout(()=>{if(/[?&]hinweis=/.test(location.search))return;abWeiter()||abPruefen(true)},window.KB_TEST_TOKEN?600:2500);return}
  const a=r.ansicht||{};if(r.zweck==='abgleich-auto'){if(a.view)U.view=a.view;U.kmode=a.kmode||U.kmode;U.sel=a.sel||null;U.stab=a.stab||U.stab;
    if(AB_G.bereit())setTimeout(()=>abAuto('g'),0);else{abLokSet('g',{hand:true});setTimeout(()=>toast('Google braucht eine neue Anmeldung: Einstellungen › Konten'),800)}return}
  zeigKonten();if(AB_G.bereit()){abLokSet('g',{hand:false});setTimeout(()=>abVorschau('g'),0)}else AL.f.g={t:G_FEHLER[r.fehler]||'Google hat die Anmeldung nicht abgeschlossen ('+r.fehler+')',code:'anmelden',am:Date.now()}}
const G_FEHLER={access_denied:'Die Anmeldung bei Google wurde abgebrochen',recht_fehlt:'Bitte bei Google das Häkchen für die Kontakte setzen und noch einmal verbinden',client_user_mismatch:'Dieses Google-Konto passt nicht zum eingerichteten Zugang. Bitte mit dem Konto anmelden, das ihn angelegt hat'};

/* ---------- Verwaltung unter Einstellungen › Konten ---------- */
const abZeit=iso=>new Date(iso).toLocaleString('de-DE',{day:'2-digit',month:'2-digit',year:'numeric',hour:'2-digit',minute:'2-digit'});
const abLink=(h,t)=>`<a href="${h}" target="_blank" rel="noopener noreferrer">${t}</a>`;
function abPanel(ds){const A=AB_DIENST[ds],c=abCfg(ds),l=abLok(ds),r=c.res||{},f=AL.f[ds]||l.fehler,an=AL.an===ds,mt=!an&&c.mitten,sperr=AL.an?'disabled':'',d=`data-ds="${ds}"`;
  const kopf=(chip,k)=>`<div class="panel" id="abPanel-${ds}"><div class="panel-h"><h3>${A.name}</h3><span class="chip ${k}">${chip}</span></div>`;
  const fehl=f&&!an?`<div class="row" id="abFehler-${ds}"><div class="grow"><div class="t" style="white-space:normal">${esc(f.t)}</div><div class="s">In ABC Kontakte ist nichts verloren. Ein neuer Abgleich macht dort weiter, wo dieser aufgehört hat.</div></div>${f.code==='api'?abLink('https://console.cloud.google.com/apis/library/people.googleapis.com','Bei Google einschalten'):''}</div>`:'';
  if(!c.an)return kopf('nicht verbunden','')+`<div class="s">${ds==='g'?'Hält eure Kontakte auch in Google Kontakte aktuell, zum Beispiel für ein Android-Telefon oder Gmail.':'Hält eure Kontakte auch in Outlook aktuell, im Microsoft-Konto, mit dem du angemeldet bist.'} Personen, Haushalte, Organisationen und Gruppen gehen hin, Änderungen von dort kommen als Vorschlag in den Eingang. ${ds==='g'?'Kontakte, die dort schon liegen, werden verknüpft oder im Eingang vorgeschlagen.':'Kontakte, die dort schon liegen, bleiben unberührt.'}</div>${fehl}
    <div class="toolbar end">${abKern()?`<button class="btn primary" data-act="abEin" ${d}>${ds==='g'?'Google verbinden …':'Outlook verbinden …'}</button>`:`<span class="s muted">${REAL?'Nur im Konto der Eltern möglich.':'Geht erst mit eurer eigenen Mappe, nicht mit den Beispieldaten.'}</span>`}</div></div>`;
  const neu=l.hand&&l.auto,feh=(r.fehl||[]).length,bl=(r.bleibt||[]).length,off=S.vorg.filter(v=>v.status==='offen'&&v.sync&&v.sync.d===ds).length,neuG=ds==='g'?S.vorg.filter(v=>v.status==='offen'&&v.gvon).length:0;
  return kopf(an?'läuft':mt?'noch nicht fertig':f?'Fehler':neu?'neu anmelden':c.last?'verbunden':'noch kein Abgleich',an?'gold':mt?'gold':f||neu?'bad':c.last?'ok':'gold')+`<div class="rows">
   ${an?`<div class="row"><div class="grow"><div class="t" id="abStatus" role="status">${esc(AL.text||'Kontakte werden gelesen')}</div><div class="s">Bitte die App so lange offen lassen. Der Bildschirm bleibt dafür an.</div></div></div>`:''}${fehl}
   ${mt?`<div class="row" id="abMitten-${ds}"><div class="grow"><div class="t" style="white-space:normal">Übertragung unterbrochen</div><div class="s">${mt.n} von ${mt.ges} Kontakten sind schon dort. „Weiter übertragen“ holt den Rest nach, nichts entsteht doppelt.</div></div></div>`:''}
   <div class="row"><div class="grow"><div class="t">${c.last?'Letzter Abgleich':'Noch nicht abgeglichen'}</div>${c.last?`<div class="s">${abZeit(c.last)}</div><div class="s">${abKurzBericht(r).split(' · ').map(x=>'<span>'+x+'</span>').join(' · ')}</div>${r.verl?`<div class="s">${abZahl(r.verl,'unterwegs verlorene Angabe','unterwegs verlorene Angaben')} automatisch wiederhergestellt</div>`:''}`:'<div class="s">Vor dem ersten Schreiben zeigt die App, was passieren wird.</div>'}</div><button class="btn primary" data-act="abJetzt" ${d} ${sperr}>${mt?'Weiter übertragen':'Jetzt abgleichen'}</button></div>
   ${off?`<div class="row"><div class="grow"><div class="t" style="white-space:normal">${abZahl(off,'Kontakt wurde dort geändert','Kontakte wurden dort geändert')}</div><div class="s">Du entscheidest im Eingang. Bis dahin bleibt beides, wie es ist.</div></div><button class="btn sm" data-act="go" data-v="eingang">Zum Eingang</button></div>`:''}
   ${neuG?`<div class="row"><div class="grow"><div class="t" style="white-space:normal">${abZahl(neuG,'Kontakt von Google wartet','Kontakte von Google warten')} im Eingang</div><div class="s">Du entscheidest je Kontakt: neu anlegen, zu einem vorhandenen nehmen oder verwerfen. Bis dahin bleiben sie bei Google unverändert.</div></div><button class="btn sm" data-act="go" data-v="eingang">Zum Eingang</button></div>`:''}
   ${r.ign&&!an?`<div class="row"><div class="grow"><div class="t" style="white-space:normal">${abZahl(r.ign,'Kontakt bleibt','Kontakte bleiben')} nur bei Google</div><div class="s">Beim ersten Abgleich nicht übernommen.</div></div><button class="btn sm" data-act="abNachholen" ${sperr}>In den Eingang holen</button></div>`:''}
   ${r.wart?`<div class="row"><div class="grow"><div class="t" style="white-space:normal">${abZahl(r.wart,'Kontakt wartet','Kontakte warten')} auf dein Ja zum Entfernen</div><div class="s">So viele auf einmal entfernt die App nie von allein. „Jetzt abgleichen“ zeigt sie dir.</div></div></div>`:''}
   ${bl?`<details class="row" style="display:block"><summary>${abZahl(bl,'Kontakt','Kontakte')} dort bitte selbst ansehen</summary>${r.bleibt.map(b=>`<div class="s"><span translate="no">${esc(b.n)}</span>: ${b.art==='eigen'?'in ABC Kontakte gelöscht, lag aber schon vorher bei Google':b.art==='doppelt'?'gibt es dort zweimal, mit unterschiedlichen Angaben':'in ABC Kontakte gelöscht, dort aber geändert'} · ${abLink(esc(b.u),'Ansehen')}</div>`).join('')}</details>`:''}
   ${feh?`<details class="row" style="display:block"><summary>${abZahl(feh,'Eintrag','Einträge')} nicht übertragen</summary>${r.fehl.map(f=>`<div class="s"><span translate="no">${esc(f.grp||ownerName(f.id)||f.id)}</span>: ${esc(f.t)}</div>`).join('')}</details>`:''}
   <label class="row"><div class="grow"><div class="t">Automatisch abgleichen</div><div class="s">Auf diesem Gerät, solange die App offen ist: beim Öffnen, nach Änderungen und alle drei Stunden. Ein Gerät genügt.${ds==='g'?' Beim Öffnen springt die Seite dafür kurz zu Google und zurück.':''}</div></div><input type="checkbox" data-chg="abAutoSet" ${d} ${l.auto?'checked':''} ${c.erst?'':'disabled'} aria-label="Automatisch abgleichen"></label>
   <div class="row"><div class="grow"><div class="t">Zugang</div><div class="s" translate="no">${esc(ds==='g'?(GG&&GG.zugang().email)||'':(KBS.auth.konto&&KBS.auth.konto())||'')}</div></div>${ds==='g'?`<button class="btn sm" data-act="abEin" ${d}>Ändern</button>`:''}<button class="btn sm danger" data-act="abTrennen" ${d} ${sperr}>Trennen …</button></div>
  </div><details class="s muted"><summary>Was wird abgeglichen?</summary><div>Alle Angaben, Gruppen und Bilder. Was ${A.kurz} nicht kennt, steht dort lesbar ${ds==='g'?'in eigenen Feldern':'am Ende der Notiz'} und findet von dort allein ins richtige Feld zurück. Anlässe, Verlauf und Archiv bleiben nur in ABC Kontakte. Einen dort gelöschten Kontakt legt die App wieder an, gelöscht wird in ABC Kontakte.</div>${ds==='g'?'<div>Gleichnamige Kontakte bei Google werden verknüpft, wenn auch Nummer, E-Mail, Adresse oder Geburtstag passen. Sonst fragt der Eingang. Angaben, die nur bei Google stehen, kommen als Vorschlag und bleiben dort erhalten. Kontakte, die schon vorher bei Google lagen, löscht die App dort nie.</div><div>Neue Kontakte bei Google erscheinen im Eingang. Bilder kommen von dort nicht mit.</div><div>Google Kalender zeigt die Ehrentage aus Google Kontakten. Apple Kalender zeigt auch aus einem Google-Konto nur Geburtstage, für die übrigen Tage gibt es die Kalenderdatei unter Ehrentage.</div>':''}</details></div>`}
const abPanels=()=>abPanel('g')+abPanel('o');
// Zeilen unter „Online-Dienste“: die einzigen Dienste, die Daten über Personen bekommen
const abDienste=()=>Object.keys(AB_DIENST).filter(ds=>abCfg(ds).an).map(ds=>`<div class="row"><div class="grow"><div class="t">${AB_DIENST[ds].name}</div><div class="s">Abgleich mit eurem eigenen Konto · übermittelt alle Kontakte mit Notizen und Bildern · verwalten unter Einstellungen › Konten</div></div><span class="chip ok">verbunden</span></div>`).join('');
{const _dp=dienstePanel;dienstePanel=function(){const h=_dp.apply(this,arguments),z=abDienste();return z?h.replace('Daten über Privatpersonen gehen nie hinaus.','Daten über Privatpersonen bekommt nur der Abgleich, den ihr selbst eingerichtet habt.').replace(/<div class="row"><div class="grow"><div class="t">(Microsoft|Google)<\/div>/,m=>z+m):h}}

ACT.abNachholen=()=>{if(!abKern()||AL.an)return;abIgnSet([]);const c=abCfg('g');S.abgg=Object.assign({},c,{res:Object.assign({},c.res,{ign:0})});save();ACT.abJetzt({ds:'g'})};
ACT.abEin=d=>{if(!abKern())return;if(d.ds==='o'){modal('Outlook verbinden',`<div class="s">Microsoft fragt gleich einmal, ob ABC Kontakte auf deine Kontakte zugreifen darf. Danach zeigt die App, was übertragen wird, und schreibt erst nach deinem Ja.</div>`,'<button class="btn" data-act="close">Abbrechen</button><button class="btn primary" data-act="abVerbO">Weiter zu Microsoft</button>');return}
  const z=GG.zugang();if(!z.clientId){KBS.idsDlg(()=>ACT.abEin({ds:'g'}));return}
  modal('Google verbinden',`<div class="s">Google fragt gleich einmal, ob ABC Kontakte auf deine Kontakte zugreifen darf. Danach zeigt die App, was übertragen wird, und schreibt erst nach deinem Ja.</div>
   <div class="form" style="margin-top:8px"><label for="g-mail">Google-Adresse</label><input type="email" id="g-mail" value="${esc(z.email||'')}" autocomplete="off" placeholder="name@gmail.com"></div>
   <details style="margin-top:8px"><summary class="s">Google lässt dich nicht weiter?</summary><div class="howto" style="grid-template-columns:1fr;margin-top:8px">
   <div><span class="step-n">1</span><span>${abLink('https://console.cloud.google.com/apis/library/people.googleapis.com','People API öffnen')} und „Aktivieren“ drücken. Oben muss das Projekt der App gewählt sein.</span></div>
   <div><span class="step-n">2</span><span>${abLink('https://console.cloud.google.com/auth/audience','Zielgruppe öffnen')} und das Google-Konto als Testnutzer eintragen. Bei Testnutzern verlangt Google etwa alle 7 Tage eine neue Anmeldung.</span></div>
   <div><span class="step-n">3</span><span>Die Client-ID der App prüfen: <button class="btn ghost sm" data-act="kbIds">Zugangs-IDs</button></span></div></div></details>`,
   '<button class="btn" data-act="close">Abbrechen</button><button class="btn primary" data-act="abVerbG">Weiter zu Google</button>')};
// Erst die Mappe sichern, dann die Seite verlassen
function abHin(ds,zweck){KBS.flush().then(()=>{if(KBS.error)toast('Erst muss die Mappe gespeichert sein: '+KBS.error);else Promise.resolve(AB_DIENST[ds].zugang(zweck,false)).then(()=>{if(AB_DIENST[ds].bereit()){try{sessionStorage.removeItem('kb-ms-weg')}catch(e){}abVorschau(ds)}},e=>{AL.f[ds]={t:e.message,code:'anmelden',am:Date.now()};render()})})}
ACT.abVerbO=()=>{closeModal();abHin('o','verbinden')};
ACT.abVerbG=()=>{if(!abKern())return;const em=$('#g-mail').value.trim();
  if(!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(em)){toast('Bitte die Google-Adresse eintragen');return}
  const z=GG.zugang();if(KBS.google&&z.email&&z.email.toLowerCase()!==em.toLowerCase()){toast('Eure Mappe liegt in Google Drive. Bitte dasselbe Google-Konto nehmen: '+z.email);return}
  if(z.email&&z.email!==em&&abCfg('g').an){abWeg('g','Google Kontakte: anderes Konto gewählt')}GG.merkeKonto(em);GG.vergiss();closeModal();toast('Weiter zu Google …');abHin('g','verbinden')};
ACT.abJetzt=d=>{const ds=d.ds;if(!abKern()||AL.an)return;if(ds==='g'&&!GG.zugang().clientId){ACT.abEin({ds});return}if(!AB_DIENST[ds].bereit()){abHin(ds,'jetzt');return}abVorschau(ds)};
const abVorschau=ds=>abLauf(ds,async()=>{const A=AB_DIENST[ds],pl=AL.plan=await abPlanen(ds);
  // Schon einmal bestätigt und nichts Ungewöhnliches: gleich ausführen
  if(abCfg(ds).erst&&!abVielWeg(pl)){const r=await abAusfuehren(pl,{loeschen:true});toast(A.name+': '+abKurzBericht(r));return}
  const z=(n,t,s)=>n?`<div class="row"><div class="when num">${n}</div><div class="grow"><div class="t" style="white-space:normal">${t}</div>${s?`<div class="s">${s}</div>`:''}</div></div>`:'';const gl=pl.imp.filter(x=>x.gl.length),nur=pl.imp.filter(x=>!x.gl.length),namen=l=>`<span translate="no">${esc(l.slice(0,12).join(', '))+(l.length>12?' …':'')}</span>`;const zahl=a=>pl.neu.filter(x=>x.k.id[0]===a).length;
  const art=[[zahl('P'),'Person','Personen'],[zahl('F'),'Haushalt','Haushalte'],[zahl('O'),'Organisation','Organisationen']].filter(x=>x[0]).map(x=>abZahl(...x)).join(' · ');
  modal('Vorschau: '+A.name,`<div class="rows" id="abVor">${z(pl.neu.length,pl.neu.length===1?'Kontakt wird dort neu angelegt':'Kontakte werden dort neu angelegt',art)}${z(pl.upd.length-pl.verb.length,pl.upd.length-pl.verb.length===1?'Kontakt wird aktualisiert':'Kontakte werden aktualisiert')}${z(pl.namen.length,pl.namen.length===1?'Gruppe':'Gruppen','Alle übertragenen Kontakte stehen zusätzlich in der Gruppe „ABC Kontakte“')}
    ${z((pl.grpBruch||[]).length,pl.grpBruch&&pl.grpBruch.length===1?'zerrissenes Label wird bei Google entfernt':'zerrissene Labels werden bei Google entfernt',(pl.grpBruch||[]).length?'Die Kontakte darin bleiben: '+namen(pl.grpBruch.map(g=>g.name)):'')}
    ${z(pl.offN,pl.offN===1?'Änderung von dort kommt in den Eingang':'Änderungen von dort kommen in den Eingang')}${z(pl.del.length,pl.del.length===1?'Kontakt wird dort entfernt':'Kontakte werden dort entfernt','Es gibt sie in ABC Kontakte nicht mehr: '+esc(pl.del.slice(0,12).map(e=>e.name).join(', '))+(pl.del.length>12?' …':''))}
 ${z(pl.verb.length,pl.verb.length===1?'Kontakt gibt es dort schon und wird verknüpft':'Kontakte gibt es dort schon und werden verknüpft',pl.verb.length?'Gleicher Name und gleiche Nummer, E-Mail, Adresse oder Geburtstag. Was nur dort steht, bleibt erhalten: '+namen(pl.verb.map(x=>x.e.name)):'')}
    ${z(gl.length,gl.length===1?'Kontakt kommt zur Klärung in den Eingang':'Kontakte kommen zur Klärung in den Eingang',gl.length?'Vielleicht gibt es sie in ABC Kontakte schon. Bis du entscheidest, entsteht bei Google nichts doppelt: '+namen(gl.map(x=>x.e.name)):'')}
    ${nur.length?`<label class="row"><div class="when num">${nur.length}</div><div class="grow"><div class="t" style="white-space:normal">${nur.length===1?'Kontakt gibt es nur bei Google':'Kontakte gibt es nur bei Google'}</div><div class="s">In den Eingang holen und dort je Kontakt entscheiden. Bei Google ändert sich an ihnen nichts.</div></div><input type="checkbox" id="abHol" checked aria-label="In den Eingang holen"></label>`:''}
    ${A.verknuepfen?'':z(pl.fremd,pl.fremd===1?'Kontakt, der dort schon liegt, bleibt unberührt':'Kontakte, die dort schon liegen, bleiben unberührt',pl.namensgleich?(pl.namensgleich===1?'Einer davon heißt wie ein neuer Kontakt und steht dann dort doppelt. Die App löscht den alten nicht.':pl.namensgleich+' davon heißen wie ein neuer Kontakt und stehen dann dort doppelt. Die App löscht die alten nicht.'):'')}</div>`,
   `<button class="btn" data-act="close">Abbrechen</button><button class="btn primary" data-act="abLos" data-ds="${ds}">Jetzt übertragen</button>`)});
ACT.abLos=d=>{const pl=AL.plan,h=$('#abHol'),nurDort=!!h&&!h.checked;closeModal();if(!pl||pl.ds!==d.ds)return;abLauf(d.ds,async()=>{const r=await abAusfuehren(pl,{loeschen:true,nurDort});toast(AB_DIENST[d.ds].name+': '+abKurzBericht(r))})};
CHG.abAutoSet=el=>{const ds=el.dataset.ds;abLokSet(ds,{auto:el.checked,hand:false,versuch:0});log('Automatischer Abgleich mit '+AB_DIENST[ds].name+' auf einem Gerät '+(el.checked?'eingeschaltet':'ausgeschaltet'));save();render()};
/* Trennen: Kontakte dort lassen oder wieder entfernen */
ACT.abTrennen=d=>modal(AB_DIENST[d.ds].name+' trennen',`<div class="s">Danach gleicht die App nicht mehr ab. In ABC Kontakte ändert sich nichts.</div><div class="s" style="margin-top:8px">Die übertragenen Kontakte können dort bleiben oder wieder entfernt werden. Entfernt werden nur Kontakte, die diese App angelegt hat und an denen dort niemand etwas geändert hat.${d.ds==='g'?' Kontakte, die schon vorher bei Google lagen, bleiben.':''}</div>${d.ds==='g'?`<div class="s muted" style="margin-top:8px">Den Zugang selbst nimmst du der App in deinem ${abLink('https://myaccount.google.com/connections','Google-Konto')}.</div>`:''}`,
  `<button class="btn" data-act="close">Abbrechen</button><button class="btn danger" data-act="abTrennenDo" data-ds="${d.ds}" data-weg="1">Trennen und dort entfernen</button><button class="btn primary" data-act="abTrennenDo" data-ds="${d.ds}">Trennen, Kontakte behalten</button>`);
function abWeg(ds,t){for(let i=0;i<8;i++)delete S['abgE'+ds+i];delete S['abg'+ds];if(ds==='g')abIgnSet([]);S.vorg.forEach(v=>{if(v.sync&&v.sync.d===ds){if(v.status==='offen'){v.items=v.items.filter(i=>i.status!=='offen');v.status='erledigt';v.verw=!v.items.length}delete v.sync}});try{localStorage.removeItem('kb-abgleich-'+ds)}catch(e){}AL.plan=null;delete AL.f[ds];log(t);save()}
ACT.abTrennenDo=d=>{const ds=d.ds,A=AB_DIENST[ds];if(!abKern()||AL.an)return;if(!d.weg){closeModal();abWeg(ds,A.name+' getrennt, Kontakte dort behalten');render();toast('Getrennt');return}
  if(!A.bereit()){closeModal();toast('Erst neu anmelden, dann noch einmal „Trennen“ wählen');abHin(ds,'jetzt');return}
  closeModal();abLauf(ds,async()=>{const pl=await abPlanen(ds),R={del:0},alle=[...pl.off.map(x=>x.e),...pl.bleibt],eigen=alle.filter(e=>e.eigen&&!e.neuVerb),weg=[...pl.del,...pl.off.filter(x=>!x.off.length&&!x.e.eigen).map(x=>x.e)],bleibt=pl.bleibt.filter(e=>!e.eigen).length+pl.off.filter(x=>x.off.length&&!x.e.eigen).length;
    await A.weg(weg,R);if(eigen.length){R.fehl=[];A.labels=pl.G.grp.filter(g=>gCd(g,'abc-gruppe').length).map(g=>g.resourceName);await A.loesen(eigen,R)}await A.aufraeumen(pl,[...weg,...eigen]);abWeg(ds,A.name+' getrennt, '+abZahl(weg.length,'Kontakt','Kontakte')+' dort entfernt'+(bleibt?', '+bleibt+' dort geänderte behalten':''));toast('Getrennt, '+abZahl(weg.length,'Kontakt','Kontakte')+' dort entfernt')})};
if(window.KB_TEST_TOKEN||/[?&]test=1\b/.test(location.search))window.KB_TEST_ABGLEICH={soll:abSoll,sig:abSig,vergleich:abVergleich,zuGoogle:abZuGoogle,vonGoogle:abVonGoogle,zuOutlook:abZuOutlook,vonOutlook:abVonOutlook,stand:abStand,standSet:abStandSet,planen:abPlanen,ausf:abAusfuehren,pruefen:abPruefen,AL:()=>AL,zeig:abLabel,frisch:G_FRISCH};
