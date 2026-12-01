/* Kontaktbasis – Oberfläche
 * Arbeitet auf der Excel-Mappe (über store.js) oder im Demo-Modus mit Beispieldaten. */
(function () {
'use strict';
const CFG = window.KB_CONFIG || {};
const { DemoBackend, GraphBackend } = window.KBStore;

/* ---------- Spaltenzuordnung (Schlüssel in der App ↔ Überschrift in der Mappe) ---------- */
const DEF = {
  Familien: [['id','Familien-ID'],['name','Familienname'],['anschrift','Anschrift (Umschlag)'],['eltern','Vornamen Eltern'],['briefanrede','Briefanrede Familie'],['strasse','Straße und Nr.'],['zusatz','Adresszusatz'],['plz','PLZ'],['ort','Ort'],['land','Land'],['email','E-Mail gemeinsam'],['festnetz','Festnetz'],['hochzeitstag','Hochzeitstag'],['kategorie','Kategorie'],['status','Status'],['rundmail','Rundmail erlaubt'],['quelle','Quelle'],['geprueft','Zuletzt geprüft'],['von','bearbeitet von'],['notiz','Notiz']],
  Personen: [['id','Personen-ID'],['famId','Familien-ID'],['rolle','Rolle'],['anrede','Anrede'],['titel','Titel'],['vorname','Vorname'],['nachname','Nachname'],['rufname','Rufname'],['briefanrede','Briefanrede persönlich'],['geburtstag','Geburtstag'],['ehrentage','Weitere Ehrentage'],['email','E-Mail persönlich'],['mobil','Mobil'],['estrasse','Eigene Straße (nur wenn abweichend)'],['eplz','Eigene PLZ'],['eort','Eigener Ort'],['eland','Eigenes Land'],['kategorie','Kategorie'],['status','Status'],['rundmail','Rundmail erlaubt'],['quelle','Quelle'],['geprueft','Zuletzt geprüft'],['von','bearbeitet von'],['notiz','Notiz']],
  'Anlässe': [['id','Anlass-ID'],['tab','Tab-Name (exakt)'],['name','Anlass'],['ebene','Ebene'],['datum','Datum'],['verantwortlich','Verantwortlich'],['status','Status'],['notiz','Notiz']],
  Eingang: [['datum','Eingegangen am'],['gemeldet','Gemeldet von (Gerät/Person)'],['kanal','Kanal'],['text','Rohtext (wie gemeldet)'],['betrifft','Betrifft ID (leer = neu)'],['art','Art'],['feld','Feld'],['wert','Neuer Wert'],['status','Status'],['erledigt','Erledigt am'],['von','bearbeitet von'],['protNr','Protokoll-Nr.']],
  Protokoll: [['nr','Protokoll-Nr.'],['datum','Datum'],['id','ID'],['feld','Feld'],['alt','Alter Wert'],['neu','Neuer Wert'],['grund','Grund / Quelle'],['von','bearbeitet von']],
  TabF: [['id','Familien-ID'],['kanal','Kanal'],['datum','Versendet am'],['rueck','Rückmeldung'],['notiz','Notiz'],['von','bearbeitet von']],
  TabP: [['id','Personen-ID'],['kanal','Kanal'],['datum','Eingeladen am'],['rueck','Rückmeldung'],['notiz','Notiz'],['von','bearbeitet von']]
};
const HDR = {}; Object.keys(DEF).forEach(t => { HDR[t] = Object.fromEntries(DEF[t]); });
const fromRec = (t, rec) => { const o = { _r: rec._r }; DEF[t].forEach(([k, h]) => { o[k] = rec[h] ?? ''; }); return o; };
const toRec = (t, o) => { const r = { _r: o._r }; DEF[t].forEach(([k, h]) => { r[h] = o[k] ?? ''; }); return r; };
const ALLKEYS = t => DEF[t].map(d => d[0]);

/* ---------- Hilfen ---------- */
const z = n => String(n).padStart(2, '0');
const isoOf = d => d.getFullYear() + '-' + z(d.getMonth() + 1) + '-' + z(d.getDate());
const TODAY = new Date(); TODAY.setHours(0, 0, 0, 0);
const T = isoOf(TODAY);
const parse = s => { const [y, m, d] = s.split('-').map(Number); return new Date(y, m - 1, d); };
const fmt = s => { if (!s || !/^\d{4}-\d{2}-\d{2}$/.test(s)) return s || '–'; const [y, m, d] = s.split('-'); return d + '.' + m + '.' + y; };
const toIso = s => { s = (s || '').trim(); if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s; const m = s.match(/^(\d{1,2})\.(\d{1,2})\.(\d{2,4})$/); if (!m) return ''; let y = +m[3]; if (y < 100) y += y > 30 ? 1900 : 2000; return y + '-' + z(m[2]) + '-' + z(m[1]); };
const MON = ['Jan','Feb','Mär','Apr','Mai','Jun','Jul','Aug','Sep','Okt','Nov','Dez'];
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const days = (a, b) => Math.round((b - a) / 864e5);
const isDate = s => /^\d{4}-\d{2}-\d{2}$/.test(s || '');
function nextOcc(iso) { const d = parse(iso); const n = new Date(TODAY.getFullYear(), d.getMonth(), d.getDate()); if (n < TODAY) n.setFullYear(n.getFullYear() + 1); return { date: n, days: days(TODAY, n), years: n.getFullYear() - d.getFullYear() }; }
const $ = s => document.querySelector(s);
const ls = { get(k) { try { return localStorage.getItem(k); } catch (e) { return null; } }, set(k, v) { try { v === null ? localStorage.removeItem(k) : localStorage.setItem(k, v); } catch (e) {} } };
function toast(t, err) { const el = document.createElement('div'); el.className = 'toast' + (err ? ' err' : ''); el.textContent = t; el.setAttribute('role', 'status'); document.body.appendChild(el); setTimeout(() => el.remove(), err ? 6000 : 2600); }

/* ---------- Anmeldung ---------- */
const Auth = {
  app: null, account: null,
  get ready() { return !!CFG.clientId && typeof msal !== 'undefined'; },
  async init() {
    if (!this.ready) return;
    this.app = new msal.PublicClientApplication({ auth: { clientId: CFG.clientId, authority: CFG.authority, redirectUri: location.origin + location.pathname }, cache: { cacheLocation: 'localStorage' } });
    await this.app.initialize();
    const r = await this.app.handleRedirectPromise();
    if (r && r.account) this.app.setActiveAccount(r.account);
    this.account = this.app.getActiveAccount() || this.app.getAllAccounts()[0] || null;
    if (this.account) this.app.setActiveAccount(this.account);
  },
  login() { return this.app.loginRedirect({ scopes: CFG.scopes, prompt: 'select_account' }); },
  logout() { return this.app.logoutRedirect({ account: this.account }); },
  async token() {
    try { return (await this.app.acquireTokenSilent({ scopes: CFG.scopes, account: this.account })).accessToken; }
    catch (e) { if (e instanceof msal.InteractionRequiredAuthError) { await this.app.acquireTokenRedirect({ scopes: CFG.scopes }); } throw e; }
  }
};

/* ---------- Zustand ---------- */
let B = null;                // Backend
let S = { fam: [], per: [], anl: [], teil: [], ein: [], prot: [], lists: {} };
const U = { view: 'start', kmode: 'P', sel: null, q: '', kat: '', aSel: null, user: ls.get('kb-user') || '', loaded: false, error: '' };
const L = k => (S.lists[k] && S.lists[k].length ? S.lists[k] : DEFAULT_LISTS[k] || []);
const DEFAULT_LISTS = { Kategorie: ['Familie','Freunde','Nachbarn','Beruf','Verein','Sonstige'], Status: ['aktiv','inaktiv','verzogen unbekannt','verstorben'], JaNein: ['ja','nein'], Rolle: ['Elternteil','Partner/in','Kind','alleinstehend','weitere Person'], Ebene: ['Familie','Person'], Kanal: ['Post','E-Mail','WhatsApp','persönlich','Telefon'], 'Rückmeldung': ['offen','zugesagt','abgesagt','unzustellbar','keine'], Bearbeiter: ['Elternteil A','Elternteil B','Clara'], Eingangskanal: ['Kurzbefehl','WhatsApp','Mail','mündlich','Post'], Eingangsart: ['Neuer Kontakt','Adresse','E-Mail','Telefon','Ehrentag','Status','Sonstiges'], Eingangsstatus: ['neu','in Prüfung','übernommen','verworfen'] };
const ASTATUS = ['geplant', 'laufend', 'versendet', 'abgeschlossen'];
const ANREDE = ['', 'Frau', 'Herr'];

const P = id => S.per.find(p => p.id === id);
const F = id => S.fam.find(f => f.id === id);
const A = id => S.anl.find(a => a.id === id);
const pname = p => p ? ((p.rufname || p.vorname || '') + ' ' + (p.nachname || '')).trim() : '?';
const fname = f => f ? (f.anschrift || ('Familie ' + f.name)) : '?';
const members = f => f ? S.per.filter(p => p.famId === f.id) : [];
const initials = s => (s || '?').replace(/^Familie\s+/, '').split(/[\s-]+/).filter(Boolean).slice(0, 2).map(w => w[0]).join('').toUpperCase();
const label = (typ, id) => typ === 'F' ? fname(F(id)) : pname(P(id));
const ebTyp = a => a.ebene === 'Person' ? 'P' : 'F';
function postAddr(p) {
  if (p && p.estrasse) return { strasse: p.estrasse, zusatz: '', plz: p.eplz, ort: p.eort, land: p.eland || 'Deutschland' };
  const f = p && F(p.famId); return f ? { strasse: f.strasse, zusatz: f.zusatz, plz: f.plz, ort: f.ort, land: f.land } : null;
}
const addrLine = a => a && a.strasse ? [a.strasse, a.zusatz, [a.plz, a.ort].join(' ').trim()].filter(Boolean).join(', ') : '';
const openEin = () => S.ein.filter(e => e.status === 'neu' || e.status === 'in Prüfung');
const lastReview = () => S.prot.filter(p => p.feld === 'Eingang geprüft' && isDate(p.datum)).map(p => p.datum).sort().pop() || '';

/* ---------- Laden und Speichern ---------- */
async function loadAll() {
  const d = await B.loadAll();
  S.lists = d.Listen || {};
  S.fam = d.Familien.map(r => fromRec('Familien', r));
  S.per = d.Personen.map(r => fromRec('Personen', r));
  S.anl = d['Anlässe'].map(r => fromRec('Anlässe', r));
  S.ein = d.Eingang.map(r => fromRec('Eingang', r));
  S.prot = d.Protokoll.map(r => fromRec('Protokoll', r));
  S.teil = [];
  for (const a of S.anl) {
    if (!a.tab) continue;
    try {
      const rows = await B.readTab(a.tab);
      rows.forEach(r => { const typ = 'Familien-ID' in r ? 'F' : 'P'; S.teil.push(Object.assign(fromRec(typ === 'F' ? 'TabF' : 'TabP', r), { a: a.id, tab: a.tab, typ })); });
    } catch (e) { a._fehlt = true; }
  }
  if (!U.user || !L('Bearbeiter').includes(U.user)) U.user = '';
  U.loaded = true; U.error = '';
}
async function save(t, obj, keys) {
  const rec = toRec(t, obj); const headers = keys.map(k => HDR[t][k]);
  obj._r = await B.writeRecord(t, rec, headers);
}
async function saveTeil(t, keys) {
  const def = t.typ === 'F' ? 'TabF' : 'TabP';
  const rec = toRec(def, t); const headers = keys.map(k => HDR[def][k]);
  t._r = await B.writeTabRow(t.tab, rec, headers);
}
function nextNr(arr, field, pre, w) { const n = Math.max(0, ...arr.map(x => +(String(x[field] || '').match(/(\d+)$/) || [0, 0])[1])); return pre + String(n + 1).padStart(w, '0'); }
async function prot(id, feld, alt, neu, grund) {
  const p = { nr: nextNr(S.prot, 'nr', 'L-', 4), datum: T, id, feld, alt: alt || '', neu: neu || '', grund: grund || 'Bearbeitet in der App', von: U.user };
  S.prot.push(p); await save('Protokoll', p, ALLKEYS('Protokoll')); return p.nr;
}
let busyN = 0;
async function act(label, fn) {
  if (!U.user) { askUser(); return; }
  busyN++; showBusy(label);
  try { await fn(); }
  catch (e) { console.error(e); toast('Speichern fehlgeschlagen: ' + (e.message || e) + '. Die Daten werden neu geladen.', true); try { await loadAll(); } catch (x) {} }
  finally { busyN--; if (!busyN) showBusy(null); render(); }
}
function showBusy(t) { let el = $('.busy'); if (!t) { if (el) el.remove(); return; } if (!el) { el = document.createElement('div'); el.className = 'busy'; document.body.appendChild(el); } el.textContent = t + ' …'; }

/* ---------- Shell ---------- */
const ICON = {
  start: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M3 11l9-7 9 7v9a1 1 0 0 1-1 1h-5v-6h-6v6H4a1 1 0 0 1-1-1z"/></svg>',
  kontakte: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><circle cx="9" cy="8" r="3.5"/><path d="M2.5 20c.8-3.6 3.4-5.5 6.5-5.5s5.7 1.9 6.5 5.5"/><circle cx="17" cy="9" r="2.6"/><path d="M16.5 14.6c2.6.1 4.4 1.8 5 4.4"/></svg>',
  anlaesse: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="5" width="18" height="14" rx="2"/><path d="M3 7l9 6 9-6"/></svg>',
  eingang: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M3 13l2.5-8h13L21 13v6a1 1 0 0 1-1 1H4a1 1 0 0 1-1-1z"/><path d="M3 13h5l1.5 2.5h5L16 13h5"/></svg>',
  verlauf: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="8.5"/><path d="M12 7.5V12l3 2"/></svg>'
};
const VIEWS = [['start', 'Start'], ['kontakte', 'Kontakte'], ['anlaesse', 'Anlässe'], ['eingang', 'Eingang'], ['verlauf', 'Verlauf']];
const ALLVIEWS = VIEWS.concat([['einstellungen', 'Einstellungen']]);
function renderShell() {
  const n = openEin().length;
  const nav = (dot) => VIEWS.map(([k, l]) => `<button data-act="go" data-v="${k}" ${U.view === k ? 'aria-current="page"' : ''}>${ICON[k]}<span>${l}</span>${k === 'eingang' && n ? `<span class="${dot}">${n}</span>` : ''}</button>`).join('');
  $('#nav').innerHTML = nav('count'); $('#tabbar').innerHTML = nav('dot');
  const opts = `<option value="">Wer bist du?</option>` + L('Bearbeiter').map(u => `<option ${u === U.user ? 'selected' : ''}>${esc(u)}</option>`).join('');
  $('#userSel').innerHTML = opts; $('#userSel2').innerHTML = opts;
  $('#topTitle').textContent = (ALLVIEWS.find(v => v[0] === U.view) || [, 'Kontaktbasis'])[1];
  $('#modeLabel').textContent = B && B.kind === 'graph' ? (U.file ? U.file.name : 'Excel-Mappe') : 'Demo mit Beispieldaten';
}
function layout() { $('#app').classList.toggle('mobile', window.innerWidth < 760); }
function render() {
  renderShell();
  if (!U.loaded && U.view !== 'einstellungen') { $('#main').innerHTML = U.error ? `<section class="view"><div class="panel"><h2>Die Mappe konnte nicht geladen werden</h2><div class="muted">${esc(U.error)}</div><div><button class="btn primary" data-act="go" data-v="einstellungen">Einstellungen öffnen</button></div></div></section>` : '<div class="loading">Kontaktbasis wird geladen …</div>'; return; }
  const fn = { start: vStart, kontakte: vKontakte, anlaesse: vAnlaesse, eingang: vEingang, verlauf: vVerlauf, einstellungen: vSettings }[U.view] || vStart;
  $('#main').innerHTML = banner() + fn();
  if (U.view === 'kontakte') fillKList();
}
function banner() {
  if (U.view === 'einstellungen') return '';
  if (B && B.kind === 'demo') return `<div class="view" style="padding-bottom:0"><div class="banner">Demo-Modus mit erfundenen Beispieldaten. Änderungen bleiben in diesem Browser.<button class="btn sm" data-act="go" data-v="einstellungen">Mit der Mappe verbinden</button></div></div>`;
  if (!U.user) return `<div class="view" style="padding-bottom:0"><div class="banner">Bitte oben auswählen, wer du bist. Das steht dann bei jeder Änderung unter „bearbeitet von“.</div></div>`;
  return '';
}

/* ---------- Start ---------- */
function ehrentage(limit) {
  const out = [];
  S.per.filter(p => p.status === 'aktiv' && isDate(p.geburtstag)).forEach(p => { const o = nextOcc(p.geburtstag); out.push({ ...o, typ: 'Geburtstag', name: pname(p), txt: 'wird ' + o.years, ref: p.id }); });
  S.fam.filter(f => f.status !== 'verstorben' && isDate(f.hochzeitstag)).forEach(f => { const o = nextOcc(f.hochzeitstag); out.push({ ...o, typ: 'Hochzeitstag', name: fname(f), txt: o.years + '. Hochzeitstag', ref: f.id }); });
  return out.filter(e => e.days <= limit).sort((a, b) => a.days - b.days);
}
function stand(a) { const t = S.teil.filter(x => x.a === a.id); const c = {}; L('Rückmeldung').forEach(r => c[r] = 0); t.forEach(x => { c[x.rueck || 'offen'] = (c[x.rueck || 'offen'] || 0) + 1; }); return { n: t.length, c }; }
function vStart() {
  const n = openEin().length; const lr = lastReview(); const since = lr ? days(parse(lr), TODAY) : null;
  const eh = ehrentage(45);
  const lauf = S.anl.filter(a => a.status !== 'abgeschlossen');
  const old = [...S.per, ...S.fam].filter(x => x.status === 'aktiv' && (!isDate(x.geprueft) || days(parse(x.geprueft), TODAY) > 365));
  const dstr = TODAY.toLocaleDateString('de-DE', { weekday: 'long', day: 'numeric', month: 'long', year: 'numeric' });
  return `<section class="view">
  <div class="view-head"><div><h1>Hallo${U.user ? ', ' + esc(U.user) : ''}</h1><div class="sub">${dstr}</div></div><div class="spacer"></div>
   <div class="quick"><button class="btn" data-act="capture">Hinweis erfassen</button><button class="btn" data-act="newPerson">Kontakt anlegen</button><button class="btn primary" data-act="newAnlass">Neuer Anlass</button></div></div>
  <div class="grid-start">
   <div class="panel"><div class="panel-h"><h3>Eingang</h3>${since === null || since > 7 ? '<span class="chip gold">Prüfung fällig</span>' : '<span class="chip ok">geprüft</span>'}</div>
     <div style="display:flex;align-items:baseline;gap:10px"><span class="bigline num">${n}</span><span class="muted">offene Hinweise</span></div>
     <div class="s muted">${lr ? 'Letzte wöchentliche Prüfung am ' + fmt(lr) + ' (vor ' + since + ' Tagen)' : 'Noch keine wöchentliche Prüfung vermerkt'}</div>
     <div><button class="btn primary" data-act="go" data-v="eingang">Jetzt prüfen</button></div></div>
   <div class="panel"><div class="panel-h"><h3>Ehrentage</h3><span class="muted" style="font-size:.8rem">nächste 45 Tage</span></div>
     <div class="rows">${eh.length ? eh.map(e => `<div class="row clickable" data-act="openRef" data-id="${e.ref}"><div class="date-tile"><b class="num">${e.date.getDate()}</b><span>${MON[e.date.getMonth()]}</span></div><div class="grow"><div class="t">${esc(e.name)}</div><div class="s">${e.typ} · ${esc(e.txt)}</div></div><span class="chip ${e.days <= 7 ? 'gold' : ''}">${e.days === 0 ? 'heute' : e.days === 1 ? 'morgen' : 'in ' + e.days + ' T.'}</span></div>`).join('') : '<div class="empty">Keine Ehrentage in den nächsten 45 Tagen.</div>'}</div></div>
   <div class="panel"><div class="panel-h"><h3>Laufende Anlässe</h3></div>
     <div class="rows">${lauf.length ? lauf.map(a => { const s = stand(a); const done = s.n - (s.c.offen || 0); return `<div class="row clickable" data-act="openAnlass" data-id="${esc(a.id)}"><div class="grow"><div class="t">${esc(a.name)}</div><div class="s">${fmt(a.datum)} · ${a.ebene === 'Person' ? 'je Person' : 'je Familie'} · ${s.n} Empfänger · ${esc(a.status)}</div><div class="bar" style="margin-top:6px"><i style="width:${s.n ? done / s.n * 100 : 0}%;background:var(--accent)"></i></div></div></div>`; }).join('') : '<div class="empty">Kein Anlass in Arbeit.</div>'}</div></div>
   <div class="panel"><div class="panel-h"><h3>Pflege</h3></div>
     <div class="rows">
      <div class="row"><div class="grow"><div class="t">${old.length} Einträge länger als 12 Monate nicht geprüft</div><div class="s">${old.slice(0, 6).map(x => esc(x.vorname ? pname(x) : fname(x))).join(', ') || 'Alles aktuell'}${old.length > 6 ? ' …' : ''}</div></div>${old.length ? `<button class="btn sm" data-act="openRef" data-id="${old[0].id}">Ansehen</button>` : ''}</div>
      <div class="row"><div class="grow"><div class="t">Monatsbackup</div><div class="s">Am 1. des Monats in OneDrive „Kopie herunterladen“ und als Kontaktbasis_Backup_JJJJ-MM.xlsx an einem zweiten Ort ablegen.</div></div></div>
     </div></div>
  </div></section>`;
}

/* ---------- Kontakte ---------- */
function vKontakte() {
  const sel = U.sel && (U.kmode === 'P' ? P(U.sel) : F(U.sel));
  return `<section class="view">
   <div class="view-head"><div><h1>Kontakte</h1><div class="sub">${S.per.length} Personen in ${S.fam.length} Familien und Haushalten</div></div><div class="spacer"></div>
     <button class="btn primary" data-act="${U.kmode === 'P' ? 'newPerson' : 'newFam'}">${U.kmode === 'P' ? 'Person anlegen' : 'Familie anlegen'}</button></div>
   <div class="split ${sel ? 'has-sel' : ''}">
     <div class="list-wrap" style="display:flex;flex-direction:column;gap:10px;min-width:0">
       <div class="toolbar"><div class="seg" role="group" aria-label="Ansicht"><button data-act="kmode" data-m="P" aria-pressed="${U.kmode === 'P'}">Personen</button><button data-act="kmode" data-m="F" aria-pressed="${U.kmode === 'F'}">Familien</button></div>
         <select id="katFilter" data-chg="kat" aria-label="Kategorie"><option value="">Alle Kategorien</option>${L('Kategorie').map(k => `<option ${U.kat === k ? 'selected' : ''}>${esc(k)}</option>`).join('')}</select></div>
       <input type="search" id="kSearch" placeholder="Name, Ort, E-Mail suchen" value="${esc(U.q)}" data-inp="q">
       <div class="list" id="klist" role="listbox" aria-label="Kontakte"></div>
     </div>
     <div class="detail">${sel ? (U.kmode === 'P' ? personDetail(sel) : famDetail(sel)) : '<div class="panel empty">Wähle einen Kontakt aus.</div>'}</div>
   </div></section>`;
}
function fillKList() {
  const el = $('#klist'); if (!el) return; const q = U.q.toLowerCase();
  let items;
  if (U.kmode === 'P') {
    items = S.per.filter(p => (!U.kat || p.kategorie === U.kat) && (!q || [pname(p), p.vorname, p.email, p.mobil, (F(p.famId) || {}).ort].join(' ').toLowerCase().includes(q)))
      .sort((a, b) => a.nachname.localeCompare(b.nachname, 'de') || a.vorname.localeCompare(b.vorname, 'de'))
      .map(p => { const f = F(p.famId); const o = isDate(p.geburtstag) ? nextOcc(p.geburtstag) : null; return `<div class="item" role="option" data-act="sel" data-id="${esc(p.id)}" aria-selected="${U.sel === p.id}"><div class="avatar">${esc(initials(pname(p)))}</div><div class="grow"><div class="t">${esc(pname(p))}</div><div class="s">${esc(p.eort || (f ? f.ort : ''))} · ${esc(p.kategorie)}</div></div>${p.status !== 'aktiv' ? `<span class="chip bad">${esc(p.status)}</span>` : ''}${o && o.days <= 14 ? `<span class="chip gold">Geb. ${o.days ? 'in ' + o.days + ' T.' : 'heute'}</span>` : ''}</div>`; });
  } else {
    items = S.fam.filter(f => (!U.kat || f.kategorie === U.kat) && (!q || [fname(f), f.name, f.eltern, f.ort, f.email].join(' ').toLowerCase().includes(q)))
      .sort((a, b) => a.name.localeCompare(b.name, 'de'))
      .map(f => `<div class="item" role="option" data-act="sel" data-id="${esc(f.id)}" aria-selected="${U.sel === f.id}"><div class="avatar fam">${esc(initials(f.name))}</div><div class="grow"><div class="t">${esc(fname(f))}</div><div class="s">${esc(f.ort)} · ${esc(f.kategorie)}</div></div>${f.status !== 'aktiv' ? `<span class="chip bad">${esc(f.status)}</span>` : ''}<span class="chip">${members(f).length}</span></div>`);
  }
  el.innerHTML = items.join('') || '<div class="empty">Keine Treffer.</div>';
}
function historyFor(typ, id) {
  let rows = S.teil.filter(t => t.typ === typ && t.id === id).map(t => ({ ...t, via: '' }));
  if (typ === 'P') { const p = P(id); if (p && p.famId) rows = rows.concat(S.teil.filter(t => t.typ === 'F' && t.id === p.famId).map(t => ({ ...t, via: 'über Familie' }))); }
  if (typ === 'F') members(F(id)).forEach(p => { rows = rows.concat(S.teil.filter(t => t.typ === 'P' && t.id === p.id).map(t => ({ ...t, via: pname(p) }))); });
  return rows.map(r => ({ ...r, an: A(r.a) })).filter(r => r.an).sort((a, b) => (b.datum || b.an.datum || '').localeCompare(a.datum || a.an.datum || ''));
}
function rchip(r) { const c = { zugesagt: 'ok', unzustellbar: 'bad', offen: 'gold' }[r] || ''; return `<span class="chip ${c}">${esc(r || 'offen')}</span>`; }
function histPanel(rows) {
  return `<div class="panel"><div class="panel-h"><h3>Anlässe</h3><span class="muted" style="font-size:.8rem">${rows.length} Einträge</span></div>
   <div class="rows">${rows.length ? rows.map(r => `<div class="row clickable" data-act="openAnlass" data-id="${esc(r.a)}"><div class="grow"><div class="t">${esc(r.an.name)}</div><div class="s">${fmt(r.datum || r.an.datum)} · ${esc(r.kanal || '–')}${r.via ? ' · ' + esc(r.via) : ''}</div></div>${rchip(r.rueck)}</div>`).join('') : '<div class="empty">Noch bei keinem Anlass dabei.</div>'}</div></div>`;
}
function personDetail(p) {
  const f = F(p.famId); const o = isDate(p.geburtstag) ? nextOcc(p.geburtstag) : null; const a = postAddr(p);
  const old = !isDate(p.geprueft) || days(parse(p.geprueft), TODAY) > 365;
  return `<button class="btn ghost back" data-act="unsel">‹ Alle Kontakte</button>
  <div class="panel"><div class="detail-head"><div class="avatar">${esc(initials(pname(p)))}</div><div style="flex:1;min-width:0"><h2>${esc([p.anrede, p.titel, p.vorname, p.nachname].filter(Boolean).join(' '))}</h2><div style="display:flex;gap:6px;flex-wrap:wrap;margin-top:4px">${p.kategorie ? `<span class="chip acc">${esc(p.kategorie)}</span>` : ''}${p.rolle ? `<span class="chip">${esc(p.rolle)}</span>` : ''}<span class="chip ${p.status === 'aktiv' ? 'ok' : 'bad'}">${esc(p.status || '–')}</span><span class="mono">${esc(p.id)}</span></div></div>
   <button class="btn" data-act="editPerson" data-id="${esc(p.id)}">Bearbeiten</button></div>
   <dl class="kv"><dt>Rufname</dt><dd>${esc(p.rufname) || '–'}</dd><dt>Briefanrede</dt><dd>${esc(p.briefanrede) || '–'}</dd><dt>E-Mail</dt><dd>${esc(p.email) || '–'}</dd><dt>Mobil</dt><dd class="num">${esc(p.mobil) || '–'}</dd><dt>Rundmail erlaubt</dt><dd>${esc(p.rundmail) || '–'}</dd>
   <dt>Geburtstag</dt><dd>${o ? fmt(p.geburtstag) + ` <span class="chip ${o.days <= 14 ? 'gold' : ''}">wird ${o.years} ${o.days === 0 ? 'heute' : 'in ' + o.days + ' Tagen'}</span>` : esc(p.geburtstag) || '–'}</dd>
   ${p.ehrentage ? `<dt>Weitere Ehrentage</dt><dd>${esc(p.ehrentage)}</dd>` : ''}
   <dt>Postadresse</dt><dd>${esc(addrLine(a)) || '–'}${p.estrasse ? ' <span class="chip">eigene Adresse</span>' : ''}</dd>
   ${p.notiz ? `<dt>Notiz</dt><dd>${esc(p.notiz)}</dd>` : ''}
   <dt>Zuletzt geprüft</dt><dd>${fmt(p.geprueft)} ${old ? '<span class="chip gold">über 12 Monate</span>' : ''} <button class="btn ghost sm" data-act="checked" data-t="Personen" data-id="${esc(p.id)}">Heute geprüft</button></dd>
   <dt>Bearbeitet von</dt><dd>${esc(p.von) || '–'}</dd></dl></div>
  ${f ? `<div class="panel"><div class="panel-h"><h3>${esc(fname(f))}</h3><button class="btn sm" data-act="openRef" data-id="${esc(f.id)}">Familie öffnen</button></div>
   <address class="addr">${esc(f.anschrift || fname(f))}<br>${esc(f.strasse)}${f.zusatz ? '<br>' + esc(f.zusatz) : ''}<br>${esc(f.plz)} ${esc(f.ort)}${f.land && f.land !== 'Deutschland' ? '<br>' + esc(f.land) : ''}</address>
   <div class="s muted">Postadresse, Festnetz und Hochzeitstag stehen bei der Familie.</div></div>` : '<div class="panel"><div class="muted">Diese Person gehört noch zu keiner Familie und keinem Haushalt.</div></div>'}
  ${histPanel(historyFor('P', p.id))}`;
}
function famDetail(f) {
  const m = members(f); const o = isDate(f.hochzeitstag) ? nextOcc(f.hochzeitstag) : null;
  return `<button class="btn ghost back" data-act="unsel">‹ Alle Familien</button>
  <div class="panel"><div class="detail-head"><div class="avatar fam">${esc(initials(f.name))}</div><div style="flex:1;min-width:0"><h2>${esc(fname(f))}</h2><div class="muted">${esc(f.eltern)} <span class="mono">${esc(f.id)}</span></div></div><button class="btn" data-act="editFam" data-id="${esc(f.id)}">Bearbeiten</button></div>
   <dl class="kv"><dt>Briefanrede</dt><dd>${esc(f.briefanrede) || '–'}</dd><dt>Postadresse</dt><dd>${esc(addrLine(f)) || '–'}${f.land ? ', ' + esc(f.land) : ''}</dd>
   <dt>Gemeinsame E-Mail</dt><dd>${esc(f.email) || '–'}</dd><dt>Festnetz</dt><dd class="num">${esc(f.festnetz) || '–'}</dd>
   <dt>Hochzeitstag</dt><dd>${o ? fmt(f.hochzeitstag) + ` <span class="chip ${o.days <= 14 ? 'gold' : ''}">${o.years}. in ${o.days} Tagen</span>` : '–'}</dd>
   <dt>Kategorie / Status</dt><dd>${esc(f.kategorie) || '–'} · ${esc(f.status) || '–'}</dd><dt>Rundmail erlaubt</dt><dd>${esc(f.rundmail) || '–'}</dd>
   ${f.notiz ? `<dt>Notiz</dt><dd>${esc(f.notiz)}</dd>` : ''}
   <dt>Zuletzt geprüft</dt><dd>${fmt(f.geprueft)} <button class="btn ghost sm" data-act="checked" data-t="Familien" data-id="${esc(f.id)}">Heute geprüft</button></dd><dt>Bearbeitet von</dt><dd>${esc(f.von) || '–'}</dd></dl></div>
  <div class="panel"><div class="panel-h"><h3>Mitglieder</h3><button class="btn sm" data-act="newPerson" data-fam="${esc(f.id)}">Person hinzufügen</button></div>
   <div class="rows">${m.map(p => `<div class="row clickable" data-act="openRef" data-id="${esc(p.id)}"><div class="avatar">${esc(initials(pname(p)))}</div><div class="grow"><div class="t">${esc(pname(p))}</div><div class="s">${esc(p.rolle || p.kategorie)}${isDate(p.geburtstag) ? ' · Geb. ' + fmt(p.geburtstag) : ''}${p.estrasse ? ' · eigene Adresse' : ''}</div></div></div>`).join('') || '<div class="empty">Noch keine Mitglieder.</div>'}</div></div>
  ${histPanel(historyFor('F', f.id))}`;
}

/* ---------- Formulare ---------- */
const PF = () => [['anrede','Anrede',ANREDE],['titel','Titel'],['vorname','Vorname'],['nachname','Nachname'],['rufname','Rufname'],['briefanrede','Briefanrede persönlich'],['famId','Familie / Haushalt','fam'],['rolle','Rolle',[''].concat(L('Rolle'))],['geburtstag','Geburtstag','date'],['ehrentage','Weitere Ehrentage'],['email','E-Mail persönlich'],['mobil','Mobil'],['estrasse','Eigene Straße (nur wenn abweichend)'],['eplz','Eigene PLZ'],['eort','Eigener Ort'],['eland','Eigenes Land'],['kategorie','Kategorie',L('Kategorie')],['status','Status',L('Status')],['rundmail','Rundmail erlaubt',L('JaNein')],['quelle','Quelle'],['notiz','Notiz']];
const FF = () => [['name','Familienname'],['anschrift','Anschrift (Umschlag)'],['eltern','Vornamen Eltern'],['briefanrede','Briefanrede Familie'],['strasse','Straße und Nr.'],['zusatz','Adresszusatz'],['plz','PLZ'],['ort','Ort'],['land','Land'],['email','E-Mail gemeinsam'],['festnetz','Festnetz'],['hochzeitstag','Hochzeitstag','date'],['kategorie','Kategorie',L('Kategorie')],['status','Status',L('Status')],['rundmail','Rundmail erlaubt',L('JaNein')],['quelle','Quelle'],['notiz','Notiz']];
function formHtml(defs, obj) {
  return `<div class="form">${defs.map(([k, l, t]) => {
    const v = obj[k] ?? ''; let inp;
    if (t === 'date') inp = `<input type="date" id="f-${k}" value="${esc(isDate(v) ? v : '')}">`;
    else if (t === 'fam') inp = `<select id="f-${k}"><option value="__neu">Neuer Haushalt anlegen</option>${S.fam.slice().sort((a, b) => a.name.localeCompare(b.name, 'de')).map(f => `<option value="${esc(f.id)}" ${f.id === v ? 'selected' : ''}>${esc(fname(f))} · ${esc(f.ort)}</option>`).join('')}</select>`;
    else if (Array.isArray(t)) inp = `<select id="f-${k}">${(t.includes(v) ? t : [v].concat(t)).map(o => `<option ${o === v ? 'selected' : ''}>${esc(o)}</option>`).join('')}</select>`;
    else inp = `<input type="text" id="f-${k}" value="${esc(v)}">`;
    return `<label for="f-${k}">${esc(l)}</label>${inp}`; }).join('')}</div>`;
}
const readForm = defs => Object.fromEntries(defs.map(([k]) => [k, ($('#f-' + k) || {}).value?.trim() ?? '']));
function editPerson(id, famPre) {
  const p = id ? P(id) : { anrede: '', titel: '', vorname: '', nachname: '', rufname: '', briefanrede: '', famId: famPre || '__neu', rolle: '', geburtstag: '', ehrentage: '', email: '', mobil: '', estrasse: '', eplz: '', eort: '', eland: '', kategorie: 'Freunde', status: 'aktiv', rundmail: 'nein', quelle: 'App', notiz: '' };
  modal(id ? 'Person bearbeiten' : 'Person anlegen', formHtml(PF(), p) + (id ? '' : '<div class="s muted">Bei „Neuer Haushalt anlegen“ entsteht eine Familie mit diesem Nachnamen. Die Postadresse ergänzt du danach bei der Familie.</div>'),
    `<button class="btn" data-act="close">Abbrechen</button><button class="btn primary" data-act="savePerson" data-id="${esc(id || '')}">Speichern</button>`);
}
async function newHousehold(v) {
  const f = { id: nextNr(S.fam, 'id', 'F-', 4), name: v.nachname || v.vorname, anschrift: [v.anrede, v.vorname, v.nachname].filter(Boolean).join(' '), eltern: v.vorname, briefanrede: v.briefanrede || '', strasse: v.strasse || '', zusatz: '', plz: v.plz || '', ort: v.ort || '', land: 'Deutschland', email: '', festnetz: '', hochzeitstag: '', kategorie: v.kategorie, status: 'aktiv', rundmail: 'nein', quelle: v.quelle || 'App', geprueft: T, von: U.user, notiz: '' };
  S.fam.push(f); await save('Familien', f, ALLKEYS('Familien')); await prot(f.id, 'Neuer Eintrag', '', fname(f), v.grund || 'Angelegt in der App');
  return f;
}
async function savePerson(id) {
  const defs = PF(); const v = readForm(defs);
  if (!v.vorname && !v.nachname) { toast('Bitte Vor- oder Nachnamen eintragen', true); return; }
  closeModal();
  await act('Speichert', async () => {
    if (v.famId === '__neu') v.famId = (await newHousehold(v)).id;
    if (id) {
      const p = P(id); const changed = defs.map(d => d[0]).filter(k => (p[k] ?? '') !== (v[k] ?? ''));
      if (!changed.length) { toast('Keine Änderung'); return; }
      const old = { ...p }; Object.assign(p, v, { von: U.user, geprueft: T });
      await save('Personen', p, changed.concat(['von', 'geprueft']));
      for (const k of changed) await prot(p.id, HDR.Personen[k], fmtVal(old[k]), fmtVal(p[k]));
      toast('Gespeichert');
    } else {
      const p = Object.assign({ id: nextNr(S.per, 'id', 'P-', 4) }, v, { geprueft: T, von: U.user });
      S.per.push(p); await save('Personen', p, ALLKEYS('Personen')); await prot(p.id, 'Neuer Eintrag', '', pname(p), 'Angelegt in der App');
      U.kmode = 'P'; U.sel = p.id; go('kontakte', true); toast('Person angelegt');
    }
  });
}
const fmtVal = v => isDate(v) ? fmt(v) : (v || '');
function editFam(id) {
  const f = id ? F(id) : { name: '', anschrift: '', eltern: '', briefanrede: '', strasse: '', zusatz: '', plz: '', ort: '', land: 'Deutschland', email: '', festnetz: '', hochzeitstag: '', kategorie: 'Freunde', status: 'aktiv', rundmail: 'nein', quelle: 'App', notiz: '' };
  modal(id ? 'Familie bearbeiten' : 'Familie anlegen', formHtml(FF(), f), `<button class="btn" data-act="close">Abbrechen</button><button class="btn primary" data-act="saveFam" data-id="${esc(id || '')}">Speichern</button>`);
}
async function saveFam(id) {
  const defs = FF(); const v = readForm(defs);
  if (!v.name) { toast('Bitte Familiennamen eintragen', true); return; }
  closeModal();
  await act('Speichert', async () => {
    if (id) {
      const f = F(id); const changed = defs.map(d => d[0]).filter(k => (f[k] ?? '') !== (v[k] ?? ''));
      if (!changed.length) { toast('Keine Änderung'); return; }
      const old = { ...f }; Object.assign(f, v, { von: U.user, geprueft: T });
      await save('Familien', f, changed.concat(['von', 'geprueft']));
      for (const k of changed) await prot(f.id, HDR.Familien[k], fmtVal(old[k]), fmtVal(f[k]));
      toast('Gespeichert');
    } else {
      const f = Object.assign({ id: nextNr(S.fam, 'id', 'F-', 4) }, v, { geprueft: T, von: U.user });
      S.fam.push(f); await save('Familien', f, ALLKEYS('Familien')); await prot(f.id, 'Neuer Eintrag', '', fname(f), 'Angelegt in der App');
      U.kmode = 'F'; U.sel = f.id; go('kontakte', true); toast('Familie angelegt');
    }
  });
}

/* ---------- Anlässe ---------- */
function vAnlaesse() {
  const a = U.aSel && A(U.aSel);
  const list = [...S.anl].sort((x, y) => (y.datum || '9999').localeCompare(x.datum || '9999'));
  const tile = x => { if (!isDate(x.datum)) return `<div class="date-tile" style="background:var(--accent-soft);color:var(--accent)"><b>–</b><span>lfd.</span></div>`; const d = parse(x.datum); return `<div class="date-tile" style="background:var(--accent-soft);color:var(--accent)"><b class="num">${d.getDate()}</b><span>${MON[d.getMonth()]} ${String(d.getFullYear()).slice(2)}</span></div>`; };
  return `<section class="view">
   <div class="view-head"><div><h1>Anlässe</h1><div class="sub">Jede Einladung, Karte oder Rundmail mit Empfängern und Rückmeldungen</div></div><div class="spacer"></div><button class="btn primary" data-act="newAnlass">Neuer Anlass</button></div>
   <div class="split ${a ? 'has-sel' : ''}">
    <div class="list">${list.map(x => { const s = stand(x); return `<div class="item" data-act="openAnlass" data-id="${esc(x.id)}" aria-selected="${U.aSel === x.id}">${tile(x)}<div class="grow"><div class="t">${esc(x.name)}</div><div class="s">${x.ebene === 'Person' ? 'je Person' : 'je Familie'} · ${s.n} Empfänger${x._fehlt ? ' · Tab fehlt' : ''}</div></div><span class="chip ${x.status === 'abgeschlossen' ? '' : x.status === 'versendet' ? 'acc' : 'gold'}">${esc(x.status || '–')}</span></div>`; }).join('') || '<div class="empty">Noch keine Anlässe.</div>'}</div>
    <div class="detail">${a ? anlassDetail(a) : '<div class="panel empty">Wähle einen Anlass aus oder lege einen neuen an.</div>'}</div>
   </div></section>`;
}
function target(t) {
  if (t.typ === 'F') { const f = F(t.id); return { name: fname(f), addr: f ? addrLine(f) : '', email: f ? (f.email || members(f).map(p => p.email).find(Boolean) || '') : '', ok: f && f.status === 'aktiv', rund: f && (f.rundmail === 'ja' || members(f).some(p => p.rundmail === 'ja')), known: !!f }; }
  const p = P(t.id); return { name: pname(p), addr: addrLine(postAddr(p)), email: p ? p.email : '', ok: p && p.status === 'aktiv', rund: p && p.rundmail === 'ja', known: !!p };
}
function issues(t) {
  const g = target(t); const w = [];
  if (!g.known) return ['ID unbekannt'];
  if (t.kanal === 'Post' && !g.addr) w.push('keine Postadresse');
  if (t.kanal === 'E-Mail' && !g.email) w.push('keine E-Mail');
  if (t.kanal === 'E-Mail' && !g.rund) w.push('Rundmail nicht erlaubt');
  if (!g.ok) w.push('nicht aktiv');
  if (S.teil.some(x => x !== t && x.typ === t.typ && x.id === t.id && x.a === t.a)) w.push('doppelt');
  if (t.kanal === 'Post' && S.teil.some(x => x.a !== t.a && x.typ === t.typ && x.id === t.id && x.rueck === 'unzustellbar')) w.push('war schon einmal unzustellbar');
  return w;
}
function anlassDetail(a) {
  const rows = S.teil.filter(x => x.a === a.id); const s = stand(a);
  const dlabel = a.ebene === 'Person' ? 'Eingeladen am' : 'Versendet am';
  return `<button class="btn ghost back" data-act="unselA">‹ Alle Anlässe</button>
  <div class="panel"><div class="detail-head"><div style="flex:1;min-width:0"><div class="eyebrow">${a.ebene === 'Person' ? 'adressiert je Person' : 'adressiert je Familie'}</div><h2>${esc(a.name)}</h2><div class="muted">${fmt(a.datum)} · verantwortlich: ${esc(a.verantwortlich || '–')} <span class="mono">${esc(a.tab)}</span></div>${a.notiz ? `<div class="s muted">${esc(a.notiz)}</div>` : ''}</div>
    <select id="aStatus" data-chg="aStatus" data-id="${esc(a.id)}" aria-label="Status">${(ASTATUS.includes(a.status) ? ASTATUS : [a.status].concat(ASTATUS)).map(x => `<option ${x === a.status ? 'selected' : ''}>${esc(x)}</option>`).join('')}</select></div>
   ${a._fehlt ? '<div class="banner">Den Tab „' + esc(a.tab) + '“ gibt es in der Mappe nicht. Bitte den Tab-Namen im Blatt Anlässe prüfen.</div>' : ''}
   <div class="stats"><div class="stat"><b class="num">${s.n}</b><span>Empfänger</span></div>${['offen', 'zugesagt', 'abgesagt', 'unzustellbar'].map(r => `<div class="stat"><b class="num">${s.c[r] || 0}</b><span>${r}</span></div>`).join('')}</div>
   <div class="toolbar"><button class="btn" data-act="addRec" data-id="${esc(a.id)}" ${a._fehlt ? 'disabled' : ''}>Empfänger hinzufügen</button><button class="btn" data-act="copyAnlass" data-id="${esc(a.id)}">Als Vorlage für neuen Anlass</button><button class="btn primary" data-act="export" data-id="${esc(a.id)}">Auszug exportieren</button></div></div>
  <div class="panel"><div class="rtable">
   <div class="rrow head"><div>Empfänger</div><div>Adresse / E-Mail</div><div>Kanal</div><div>Rückmeldung</div><div></div></div>
   ${rows.map(t => { const g = target(t); const w = issues(t); const i = S.teil.indexOf(t); return `<div class="rrow"><div class="first" style="min-width:0"><div class="t clickable" data-act="openRef" data-id="${esc(t.id)}">${esc(g.name)}</div><div class="s muted" style="font-size:.78rem">${t.datum ? dlabel + ' ' + fmt(t.datum) : 'noch nicht versendet'}${t.von ? ' · ' + esc(t.von) : ''}</div>${w.length ? `<div class="warn">⚠ ${w.map(esc).join(' · ')}</div>` : ''}</div>
     <div class="addrcell muted" style="font-size:.82rem;min-width:0;overflow-wrap:anywhere">${esc(t.kanal === 'E-Mail' ? g.email : g.addr) || '–'}</div>
     <div class="kanal"><select data-chg="tKanal" data-i="${i}" aria-label="Kanal">${['', ...L('Kanal')].map(k => `<option ${k === t.kanal ? 'selected' : ''}>${esc(k)}</option>`).join('')}</select></div>
     <div class="rueck"><select data-chg="tRueck" data-i="${i}" aria-label="Rückmeldung">${['', ...L('Rückmeldung')].map(k => `<option ${k === t.rueck ? 'selected' : ''}>${esc(k)}</option>`).join('')}</select></div>
     <div class="rm"><button class="btn ghost sm danger" data-act="rmRec" data-i="${i}" aria-label="Entfernen">✕</button></div></div>`; }).join('') || '<div class="empty">Noch keine Empfänger.</div>'}
  </div></div>`;
}
function candidates(typ, opt) {
  const set = new Set();
  if (opt.mode === 'filter') {
    if (typ === 'F') S.fam.filter(f => (!opt.aktiv || f.status === 'aktiv') && opt.kat.includes(f.kategorie) && (!opt.rund || f.rundmail === 'ja')).forEach(f => set.add(f.id));
    else S.per.filter(p => (!opt.aktiv || p.status === 'aktiv') && opt.kat.includes(p.kategorie) && (!opt.rund || p.rundmail === 'ja')).forEach(p => set.add(p.id));
  } else {
    const src = A(opt.src); if (!src) return [];
    S.teil.filter(t => t.a === opt.src && !(opt.skip && ['unzustellbar', 'abgesagt'].includes(t.rueck))).forEach(t => {
      if (t.typ === typ) set.add(t.id);
      else if (typ === 'F') { const p = P(t.id); if (p && p.famId) set.add(p.famId); }
      else members(F(t.id)).filter(p => p.status === 'aktiv').forEach(p => set.add(p.id));
    });
    if (opt.aktiv) [...set].forEach(id => { const x = typ === 'F' ? F(id) : P(id); if (!x || x.status !== 'aktiv') set.delete(id); });
  }
  return [...set].filter(Boolean);
}
function wizard(srcId) {
  const src = srcId && A(srcId);
  const yr = String(TODAY.getFullYear());
  modal('Neuer Anlass', `<div class="form">
    <label for="w-name">Name</label><input type="text" id="w-name" value="${src ? esc(src.name.replace(/\d{4}/, y => +y + 1)) : ''}" placeholder="z. B. Weihnachtskarten ${yr}">
    <label for="w-datum">Datum</label><input type="date" id="w-datum" value="">
    <label for="w-kanal">Kanal</label><select id="w-kanal">${L('Kanal').map(x => `<option>${esc(x)}</option>`).join('')}</select>
    <label for="w-notiz">Notiz</label><input type="text" id="w-notiz" value="">
    <label>Adressieren</label><div class="seg" role="group"><button type="button" data-act="wEbene" data-e="Familie" aria-pressed="${!src || src.ebene !== 'Person'}">je Familie</button><button type="button" data-act="wEbene" data-e="Person" aria-pressed="${!!(src && src.ebene === 'Person')}">je Person</button></div>
   </div>
   <div class="fieldset"><div class="eyebrow">Empfänger auswählen</div>
    <div class="checks"><label><input type="radio" name="w-mode" value="filter" data-chg="wiz" ${src ? '' : 'checked'}> Neu nach Kategorie</label><label><input type="radio" name="w-mode" value="copy" data-chg="wiz" ${src ? 'checked' : ''}> Von früherem Anlass kopieren</label><label><input type="radio" name="w-mode" value="leer" data-chg="wiz"> Leer anlegen</label></div>
    <div id="w-filter" class="fieldset"><div class="checks">${L('Kategorie').map(k => `<label><input type="checkbox" class="w-kat" value="${esc(k)}" data-chg="wiz" ${k !== 'Beruf' ? 'checked' : ''}> ${esc(k)}</label>`).join('')}</div>
      <div class="checks"><label><input type="checkbox" id="w-rund" data-chg="wiz"> nur „Rundmail erlaubt“</label></div></div>
    <div id="w-copy" class="fieldset"><select id="w-src" data-chg="wiz">${S.anl.map(a => `<option value="${esc(a.id)}" ${src && src.id === a.id ? 'selected' : ''}>${esc(a.name)}</option>`).join('')}</select>
      <label class="checks"><span style="display:flex;gap:6px;align-items:center"><input type="checkbox" id="w-skip" data-chg="wiz" checked> Unzustellbare und Absagen weglassen</span></label></div>
    <div class="checks"><label><input type="checkbox" id="w-aktiv" data-chg="wiz" checked> nur aktive Kontakte</label></div>
    <div class="result" id="w-res"></div></div>
    <div class="s muted">Die App legt in der Mappe einen neuen Tab nach der Vorlage an, trägt den Anlass im Blatt Anlässe ein und ergänzt die Historie.</div>`,
   `<button class="btn" data-act="close">Abbrechen</button><button class="btn primary" data-act="createAnlass">Anlass anlegen</button>`);
  wizUpdate();
}
function wizOpt() {
  const mode = (document.querySelector('input[name="w-mode"]:checked') || {}).value || 'filter';
  const eb = document.querySelector('[data-act="wEbene"][aria-pressed="true"]').dataset.e;
  return { eb, o: { mode, kat: [...document.querySelectorAll('.w-kat:checked')].map(x => x.value), aktiv: $('#w-aktiv').checked, rund: $('#w-rund').checked, src: $('#w-src').value, skip: $('#w-skip').checked } };
}
function wizUpdate() {
  const { eb, o } = wizOpt(); $('#w-filter').hidden = o.mode !== 'filter'; $('#w-copy').hidden = o.mode !== 'copy';
  const typ = eb === 'Person' ? 'P' : 'F';
  const c = o.mode === 'leer' ? [] : candidates(typ, o);
  $('#w-res').textContent = c.length + (typ === 'F' ? (c.length === 1 ? ' Familie' : ' Familien') : (c.length === 1 ? ' Person' : ' Personen')) + ' ausgewählt' + (c.length ? ': ' + c.slice(0, 4).map(id => label(typ, id)).join(', ') + (c.length > 4 ? ' …' : '') : '');
}
const tabSafe = s => s.replace(/[\[\]:*?\/\\']/g, ' ').replace(/\s+/g, ' ').trim();
async function createAnlass() {
  const { eb, o } = wizOpt(); const name = $('#w-name').value.trim(); const datum = $('#w-datum').value; const kanal = $('#w-kanal').value; const notiz = $('#w-notiz').value.trim();
  if (!name) { toast('Bitte einen Namen eintragen', true); return; }
  const typ = eb === 'Person' ? 'P' : 'F';
  const ids = o.mode === 'leer' ? [] : candidates(typ, o);
  const base = 'A-' + (datum ? datum.slice(0, 7) : String(TODAY.getFullYear()));
  let id = base, k = 2; while (A(id)) id = base + '-' + (k++);
  let tab = tabSafe(id + ' ' + name).slice(0, 31).trim(); k = 2;
  while (S.anl.some(a => a.tab.toLowerCase() === tab.toLowerCase())) tab = tabSafe(id + '-' + (k++) + ' ' + name).slice(0, 31).trim();
  closeModal();
  await act('Legt den Anlass an', async () => {
    await B.createTab(tab, eb);
    const an = { id, tab, name, ebene: eb, datum, verantwortlich: U.user, status: 'geplant', notiz };
    const rows = ids.map(x => ({ a: id, tab, typ, id: x, kanal, datum: '', rueck: 'offen', notiz: '', von: U.user }));
    const def = typ === 'F' ? 'TabF' : 'TabP';
    await B.writeTabBulk(tab, rows.map(r => toRec(def, r)), ALLKEYS(def).map(k => HDR[def][k]));
    rows.forEach((r, i) => { r._r = i + 2; });
    S.anl.push(an); await save('Anlässe', an, ALLKEYS('Anlässe'));
    S.teil.push(...rows);
    await B.addHistorie(tab, eb);
    U.aSel = id; go('anlaesse', true); toast('Anlass angelegt mit ' + rows.length + ' Empfängern');
  });
}
function addRec(aid) {
  const a = A(aid); const typ = ebTyp(a); const have = new Set(S.teil.filter(t => t.a === aid).map(t => t.id));
  const pool = typ === 'F' ? S.fam.filter(f => f.status === 'aktiv').map(f => ({ id: f.id, n: fname(f), s: f.ort })) : S.per.filter(p => p.status === 'aktiv').map(p => ({ id: p.id, n: pname(p), s: p.kategorie }));
  const free = pool.filter(x => !have.has(x.id)).sort((x, y) => x.n.localeCompare(y.n, 'de'));
  modal('Empfänger hinzufügen', free.length ? `<input type="search" placeholder="Suchen" data-inp="pick"><div class="pick">${free.map(x => `<label data-n="${esc((x.n + ' ' + x.s).toLowerCase())}"><input type="checkbox" class="pk" value="${esc(x.id)}"><span style="flex:1">${esc(x.n)}</span><span class="muted">${esc(x.s)}</span></label>`).join('')}</div>` : '<div class="empty">Alle aktiven Kontakte sind schon dabei.</div>',
    `<button class="btn" data-act="close">Abbrechen</button><button class="btn primary" data-act="addRecDo" data-id="${esc(aid)}">Hinzufügen</button>`);
}
function exportDlg(aid) {
  modal('Auszug exportieren', `<div class="seg" role="group"><button data-act="expFmt" data-f="post" aria-pressed="true">Serienbrief / Etiketten</button><button data-act="expFmt" data-f="mail" aria-pressed="false">E-Mail-Verteiler</button></div>
   <div class="checks"><label><input type="checkbox" id="x-kanal" data-chg="exp" checked> nur Empfänger mit passendem Kanal</label><label><input type="checkbox" id="x-skip" data-chg="exp" checked> Unzustellbare und Absagen weglassen</label></div>
   <textarea id="x-out" rows="9" class="mono" readonly aria-label="Exportierte Daten"></textarea>
   <div class="s muted" id="x-info"></div>
   <div class="s muted">Die CSV-Datei (UTF-8, Semikolon) öffnet Word direkt als Datenquelle für Serienbrief und Etiketten. Den E-Mail-Verteiler fügst du in Mail ins BCC-Feld ein. Bitte Exportdateien nach dem Versand löschen.</div>`,
   `<button class="btn" data-act="close">Schließen</button><button class="btn" data-act="copyOut">Kopieren</button><button class="btn primary" data-act="saveOut">Als Datei sichern</button>`, { aid, fmt: 'post' });
  expUpdate();
}
const csvCell = c => /[;"\n]/.test(c || '') ? '"' + String(c).replace(/"/g, '""') + '"' : (c || '');
function expUpdate() {
  const { aid, fmt: f } = MODAL.ctx; const a = A(aid);
  let rows = S.teil.filter(t => t.a === aid);
  if ($('#x-skip').checked) rows = rows.filter(t => !['unzustellbar', 'abgesagt'].includes(t.rueck));
  if ($('#x-kanal').checked) rows = rows.filter(t => f === 'post' ? t.kanal === 'Post' : t.kanal === 'E-Mail');
  let out, n = 0;
  if (f === 'post') {
    const lines = [['Anschrift', 'Briefanrede', 'Straße und Nr.', 'Adresszusatz', 'PLZ', 'Ort', 'Land']];
    rows.forEach(t => {
      if (t.typ === 'F') { const x = F(t.id); if (x && x.strasse) { lines.push([fname(x), x.briefanrede, x.strasse, x.zusatz, x.plz, x.ort, x.land]); n++; } }
      else { const p = P(t.id); const ad = postAddr(p); if (p && ad && ad.strasse) { lines.push([[p.anrede, p.titel, p.vorname, p.nachname].filter(Boolean).join(' '), p.briefanrede, ad.strasse, ad.zusatz, ad.plz, ad.ort, ad.land]); n++; } }
    });
    out = lines.map(r => r.map(csvCell).join(';')).join('\r\n');
  } else {
    const ems = []; rows.forEach(t => { const g = target(t); if (g.email && g.rund && !ems.includes(g.email)) { ems.push(g.email); n++; } });
    out = ems.join(', ');
  }
  $('#x-out').value = out; $('#x-info').textContent = n + ' Einträge aus „' + a.name + '“';
  MODAL.ctx.n = n;
}
async function saveOut() {
  const { aid, fmt: f } = MODAL.ctx; const a = A(aid);
  const name = tabSafe(a.name).replace(/\s+/g, '_') + (f === 'post' ? '_Serienbrief.csv' : '_Verteiler.txt');
  const blob = new Blob([(f === 'post' ? '﻿' : '') + $('#x-out').value], { type: f === 'post' ? 'text/csv;charset=utf-8' : 'text/plain;charset=utf-8' });
  const file = new File([blob], name, { type: blob.type });
  try {
    if (navigator.canShare && navigator.canShare({ files: [file] }) && /iPhone|iPad|Android/.test(navigator.userAgent)) await navigator.share({ files: [file], title: name });
    else { const url = URL.createObjectURL(blob); const el = document.createElement('a'); el.href = url; el.download = name; document.body.appendChild(el); el.click(); el.remove(); setTimeout(() => URL.revokeObjectURL(url), 2000); }
  } catch (e) { if (e.name !== 'AbortError') toast('Datei konnte nicht gesichert werden: ' + e.message, true); return; }
  toast('Datei „' + name + '“ erstellt');
}

/* ---------- Eingang ---------- */
const FIELDS = {
  P: [['email', 'E-Mail persönlich', 'E-Mail'], ['mobil', 'Mobil', 'Telefon'], ['geburtstag', 'Geburtstag', 'Ehrentag'], ['eadresse', 'Eigene Straße/PLZ/Ort', 'Adresse'], ['nachname', 'Nachname', 'Sonstiges'], ['status', 'Status', 'Status'], ['notiz', 'Notiz', 'Sonstiges']],
  F: [['adresse', 'Straße/PLZ/Ort', 'Adresse'], ['email', 'E-Mail gemeinsam', 'E-Mail'], ['festnetz', 'Festnetz', 'Telefon'], ['hochzeitstag', 'Hochzeitstag', 'Ehrentag'], ['briefanrede', 'Briefanrede Familie', 'Sonstiges'], ['status', 'Status', 'Status'], ['notiz', 'Notiz', 'Sonstiges']]
};
const fieldKey = (typ, label) => (FIELDS[typ].find(f => f[1] === label || f[0] === label) || [])[0] || FIELDS[typ][0][0];
function curVal(id, key) {
  if (!id) return '';
  if (id[0] === 'P') { const p = P(id); if (!p) return ''; return key === 'eadresse' ? addrLine({ strasse: p.estrasse, plz: p.eplz, ort: p.eort }) : fmtVal(p[key]); }
  const f = F(id); if (!f) return ''; return key === 'adresse' ? addrLine(f) : fmtVal(f[key]);
}
const DRAFT = {}; // ungespeicherte Zuordnungen je Eingangszeile
function draftOf(e) {
  const k = e._r; if (!DRAFT[k]) {
    const neu = e.art === 'Neuer Kontakt' || (!e.betrifft && e.art === 'Neuer Kontakt');
    const ziel = e.betrifft || (neu ? 'neu' : '');
    const typ = ziel && ziel !== 'neu' ? ziel[0] : '';
    DRAFT[k] = { ziel, feld: typ ? fieldKey(typ, e.feld) : '', wert: e.wert || '' };
  }
  return DRAFT[k];
}
function vEingang() {
  const open = openEin().sort((a, b) => (a.datum || '').localeCompare(b.datum || ''));
  const done = S.ein.filter(e => !open.includes(e)).sort((a, b) => (b.erledigt || b.datum || '').localeCompare(a.erledigt || a.datum || '')).slice(0, 15);
  const lr = lastReview(); const since = lr ? days(parse(lr), TODAY) : null;
  return `<section class="view">
  <div class="view-head"><div><h1>Eingang</h1><div class="sub">Hinweise aus WhatsApp und Mail, einmal pro Woche prüfen und übernehmen</div></div><div class="spacer"></div><button class="btn" data-act="capture">Hinweis erfassen</button><button class="btn primary" data-act="reviewDone">Prüfung abschließen</button></div>
  <div class="panel"><div class="panel-h"><h3>So kommen Hinweise hierher</h3><span class="chip ${since === null || since > 7 ? 'gold' : 'ok'}">${lr ? 'letzte Prüfung ' + fmt(lr) : 'noch nicht geprüft'}</span></div>
   <div class="howto"><div><span class="step-n">1</span><span>In WhatsApp oder Mail den Text markieren und <b>Teilen</b> tippen.</span></div><div><span class="step-n">2</span><span><b>An Kontaktbasis</b> wählen. Der Kurzbefehl öffnet die App mit dem Text, du tippst auf „In den Eingang legen“.</span></div><div><span class="step-n">3</span><span>Einmal pro Woche zuordnen und übernehmen. Jede Übernahme landet im Protokoll der Mappe.</span></div></div></div>
  ${open.length ? open.map(einCard).join('') : '<div class="panel empty">Der Eingang ist leer.</div>'}
  ${done.length ? `<div class="panel"><div class="panel-h"><h3>Zuletzt erledigt</h3></div><div class="rows">${done.map(e => `<div class="row"><div class="grow"><div class="t">${esc((e.text || '').split('\n')[0])}</div><div class="s">${esc(e.kanal)} · ${fmt(e.datum)} · ${esc(e.status)}${e.von ? ' von ' + esc(e.von) : ''}${e.protNr ? ' · ' + esc(e.protNr) : ''}</div></div><span class="chip ${e.status === 'übernommen' ? 'ok' : ''}">${esc(e.status)}</span></div>`).join('')}</div></div>` : ''}
  </section>`;
}
function einCard(e) {
  const d = draftOf(e); const isNew = d.ziel === 'neu'; const typ = d.ziel && !isNew ? d.ziel[0] : '';
  const k = e._r;
  const targets = `<option value="">– bitte zuordnen –</option><option value="neu" ${isNew ? 'selected' : ''}>Neuer Kontakt</option><optgroup label="Personen">${S.per.slice().sort((a, b) => pname(a).localeCompare(pname(b), 'de')).map(p => `<option value="${esc(p.id)}" ${p.id === d.ziel ? 'selected' : ''}>${esc(pname(p))}</option>`).join('')}</optgroup><optgroup label="Familien">${S.fam.slice().sort((a, b) => a.name.localeCompare(b.name, 'de')).map(f => `<option value="${esc(f.id)}" ${f.id === d.ziel ? 'selected' : ''}>${esc(fname(f))}</option>`).join('')}</optgroup>`;
  let right;
  if (isNew) {
    const n = d.neu || (d.neu = { vorname: '', nachname: '', email: '', mobil: '', geburtstag: '', kategorie: 'Freunde', famId: '__neu', strasse: '', plz: '', ort: '' });
    right = `<div class="form">${[['vorname', 'Vorname'], ['nachname', 'Nachname'], ['email', 'E-Mail'], ['mobil', 'Mobil'], ['geburtstag', 'Geburtstag']].map(([kk, l]) => `<label for="n-${k}-${kk}">${l}</label><input type="text" id="n-${k}-${kk}" value="${esc(n[kk])}" ${kk === 'geburtstag' ? 'placeholder="TT.MM.JJJJ"' : ''}>`).join('')}
     <label for="n-${k}-kategorie">Kategorie</label><select id="n-${k}-kategorie">${L('Kategorie').map(x => `<option ${x === n.kategorie ? 'selected' : ''}>${esc(x)}</option>`).join('')}</select>
     <label for="n-${k}-famId">Familie</label><select id="n-${k}-famId"><option value="__neu">Neuer Haushalt</option>${S.fam.map(f => `<option value="${esc(f.id)}">${esc(fname(f))}</option>`).join('')}</select>
     <label for="n-${k}-strasse">Straße und Nr.</label><input type="text" id="n-${k}-strasse" value="${esc(n.strasse)}">
     <label for="n-${k}-plz">PLZ und Ort</label><div style="display:flex;gap:6px"><input type="text" id="n-${k}-plz" value="${esc(n.plz)}" style="width:80px"><input type="text" id="n-${k}-ort" value="${esc(n.ort)}" style="flex:1"></div></div>`;
  } else {
    const flds = typ ? FIELDS[typ] : [];
    right = `<div class="form"><label for="ef-${k}">Feld</label><select id="ef-${k}" data-chg="eFeld" data-r="${k}" ${typ ? '' : 'disabled'}>${flds.map(([kk, l]) => `<option value="${kk}" ${kk === d.feld ? 'selected' : ''}>${esc(l)}</option>`).join('')}</select>
     <label>Bisher</label><div class="muted" style="overflow-wrap:anywhere">${esc(curVal(d.ziel, d.feld)) || '–'}</div>
     <label for="ew-${k}">Neu</label><input type="text" id="ew-${k}" value="${esc(d.wert)}" data-inp="ewert" data-r="${k}" ${typ ? '' : 'disabled'} placeholder="${d.feld && /adresse/.test(d.feld) ? 'Straße Nr., PLZ Ort' : d.feld === 'geburtstag' || d.feld === 'hochzeitstag' ? 'TT.MM.JJJJ' : ''}"></div>`;
  }
  return `<div class="panel"><div class="inbox-card">
   <div style="display:flex;flex-direction:column;gap:10px;min-width:0"><div style="display:flex;gap:6px;flex-wrap:wrap;align-items:center"><span class="chip acc">${esc(e.kanal || 'Hinweis')}</span>${e.status === 'in Prüfung' ? '<span class="chip gold">in Prüfung</span>' : ''}<span class="muted" style="font-size:.82rem">${fmt(e.datum)} · ${esc(e.gemeldet)}</span></div>
    <div class="quote">${esc(e.text)}</div></div>
   <div style="display:flex;flex-direction:column;gap:10px;min-width:0"><div class="form"><label for="ez-${k}">Betrifft</label><select id="ez-${k}" data-chg="eZiel" data-r="${k}">${targets}</select></div>${right}
    <div style="display:flex;gap:8px;justify-content:flex-end;flex-wrap:wrap"><button class="btn" data-act="eDrop" data-r="${k}">Verwerfen</button><button class="btn" data-act="eHold" data-r="${k}">Zurückstellen</button><button class="btn primary" data-act="eTake" data-r="${k}" ${d.ziel ? '' : 'disabled'}>Übernehmen</button></div></div>
  </div></div>`;
}
const einByR = r => S.ein.find(x => String(x._r) === String(r));
async function eTake(r) {
  const e = einByR(r); const d = draftOf(e);
  if (d.ziel === 'neu') {
    const g = kk => ($('#n-' + r + '-' + kk) || {}).value?.trim() || '';
    const v = { vorname: g('vorname'), nachname: g('nachname'), email: g('email'), mobil: g('mobil'), geburtstag: toIso(g('geburtstag')), kategorie: g('kategorie'), famId: g('famId'), strasse: g('strasse'), plz: g('plz'), ort: g('ort') };
    if (!v.vorname && !v.nachname) { toast('Bitte Vor- oder Nachnamen eintragen', true); return; }
    if (g('geburtstag') && !v.geburtstag) { toast('Geburtstag bitte als TT.MM.JJJJ eintragen', true); return; }
    await act('Übernimmt', async () => {
      const grund = 'Eingang ' + fmt(e.datum) + ', ' + (e.kanal || '');
      if (v.famId === '__neu') v.famId = (await newHousehold(Object.assign({ grund }, v))).id;
      const p = { id: nextNr(S.per, 'id', 'P-', 4), famId: v.famId, rolle: '', anrede: '', titel: '', vorname: v.vorname, nachname: v.nachname, rufname: '', briefanrede: '', geburtstag: v.geburtstag, ehrentage: '', email: v.email, mobil: v.mobil, estrasse: '', eplz: '', eort: '', eland: '', kategorie: v.kategorie, status: 'aktiv', rundmail: 'nein', quelle: e.kanal || 'Eingang', geprueft: T, von: U.user, notiz: '' };
      S.per.push(p); await save('Personen', p, ALLKEYS('Personen'));
      const nr = await prot(p.id, 'Neuer Eintrag', '', pname(p), grund);
      Object.assign(e, { betrifft: p.id, art: 'Neuer Kontakt', feld: '', wert: pname(p), status: 'übernommen', erledigt: T, von: U.user, protNr: nr });
      await save('Eingang', e, ['betrifft', 'art', 'feld', 'wert', 'status', 'erledigt', 'von', 'protNr']);
      delete DRAFT[r]; toast(pname(p) + ' angelegt');
    });
    return;
  }
  const feld = $('#ef-' + r).value; let wert = $('#ew-' + r).value.trim(); const typ = d.ziel[0];
  const def = FIELDS[typ].find(f => f[0] === feld);
  if ((feld === 'geburtstag' || feld === 'hochzeitstag') && wert) { const iso = toIso(wert); if (!iso) { toast('Datum bitte als TT.MM.JJJJ eintragen', true); return; } wert = iso; }
  let parts = null;
  if (/adresse/.test(feld) && wert) { const m = wert.match(/^(.*?),\s*(\d{4,5})\s+(.+)$/); if (!m) { toast('Adresse bitte als „Straße Nr., PLZ Ort“ eintragen', true); return; } parts = { strasse: m[1].trim(), plz: m[2], ort: m[3].trim() }; }
  await act('Übernimmt', async () => {
    const grund = 'Eingang ' + fmt(e.datum) + ', ' + (e.kanal || '');
    const alt = curVal(d.ziel, feld);
    if (typ === 'P') {
      const p = P(d.ziel); let keys;
      if (feld === 'eadresse') { Object.assign(p, parts ? { estrasse: parts.strasse, eplz: parts.plz, eort: parts.ort } : { estrasse: '', eplz: '', eort: '' }); keys = ['estrasse', 'eplz', 'eort']; }
      else { p[feld] = wert; keys = [feld]; }
      Object.assign(p, { von: U.user, geprueft: T }); await save('Personen', p, keys.concat(['von', 'geprueft']));
    } else {
      const f = F(d.ziel); let keys;
      if (feld === 'adresse') { Object.assign(f, parts || { strasse: '', plz: '', ort: '' }); keys = ['strasse', 'plz', 'ort']; }
      else { f[feld] = wert; keys = [feld]; }
      Object.assign(f, { von: U.user, geprueft: T }); await save('Familien', f, keys.concat(['von', 'geprueft']));
    }
    const nr = await prot(d.ziel, def[1], alt, fmtVal(wert), grund);
    Object.assign(e, { betrifft: d.ziel, art: def[2], feld: def[1], wert: fmtVal(wert), status: 'übernommen', erledigt: T, von: U.user, protNr: nr });
    await save('Eingang', e, ['betrifft', 'art', 'feld', 'wert', 'status', 'erledigt', 'von', 'protNr']);
    delete DRAFT[r]; toast('Übernommen und protokolliert');
  });
}
function capture(text, kanal) {
  modal('Hinweis erfassen', `<div class="form"><label for="c-q">Quelle</label><select id="c-q">${L('Eingangskanal').map(x => `<option ${x === (kanal || 'Kurzbefehl') ? 'selected' : ''}>${esc(x)}</option>`).join('')}</select>
   <label for="c-t">Text</label><textarea id="c-t" rows="6" placeholder="z. B. Wir sind umgezogen: Neue Straße 1, 12345 Musterstadt">${esc(text || '')}</textarea></div>`,
   `<button class="btn" data-act="close">Abbrechen</button><button class="btn primary" data-act="captureDo">In den Eingang legen</button>`);
}

/* ---------- Verlauf ---------- */
function vVerlauf() {
  const f = U.logWer || ''; const rows = S.prot.filter(l => !f || l.von === f).sort((a, b) => (b.datum || '').localeCompare(a.datum || '') || String(b.nr).localeCompare(String(a.nr))).slice(0, 300);
  const nm = id => id ? (id[0] === 'P' ? pname(P(id)) : id[0] === 'F' ? fname(F(id)) : id) : '';
  return `<section class="view"><div class="view-head"><div><h1>Verlauf</h1><div class="sub">Das Protokoll der Mappe: wer hat wann was geändert</div></div><div class="spacer"></div>
   <select data-chg="logWer" aria-label="Filter nach Person"><option value="">Alle</option>${L('Bearbeiter').map(u => `<option ${u === f ? 'selected' : ''}>${esc(u)}</option>`).join('')}</select></div>
   <div class="panel log"><div class="rows">${rows.map(l => `<div class="row"><div class="when num">${fmt(l.datum)}<br><span class="mono">${esc(l.nr)}</span></div><div class="grow"><div>${l.id ? `<b class="clickable" data-act="openRef" data-id="${esc(l.id)}">${esc(nm(l.id) || l.id)}</b> · ` : ''}${esc(l.feld)}${l.alt || l.neu ? ': ' + (l.alt ? '<span class="muted">' + esc(l.alt) + '</span> → ' : '') + esc(l.neu) : ''}</div><div class="s">${esc(l.von)}${l.grund ? ' · ' + esc(l.grund) : ''}</div></div></div>`).join('') || '<div class="empty">Noch keine Einträge.</div>'}</div></div></section>`;
}

/* ---------- Einstellungen ---------- */
function vSettings() {
  const file = U.file; const mode = B ? B.kind : 'demo';
  const short = location.origin + location.pathname + '?hinweis=';
  return `<section class="view settings"><div class="view-head"><div><h1>Einstellungen</h1><div class="sub">Verbindung zur Mappe und Einrichtung auf dem iPhone</div></div></div>
  <div class="panel"><div class="panel-h"><h3>Wer bist du?</h3></div><div class="form"><label for="userSel3">Ich bearbeite als</label><select id="userSel3" data-chg="user"><option value="">bitte wählen</option>${L('Bearbeiter').map(u => `<option ${u === U.user ? 'selected' : ''}>${esc(u)}</option>`).join('')}</select></div>
   <div class="s muted">Weil sich die Eltern ein Microsoft-Konto teilen, wählt jede Person hier ihren Namen. Er steht dann bei jeder Änderung unter „bearbeitet von“. Die Namen kommen aus dem Blatt Listen, Spalte Bearbeiter.</div></div>
  <div class="panel"><div class="panel-h"><h3>Excel-Mappe</h3><span class="chip ${mode === 'graph' ? 'ok' : 'gold'}">${mode === 'graph' ? 'verbunden' : 'Demo-Modus'}</span></div>
   ${!Auth.ready ? `<div class="muted">Diese App ist noch nicht bei Microsoft registriert. Sobald die Client-ID in config.js steht, kannst du dich hier anmelden (siehe EINRICHTUNG.md).</div>` : !Auth.account ? `<div class="muted">Melde dich mit dem Microsoft-Konto an, in dessen OneDrive die Mappe liegt oder mit dem sie geteilt ist.</div><div><button class="btn primary" data-act="login">Mit Microsoft anmelden</button></div>` : `
    <div class="form"><label>Angemeldet</label><div>${esc(Auth.account.name || '')} <span class="muted">${esc(Auth.account.username || '')}</span> <button class="btn ghost sm" data-act="logout">Abmelden</button></div>
     <label>Mappe</label><div>${file ? esc(file.name) : '<span class="muted">noch keine Mappe gewählt</span>'}</div>
     <label for="s-link">Freigabelink</label><input type="text" id="s-link" placeholder="https://1drv.ms/x/… oder https://onedrive.live.com/…"></div>
    <div class="s muted">In OneDrive bei der Mappe auf „Teilen“, dann „Link kopieren“ tippen und hier einfügen. Die App merkt sich die Mappe auf diesem Gerät.</div>
    <div class="toolbar"><button class="btn primary" data-act="connect">Mappe verbinden</button>${file ? '<button class="btn" data-act="reload">Daten neu laden</button><button class="btn" data-act="useDemo">Zum Demo-Modus wechseln</button>' : ''}</div>`}
   ${mode === 'demo' ? '<div><button class="btn ghost sm" data-act="resetDemo">Beispieldaten zurücksetzen</button></div>' : ''}</div>
  <div class="panel"><div class="panel-h"><h3>Auf dem iPhone</h3></div>
   <ol class="steps"><li>Diese Seite in Safari öffnen, auf <b>Teilen</b> tippen und <b>Zum Home-Bildschirm</b> wählen.</li>
   <li>In der App Kurzbefehle einen neuen Kurzbefehl „An Kontaktbasis“ anlegen. In den Details „Im Share-Sheet anzeigen“ einschalten und als Eingabe Text wählen.</li>
   <li>Aktion <b>Text codieren</b> (URL-Codierung) auf die Kurzbefehl-Eingabe anwenden, dann Aktion <b>URL öffnen</b> mit dieser Adresse plus dem codierten Text:</li></ol>
   <div class="code">${esc(short)}</div>
   <div class="s muted">Danach erscheint „An Kontaktbasis“ beim Teilen in WhatsApp und Mail. Die App öffnet sich mit dem Text, und du tippst auf „In den Eingang legen“.</div></div>
  </section>`;
}
function askUser() { toast('Bitte zuerst auswählen, wer du bist', true); go('einstellungen'); }

/* ---------- Modal ---------- */
const MODAL = { ctx: null };
function modal(title, body, foot, ctx) {
  MODAL.ctx = ctx || null; closeModal();
  const el = document.createElement('div'); el.className = 'scrim'; el.dataset.act = 'scrim';
  el.innerHTML = `<div class="modal" role="dialog" aria-modal="true" aria-label="${esc(title)}"><div class="modal-h"><h2>${esc(title)}</h2><button class="btn ghost sm" data-act="close" aria-label="Schließen">✕</button></div><div class="modal-b">${body}</div><div class="modal-f">${foot}</div></div>`;
  $('#modalRoot').appendChild(el); const first = el.querySelector('.modal-b input:not([type=checkbox]):not([type=radio]),.modal-b select,.modal-b textarea'); if (first && window.innerWidth >= 760) first.focus();
}
function closeModal() { document.querySelectorAll('.scrim').forEach(s => s.remove()); }

/* ---------- Aktionen ---------- */
function go(v, keep) { U.view = v; if (location.hash !== '#' + v) history.replaceState(null, '', '#' + v); if (!keep) render(); const m = $('#main'); if (m) m.scrollTop = 0; }
const ACT = {
  go: d => { go(d.v); },
  kmode: d => { U.kmode = d.m; U.sel = null; render(); },
  sel: d => { U.sel = d.id; render(); },
  unsel: () => { U.sel = null; render(); },
  unselA: () => { U.aSel = null; render(); },
  openRef: d => { if (!P(d.id) && !F(d.id)) return; U.kmode = d.id[0] === 'F' ? 'F' : 'P'; U.sel = d.id; U.q = ''; U.kat = ''; go('kontakte'); },
  openAnlass: d => { U.aSel = d.id; go('anlaesse'); },
  newPerson: d => editPerson(null, d.fam), editPerson: d => editPerson(d.id), savePerson: d => savePerson(d.id),
  newFam: () => editFam(null), editFam: d => editFam(d.id), saveFam: d => saveFam(d.id),
  checked: d => act('Speichert', async () => { const t = d.t; const x = t === 'Personen' ? P(d.id) : F(d.id); Object.assign(x, { geprueft: T, von: U.user }); await save(t, x, ['geprueft', 'von']); toast('Als geprüft vermerkt'); }),
  newAnlass: () => wizard(null), copyAnlass: d => wizard(d.id), createAnlass: () => createAnlass(),
  wEbene: (d, el) => { el.parentNode.querySelectorAll('button').forEach(b => b.setAttribute('aria-pressed', b === el)); wizUpdate(); },
  addRec: d => addRec(d.id),
  addRecDo: d => { const ids = [...document.querySelectorAll('.pk:checked')].map(x => x.value); closeModal(); if (!ids.length) return; const a = A(d.id); const typ = ebTyp(a); const k = (S.teil.find(t => t.a === a.id) || {}).kanal || 'Post';
    act('Fügt hinzu', async () => { for (const id of ids) { const t = { a: a.id, tab: a.tab, typ, id, kanal: k, datum: '', rueck: 'offen', notiz: '', von: U.user }; await saveTeil(t, ALLKEYS(typ === 'F' ? 'TabF' : 'TabP')); S.teil.push(t); } toast(ids.length + ' hinzugefügt'); }); },
  rmRec: d => { const t = S.teil[+d.i]; act('Entfernt', async () => { const blank = Object.assign({}, t, { id: '', kanal: '', datum: '', rueck: '', notiz: '', von: '' }); await saveTeil(blank, ALLKEYS(t.typ === 'F' ? 'TabF' : 'TabP')); S.teil.splice(S.teil.indexOf(t), 1); toast(label(t.typ, t.id) + ' entfernt'); }); },
  export: d => exportDlg(d.id),
  expFmt: (d, el) => { el.parentNode.querySelectorAll('button').forEach(b => b.setAttribute('aria-pressed', b === el)); MODAL.ctx.fmt = d.f; expUpdate(); },
  copyOut: () => { const ta = $('#x-out'); const fb = () => { ta.focus(); ta.select(); toast('Text markiert, jetzt kopieren'); }; try { navigator.clipboard.writeText(ta.value).then(() => toast('In die Zwischenablage kopiert'), fb); } catch (e) { fb(); } },
  saveOut: () => saveOut(),
  capture: () => capture(),
  captureDo: () => { const t = $('#c-t').value.trim(); const q = $('#c-q').value; if (!t) { toast('Bitte Text einfügen', true); return; } closeModal();
    act('Legt in den Eingang', async () => { const e = { datum: T, gemeldet: 'App ' + U.user, kanal: q, text: t, betrifft: '', art: '', feld: '', wert: '', status: 'neu', erledigt: '', von: '', protNr: '' }; await save('Eingang', e, ALLKEYS('Eingang')); S.ein.push(e); go('eingang', true); toast('Im Eingang abgelegt'); }); },
  eTake: d => eTake(d.r),
  eHold: d => { const e = einByR(d.r); const dr = draftOf(e); const typ = dr.ziel && dr.ziel !== 'neu' ? dr.ziel[0] : ''; const fd = typ ? FIELDS[typ].find(f => f[0] === dr.feld) : null;
    act('Speichert', async () => { Object.assign(e, { betrifft: dr.ziel === 'neu' ? '' : dr.ziel, art: dr.ziel === 'neu' ? 'Neuer Kontakt' : fd ? fd[2] : e.art, feld: fd ? fd[1] : e.feld, wert: ($('#ew-' + d.r) || {}).value || e.wert, status: 'in Prüfung', von: U.user }); await save('Eingang', e, ['betrifft', 'art', 'feld', 'wert', 'status', 'von']); toast('Als „in Prüfung“ vermerkt'); }); },
  eDrop: d => { const e = einByR(d.r); act('Speichert', async () => { Object.assign(e, { status: 'verworfen', erledigt: T, von: U.user }); await save('Eingang', e, ['status', 'erledigt', 'von']); delete DRAFT[d.r]; toast('Verworfen'); }); },
  reviewDone: () => act('Speichert', async () => { const n = openEin().length; await prot('', 'Eingang geprüft', '', n ? n + ' offen' : 'leer', 'Wöchentliche Prüfung'); toast('Prüfung vermerkt'); }),
  login: () => Auth.login(),
  logout: () => { ls.set('kb-file', null); ls.set('kb-mode', null); Auth.logout(); },
  connect: async () => { const link = $('#s-link').value.trim(); if (!link) { toast('Bitte den Freigabelink einfügen', true); return; }
    showBusy('Verbindet'); try { const file = await GraphBackend.resolveShareLink(() => Auth.token(), link); ls.set('kb-file', JSON.stringify(file)); ls.set('kb-mode', 'graph'); await start(); toast('Mit „' + file.name + '“ verbunden'); go('start'); }
    catch (e) { toast('Verbindung fehlgeschlagen: ' + e.message, true); } finally { showBusy(null); } },
  reload: async () => { showBusy('Lädt'); try { await loadAll(); toast('Neu geladen'); } catch (e) { toast('Laden fehlgeschlagen: ' + e.message, true); } finally { showBusy(null); render(); } },
  useDemo: async () => { ls.set('kb-mode', 'demo'); await start(); go('start'); },
  resetDemo: async () => { if (B && B.kind === 'demo') { B.reset(); await loadAll(); render(); toast('Beispieldaten zurückgesetzt'); } },
  close: () => closeModal(),
  scrim: (d, el, ev) => { if (ev.target === el) closeModal(); }
};
const CHG = {
  user: el => { U.user = el.value; ls.set('kb-user', U.user); render(); },
  kat: el => { U.kat = el.value; fillKList(); },
  aStatus: el => { const a = A(el.dataset.id); const v = el.value; act('Speichert', async () => { a.status = v; await save('Anlässe', a, ['status']);
    if (v === 'versendet') for (const t of S.teil.filter(t => t.a === a.id && !t.datum)) { t.datum = T; t.von = U.user; await saveTeil(t, ['datum', 'von']); } }); },
  tKanal: el => { const t = S.teil[+el.dataset.i]; act('Speichert', async () => { t.kanal = el.value; t.von = U.user; await saveTeil(t, ['kanal', 'von']); }); },
  tRueck: el => { const t = S.teil[+el.dataset.i]; act('Speichert', async () => { t.rueck = el.value; t.von = U.user; await saveTeil(t, ['rueck', 'von']); }); },
  wiz: () => wizUpdate(), exp: () => expUpdate(),
  eZiel: el => { const e = einByR(el.dataset.r); const d = draftOf(e); d.ziel = el.value; if (d.ziel && d.ziel !== 'neu') { const fl = FIELDS[d.ziel[0]]; if (!fl.some(f => f[0] === d.feld)) d.feld = fl[0][0]; } render(); },
  eFeld: el => { const e = einByR(el.dataset.r); const d = draftOf(e); d.feld = el.value; render(); },
  logWer: el => { U.logWer = el.value; render(); }
};
document.addEventListener('click', ev => { const el = ev.target.closest('[data-act]'); if (!el || el.disabled) return; const f = ACT[el.dataset.act]; if (f) f(el.dataset, el, ev); });
document.addEventListener('change', ev => { const el = ev.target.closest('[data-chg]'); if (el && CHG[el.dataset.chg]) CHG[el.dataset.chg](el); });
document.addEventListener('input', ev => { const el = ev.target; if (!el.dataset) return;
  if (el.dataset.inp === 'q') { U.q = el.value; fillKList(); }
  if (el.dataset.inp === 'ewert') { const e = einByR(el.dataset.r); draftOf(e).wert = el.value; }
  if (el.dataset.inp === 'pick') { const q = el.value.toLowerCase(); document.querySelectorAll('.pick label').forEach(l => { l.hidden = q && !l.dataset.n.includes(q); }); } });
document.addEventListener('keydown', ev => { if (ev.key === 'Escape') closeModal(); });
window.addEventListener('resize', layout);
window.addEventListener('hashchange', () => { const h = location.hash.slice(1); if (ALLVIEWS.some(v => v[0] === h) && h !== U.view) { U.view = h; render(); } });

/* ---------- Start ---------- */
async function start() {
  U.loaded = false; U.error = '';
  let file = null; try { file = JSON.parse(ls.get('kb-file')); } catch (e) {}
  const wantGraph = ls.get('kb-mode') !== 'demo' && Auth.ready && Auth.account && file;
  B = wantGraph ? new GraphBackend(() => Auth.token(), file) : new DemoBackend();
  U.file = wantGraph ? file : null;
  render();
  try { await loadAll(); }
  catch (e) { console.error(e); U.error = e.message || String(e); }
  render();
}
(async function boot() {
  layout();
  const h = location.hash.slice(1); if (ALLVIEWS.some(v => v[0] === h)) U.view = h;
  const qs = new URLSearchParams(location.search); const hinweis = qs.get('hinweis'); const kanal = qs.get('kanal');
  if (hinweis !== null) history.replaceState(null, '', location.pathname + location.hash);
  try { await Auth.init(); } catch (e) { console.error(e); toast('Anmeldung nicht möglich: ' + e.message, true); }
  await start();
  if (!U.user) go('einstellungen');
  if (hinweis) capture(hinweis, kanal || 'Kurzbefehl');
  if ('serviceWorker' in navigator && location.protocol === 'https:') navigator.serviceWorker.register('sw.js').catch(() => {});
})();
window.KBApp = { S, U, ACT };
})();
