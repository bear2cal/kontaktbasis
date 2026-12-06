/* Kontaktbasis – Speicherschicht (Version 2)
 *
 * Zwei Betriebsarten:
 *  - Demo:  erfundene Beispieldaten, gespeichert nur in diesem Browser (ohne Anmeldung).
 *  - Mappe: die App liest und schreibt die Excel-Mappe Kontaktbasis.xlsx in OneDrive
 *           über Microsoft Graph. Die Mappe ist die einzige Datenquelle; es gibt keinen Server.
 *
 * Aufbau der Mappe: je Datenart ein Blatt mit einer benannten Tabelle (SCHEMA unten),
 * je Anlass ein eigenes Blatt mit den Empfängern. Spalten „(App) …“ schreibt die App nur
 * zur Information für Excel-Nutzer, sie werden beim Lesen ignoriert. „Weitere Daten“
 * enthält seltene Felder als JSON.
 *
 * Speichern: Änderungen werden gesammelt und nach kurzer Pause geschrieben. Vor jedem
 * Schreiben liest die App die Tabelle neu und schreibt nur die Zeilen, die sie selbst
 * geändert hat (Zuordnung über die ID). Was jemand anderes zwischenzeitlich geändert hat,
 * bleibt erhalten.
 */
(function () {
  'use strict';
  const CFG = window.KB_CONFIG || {};
  const GRAPH = 'https://graph.microsoft.com/v1.0';
  const CONN_KEY = 'kb-mappe-v2';

  /* ---------- Schema ---------- */
  // Typen: s Text, d Datum, b ja/nein, n Zahl, l Liste („; “), j JSON, x nur Anzeige (wird nicht gelesen)
  const SCHEMA = {
    fam: { sheet: 'Familien', table: 'tblFamilien', cols: [
      ['id', 'Familien-ID'], ['name', 'Familienname'], ['eltern', 'Vornamen'], ['briefanrede', 'Briefanrede'],
      ['strasse', 'Straße und Nr.'], ['plz', 'PLZ'], ['ort', 'Ort'], ['land', 'Land'], ['email', 'E-Mail gemeinsam'], ['festnetz', 'Festnetz'],
      ['hochzeitstag', 'Hochzeitstag', 'd'], ['code', 'Stoffels-Code'], ['prio', 'Priorität', 'n'], ['sprache', 'Sprache'],
      ['_mitglieder', '(App) Mitglieder', 'x', (f, S) => S.per.filter(p => p.famId === f.id).map(p => p.vorname).join(', ')]] },
    per: { sheet: 'Personen', table: 'tblPersonen', cols: [
      ['id', 'Personen-ID'], ['famId', 'Familien-ID'], ['anrede', 'Anrede'], ['titel', 'Titel'], ['vorname', 'Vorname'], ['nachname', 'Nachname'],
      ['suffix', 'Namenszusatz'], ['spitzname', 'Rufname'], ['geburtsname', 'Geburtsname'], ['geburtstag', 'Geburtstag', 'd'], ['gebOJ', 'Geburtsjahr unbekannt', 'b'],
      ['kreise', 'Gruppen', 'l'], ['beziehung', 'Beziehung'], ['status', 'Status'], ['orgId', 'Firmen-ID'], ['funktion', 'Funktion'],
      ['abteilung', 'Abteilung'], ['letzter', 'Letzter Kontakt', 'd'], ['geprueft', 'Zuletzt geprüft', 'd'], ['appleUid', 'Apple-ID'], ['notiz', 'Notiz'],
      ['_email', '(App) E-Mail', 'x', p => p.email || ''], ['_mobil', '(App) Mobil', 'x', p => p.mobil || ''],
      ['_firma', '(App) Firma', 'x', (p, S) => ((S.org || []).find(o => o.id === p.orgId) || {}).name || p.firma || '']] },
    org: { sheet: 'Firmen', table: 'tblFirmen', cols: [
      ['id', 'Firmen-ID'], ['name', 'Name'], ['rechtsform', 'Rechtsform'], ['branche', 'Branche'], ['kategorie', 'Gruppe'], ['status', 'Status'],
      ['register', 'Handelsregister'], ['notiz', 'Notiz']] },
    kw: { sheet: 'Kontaktwege', table: 'tblKontaktwege', cols: [
      ['id', 'Kontaktweg-ID'], ['owner', 'Gehört zu'], ['art', 'Art'], ['typ', 'Typ'], ['wert', 'Wert'], ['bev', 'Bevorzugt', 'b'],
      ['dienst', 'Dienst'], ['status', 'Status'], ['ab', 'Gültig ab', 'd'], ['bis', 'Gültig bis', 'd'], ['quelle', 'Quelle'], ['von', 'Erfasst von'],
      ['_name', '(App) Name', 'x', (k, S) => { const p = S.per.find(x => x.id === k.owner); if (p) return p.vorname + ' ' + p.nachname; const f = S.fam.find(x => x.id === k.owner); if (f) return 'Familie ' + f.name; const o = (S.org || []).find(x => x.id === k.owner); return o ? o.name : ''; }]] },
    anl: { sheet: 'Anlässe', table: 'tblAnlaesse', cols: [
      ['id', 'Anlass-ID'], ['name', 'Anlass'], ['art', 'Art'], ['ebene', 'Ebene'], ['datum', 'Datum', 'd'], ['status', 'Status'], ['von', 'Verantwortlich'], ['tab', 'Blatt']] },
    vorg: { sheet: 'Eingang', table: 'tblVorgaenge', cols: [
      ['id', 'Vorgang-ID'], ['datum', 'Datum', 'd'], ['quelle', 'Quelle'], ['von', 'Gemeldet von'], ['ziel', 'Betrifft'], ['status', 'Status'], ['text', 'Text']] },
    kind: { sheet: 'Eigene Kontakte', table: 'tblEigeneKontakte', cols: [
      ['id', 'ID'], ['vorname', 'Vorname'], ['nachname', 'Nachname'], ['mobil', 'Mobil'], ['email', 'E-Mail'], ['geburtstag', 'Geburtstag', 'd'], ['notiz', 'Notiz']] },
    log: { sheet: 'Protokoll', table: 'tblProtokoll', append: true, cols: [['ts', 'Zeitpunkt'], ['wer', 'bearbeitet von'], ['text', 'Änderung']] },
    // Miniaturbilder (Profilbild, Firmenlogo, Haushaltsbild) als data:-URL, je Bild wenige KB
    bild: { sheet: 'Bilder', table: 'tblBilder', cols: [['id', 'Kontakt-ID'], ['bild', 'Bild (Miniatur)'],
      ['_name', '(App) Name', 'x', (b, S) => { const p = S.per.find(x => x.id === b.id); if (p) return p.vorname + ' ' + p.nachname; const f = S.fam.find(x => x.id === b.id); if (f) return 'Familie ' + f.name; const o = (S.org || []).find(x => x.id === b.id); return o ? o.name : ''; }]] },
    // Papierkorb: gelöschte Kontakte mit allem, was an ihnen hing (Kontaktwege, Teilnahmen, Bild …), wiederherstellbar
    korb: { sheet: 'Papierkorb', table: 'tblPapierkorb', cols: [['id', 'Eintrag'], ['datum', 'Gelöscht am', 'd'], ['von', 'Gelöscht von'], ['art', 'Art'], ['name', 'Name'], ['daten', 'Gespeicherte Daten', 'j']] },
    set: { sheet: 'Einstellungen', table: 'tblEinstellungen', cols: [['id', 'Schlüssel'], ['wert', 'Wert', 'j']] }
  };
  const TEIL_COLS = [['id', 'ID'], ['typ', 'Ebene'], ['_name', '(App) Name', 'x', (t, S) => { const p = S.per.find(x => x.id === t.id); if (p) return p.vorname + ' ' + p.nachname; const f = S.fam.find(x => x.id === t.id); return f ? 'Familie ' + f.name : ''; }],
    ['kanal', 'Kanal'], ['datum', 'Versendet am', 'd'], ['rueck', 'Rückmeldung'], ['notiz', 'Notiz']];
  const REST = 'Weitere Daten';
  const LIST_KEYS = ['fam', 'per', 'org', 'kw', 'anl', 'vorg', 'kind', 'log', 'bild', 'korb'];
  // Archivierte Kontakte hält die App getrennt (archP, archF, archO, archKw); in der Mappe stehen sie in ihren Blättern,
  // erkennbar am Vermerk „archiv“ in „Weitere Daten“.
  const ARCH = { per: 'archP', fam: 'archF', org: 'archO', kw: 'archKw' };
  const SKIP_SET = new Set(['teil', ...LIST_KEYS, ...Object.values(ARCH)]);
  const withArch = (S, k) => ARCH[k] && Array.isArray(S[ARCH[k]]) && S[ARCH[k]].length ? (S[k] || []).concat(S[ARCH[k]]) : (S[k] || []);
  const archView = S => { const v = Object.assign({}, S); Object.keys(ARCH).forEach(k => { v[k] = withArch(S, k); }); return v; };
  const teilTable = a => 'tblA_' + String(a.id).replace(/[^A-Za-z0-9]/g, '_');
  const teilSheet = (a, used) => { let n = (a.id + ' ' + (a.name || '')).replace(/[\\/?*[\]:']/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 31); let k = 2; const base = n; while (used && used.has(n)) n = base.slice(0, 28) + ' ' + k++; return n; };

  /* ---------- Hilfen ---------- */
  const isoFromSerial = n => new Date(Date.UTC(1899, 11, 30) + Math.round(n) * 864e5).toISOString().slice(0, 10);
  const serialFromIso = s => { const [y, m, d] = s.split('-').map(Number); return Math.round((Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 864e5); };
  const colLetter = i => { let s = ''; i++; while (i > 0) { const m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); } return s; };
  const colIndex = l => l.split('').reduce((a, c) => a * 26 + c.charCodeAt(0) - 64, 0) - 1;
  const sheetRef = n => "worksheets('" + encodeURIComponent(n.replace(/'/g, "''")) + "')";
  const tableRef = n => "tables('" + encodeURIComponent(n) + "')";
  const headersOf = cols => [...cols.map(c => c[1]), REST];

  function cellOut(type, v) {
    if (v === undefined || v === null || v === '') return '';
    switch (type) {
      case 'd': return /^\d{4}-\d{2}-\d{2}$/.test(v) ? serialFromIso(v) : String(v);
      case 'b': return v ? 'ja' : '';
      case 'n': return v === '' ? '' : Number(v);
      case 'l': return Array.isArray(v) ? v.join('; ') : String(v);
      case 'j': return JSON.stringify(v);
      default: { const t = typeof v === 'string' ? v : String(v);
        // Excel soll Text nicht in Zahl, Datum oder Formel umwandeln (PLZ 01099, Telefonnummern, „=…“)
        return /^[=+\-@]/.test(t) || /^[\d\s.,:/T]+$/.test(t) ? "'" + t : t; }
    }
  }
  function cellIn(type, v) {
    if (v === undefined || v === null) v = '';
    switch (type) {
      case 'd': return typeof v === 'number' && v > 0 ? isoFromSerial(v) : String(v).trim();
      case 'b': return /^(ja|wahr|true|1|x)$/i.test(String(v).trim());
      case 'n': return v === '' ? '' : Number(v);
      case 'l': return String(v).split(/\s*[;,]\s*/).map(x => x.trim()).filter(Boolean);
      case 'j': if (v === '') return undefined; try { return JSON.parse(v); } catch (e) { return String(v); }
      default: return typeof v === 'number' ? String(v) : String(v).replace(/^'/, '').trim();
    }
  }
  function toRow(obj, cols, S) {
    const known = new Set(cols.map(c => c[0]));
    const row = cols.map(([k, , t, fn]) => t === 'x' ? (fn ? String(fn(obj, S) ?? '') : '') : cellOut(t, obj[k]));
    // „kategorie“ ist bei Personen nur die erste Gruppe und wird nicht gespeichert
    const derived = k => k === 'kategorie' && known.has('kreise');
    const rest = {}; Object.keys(obj).forEach(k => { if (!known.has(k) && obj[k] !== undefined && !derived(k)) rest[k] = obj[k]; });
    row.push(Object.keys(rest).length ? JSON.stringify(rest) : '');
    return row;
  }
  function fromRow(vals, hidx, cols) {
    const o = {};
    cols.forEach(([k, h, t]) => { if (t === 'x' || !(h in hidx)) return; const v = cellIn(t, vals[hidx[h]]); if (t === 'b' ? v : (v !== '' && v !== undefined)) o[k] = v; else if (t === 'l') o[k] = []; else if (t !== 'b' && t !== 'j') o[k] = ''; });
    if (REST in hidx && vals[hidx[REST]] !== '' && vals[hidx[REST]] != null) { try { Object.assign(o, JSON.parse(vals[hidx[REST]])); } catch (e) {} }
    if (Array.isArray(o.kreise) && cols.some(c => c[0] === 'kreise')) {
      // ältere Mappen: Spalte „Hauptgruppe“ nur noch lesen, wenn „Gruppen“ leer ist
      if (!o.kreise.length && 'Hauptgruppe' in hidx) { const h = String(vals[hidx.Hauptgruppe] ?? '').trim(); if (h) o.kreise = [h]; }
      o.kategorie = o.kreise[0] || '';
    }
    return o;
  }
  const keyOf = (spec, o) => spec.append ? o.ts + '|' + o.wer + '|' + o.text : o.id;

  /* ---------- Microsoft-Anmeldung ---------- */
  const Auth = {
    app: null, account: null,
    get ready() { return !!CFG.clientId && typeof msal !== 'undefined'; },
    async init() {
      if (!this.ready) return null;
      this.app = new msal.PublicClientApplication({ auth: { clientId: CFG.clientId, authority: CFG.authority, redirectUri: location.origin + location.pathname.replace(/index\.html$/, '') }, cache: { cacheLocation: 'localStorage' } });
      if (this.app.initialize) await this.app.initialize();
      const r = await this.app.handleRedirectPromise();
      this.account = (r && r.account) || this.app.getAllAccounts()[0] || null;
      return this.account;
    },
    login() { return this.app.loginRedirect({ scopes: CFG.scopes, prompt: 'select_account' }); },
    logout() {
      // Abmelden löscht alles, was die App in diesem Browser abgelegt hat (außer der Tag/Nacht-Einstellung)
      try { Object.keys(localStorage).filter(k => /^(kontaktbasis|kb-)/.test(k) && k !== 'kb-modus').forEach(k => localStorage.removeItem(k)); } catch (e) {}
      return this.app.logoutRedirect({ account: this.account });
    },
    // Erneut mit Passwort anmelden (Entsperren nach Inaktivität)
    relogin() { return this.app.loginRedirect({ scopes: CFG.scopes, prompt: 'login', loginHint: this.account && this.account.username }); },
    async token() {
      if (window.KB_TEST_TOKEN) return window.KB_TEST_TOKEN;
      try { return (await this.app.acquireTokenSilent({ scopes: CFG.scopes, account: this.account })).accessToken; }
      catch (e) { if (typeof msal !== 'undefined' && e instanceof msal.InteractionRequiredAuthError) await this.app.acquireTokenRedirect({ scopes: CFG.scopes }); throw e; }
    }
  };

  // Dateien hoch- und herunterladen (Auszug für das Kind, Vorschläge)
  async function callRaw(method, url, bytes, type) {
    const token = await Auth.token();
    const res = await fetch(url, { method, headers: Object.assign({ Authorization: 'Bearer ' + token }, type ? { 'Content-Type': type } : {}), body: bytes || undefined });
    if (!res.ok) { const err = new Error(res.status + ' ' + res.statusText); err.status = res.status; throw err; }
    return method === 'GET' ? res.arrayBuffer() : res.json();
  }
  async function call(method, url, body, attempt = 0) {
    const token = await Auth.token();
    const res = await fetch(url, { method, headers: Object.assign({ Authorization: 'Bearer ' + token }, body ? { 'Content-Type': 'application/json' } : {}), body: body ? JSON.stringify(body) : undefined });
    if ((res.status === 429 || res.status === 503 || res.status === 504) && attempt < 4) {
      await new Promise(r => setTimeout(r, (+res.headers.get('Retry-After') || 2 ** attempt) * 1000));
      return call(method, url, body, attempt + 1);
    }
    if (!res.ok) {
      let msg = res.status + ' ' + res.statusText;
      try { const j = await res.json(); if (j.error) msg = j.error.code + ': ' + j.error.message; } catch (e) {}
      const err = new Error(msg); err.status = res.status; throw err;
    }
    if (res.status === 202 || res.status === 204) return null;
    const txt = await res.text(); return txt ? JSON.parse(txt) : null;
  }

  /* ---------- Mappe ---------- */
  class Workbook {
    constructor(file) { this.file = file; this.item = GRAPH + '/drives/' + encodeURIComponent(file.driveId) + '/items/' + encodeURIComponent(file.itemId); this.base = this.item + '/workbook/'; }
    static async fromShareLink(link) {
      const b64 = btoa(unescape(encodeURIComponent(link.trim()))).replace(/=+$/, '').replace(/\//g, '_').replace(/\+/g, '-');
      const r = await call('GET', GRAPH + '/shares/u!' + b64 + '/driveItem?$select=id,name,parentReference');
      return { driveId: r.parentReference.driveId, itemId: r.id, name: r.name, parentId: r.parentReference.id };
    }
    api(m, p, b) { return call(m, this.base + p, b); }
    async tableNames() { const r = await this.api('GET', 'tables?$select=name'); return new Set(r.value.map(t => t.name)); }
    async sheetNames() { const r = await this.api('GET', 'worksheets?$select=name'); return new Set(r.value.map(t => t.name)); }
    async readTable(name) {
      const r = await this.api('GET', tableRef(name) + '/range?$select=address,values');
      const m = r.address.match(/^'?(.*?)'?!\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$/);
      const sheet = m[1].replace(/''/g, "'"), c0 = colIndex(m[2]), r0 = +m[3];
      const headers = r.values[0].map(v => String(v ?? '').trim()); const hidx = {}; headers.forEach((h, i) => { if (h) hidx[h] = i; });
      return { sheet, c0, r0, headers, hidx, rows: r.values.slice(1) };
    }
    rowAddr(t, i) { return colLetter(t.c0) + (t.r0 + 1 + i) + ':' + colLetter(t.c0 + t.headers.length - 1) + (t.r0 + 1 + i); }
    patchRows(t, i, rows) { const a = colLetter(t.c0) + (t.r0 + 1 + i) + ':' + colLetter(t.c0 + t.headers.length - 1) + (t.r0 + i + rows.length); return this.api('PATCH', sheetRef(t.sheet) + "/range(address='" + a + "')", { values: rows }); }
    patchRow(t, i, vals) { return this.api('PATCH', sheetRef(t.sheet) + "/range(address='" + this.rowAddr(t, i) + "')", { values: [vals] }); }
    addRows(name, rows) { return this.api('POST', tableRef(name) + '/rows/add', { values: rows }); }
    deleteRows(t, i, n) { const a = colLetter(t.c0) + (t.r0 + 1 + i) + ':' + colLetter(t.c0 + t.headers.length - 1) + (t.r0 + i + n); return this.api('POST', sheetRef(t.sheet) + "/range(address='" + a + "')/delete", { shift: 'Up' }); }
    deleteRow(t, i) { return this.api('POST', sheetRef(t.sheet) + "/range(address='" + this.rowAddr(t, i) + "')/delete", { shift: 'Up' }); }
    async createTable(sheet, table, headers, types) {
      await this.api('POST', 'worksheets/add', { name: sheet });
      const last = colLetter(headers.length - 1);
      await this.api('PATCH', sheetRef(sheet) + "/range(address='A1:" + last + "1')", { values: [headers] });
      const t = await this.api('POST', sheetRef(sheet) + '/tables/add', { address: 'A1:' + last + '2', hasHeaders: true });
      await this.api('PATCH', 'tables/' + encodeURIComponent(t.id) + '', { name: table });
      try { await this.api('POST', sheetRef(sheet) + '/freezePanes/freezeRows', { count: 1 }); } catch (e) {}
      if (types) { try { for (let i = 0; i < types.length; i++) { const f = types[i] === 'd' ? 'dd.mm.yyyy' : null; if (!f) continue; const L = colLetter(i);
        await this.api('PATCH', sheetRef(sheet) + "/range(address='" + L + '2:' + L + "1000')", { numberFormat: Array.from({ length: 999 }, () => [f]) }); } } catch (e) {} }
      try { await this.api('POST', sheetRef(sheet) + "/range(address='A1:" + last + "1')/format/autofitColumns"); } catch (e) {}
    }
    async meta() { return call('GET', this.item + '?$select=eTag,lastModifiedDateTime,name,parentReference'); }
  }

  /* ---------- Laden und Speichern ---------- */
  const Store = {
    mode: 'demo', wb: null, file: null, snap: {}, status: 'bereit', lastSaved: null, pending: false, timer: null, busy: null, hooks: null, error: null, user: '',

    async boot() {
      const conn = (() => { try { return JSON.parse(localStorage.getItem(CONN_KEY)); } catch (e) { return null; } })();
      let account = null;
      if (Auth.ready && !window.KB_TEST_TOKEN) { try { account = await Auth.init(); } catch (e) { this.error = 'Anmeldung: ' + e.message; } }
      this.user = (account && (account.name || account.username)) || (window.KB_TEST_TOKEN ? 'Test' : '');
      if (conn && (account || window.KB_TEST_TOKEN)) {
        this.file = conn; this.wb = new Workbook(conn); this.mode = 'graph';
        // Gehört die Mappe dem angemeldeten Konto? Nur dann darf die App schreiben.
        try { const me = await call('GET', GRAPH + '/me/drive?$select=id'); this.owner = me.id === conn.driveId; } catch (e) { this.owner = false; }
        this.readOnly = !this.owner;
        try { window.KB_BOOT_STATE = await this.load(); }
        catch (e) { this.error = 'Mappe konnte nicht geladen werden: ' + e.message; this.mode = 'demo'; window.KB_BOOT_STATE = null; }
      }
      return this.mode;
    },

    async ensureTables() {
      const have = await this.wb.tableNames();
      for (const k of Object.keys(SCHEMA)) { const s = SCHEMA[k]; if (!have.has(s.table)) await this.wb.createTable(s.sheet, s.table, headersOf(s.cols), s.cols.map(c => c[2] || 's')); }
    },

    async load() {
      if (!this.readOnly) await this.ensureTables();
      const S = {}; this.snap = {}; this.tables = {};
      for (const [k, spec] of Object.entries(SCHEMA)) {
        let t;
        try { t = await this.wb.readTable(spec.table); } catch (e) { if (!this.readOnly || e.status !== 404) throw e; t = { hidx: {}, rows: [], headers: [] }; }
        this.tables[k] = t;
        const list = t.rows.map(v => fromRow(v, t.hidx, spec.cols)).filter(o => spec.append ? o.text : o.id);
        if (k === 'set') { list.forEach(o => { S[o.id] = o.wert; }); }
        else S[k] = list;
        this.snap[k] = new Map(list.map(o => [keyOf(spec, o), JSON.stringify(toRow(o, spec.cols.filter(c => c[2] !== 'x'), {}))]));
      }
      // Protokoll: neueste zuerst wie in der App
      S.log.sort((a, b) => String(b.ts).localeCompare(String(a.ts)));
      // Teilnahmen: ein Blatt je Anlass
      S.teil = []; this.snap.teil = {};
      const have = await this.wb.tableNames();
      for (const a of S.anl) {
        const tn = teilTable(a); if (!have.has(tn)) { this.snap.teil[a.id] = new Map(); continue; }
        const t = await this.wb.readTable(tn); if (!a.tab) a.tab = t.sheet;
        const list = t.rows.map(v => Object.assign(fromRow(v, t.hidx, TEIL_COLS), { a: a.id })).filter(o => o.id);
        list.forEach(o => { if (!o.typ) o.typ = a.ebene || (o.id[0] === 'F' ? 'F' : 'P'); });
        S.teil.push(...list);
        this.snap.teil[a.id] = new Map(list.map(o => [o.id, JSON.stringify(toRow(teilObj(o), TEIL_COLS.filter(c => c[2] !== 'x'), {}))]));
      }
      Object.assign(S, emptyDefaults(S));
      // Art der Mappe: Familienmappe (Eltern) oder eigene Mappe eines Kindes; neue Mappen übernehmen die Wahl beim Verbinden
      if (!S.mappenTyp && this.file.typ && !this.readOnly) S.mappenTyp = this.file.typ;
      this.role = this.readOnly ? 'lesen' : (S.mappenTyp === 'kind' ? 'kind' : 'eltern');
      const m = await this.wb.meta(); this.eTag = m.eTag; this.lastSaved = new Date();
      return S;
    },

    schedule(S) {
      if (this.mode !== 'graph') return;
      if (this.readOnly) { this.setStatus('nur lesen, nichts wird gespeichert'); return; }
      this.S = S; this.pending = true; this.setStatus('Änderungen werden gespeichert …');
      clearTimeout(this.timer); this.timer = setTimeout(() => this.flush(), 1200);
    },

    async flush() {
      if (this.busy) { await this.busy; if (this.pending) return this.flush(); return; }
      if (!this.pending) return;
      this.pending = false;
      this.busy = this._write(this.S).then(() => { this.lastSaved = new Date(); this.error = null; this.setStatus(); },
        e => { this.error = e.message; this.pending = true; this.setStatus('Speichern fehlgeschlagen: ' + e.message); clearTimeout(this.timer); this.timer = setTimeout(() => this.flush(), 15000); })
        .finally(() => { this.busy = null; if (!this.error && this.afterWrite) { try { this.afterWrite(); } catch (e) {} } });
      return this.busy;
    },

    async _write(S) {
      const setObjs = Object.keys(S).filter(k => !SKIP_SET.has(k) && S[k] !== undefined && typeof S[k] !== 'function').map(k => ({ id: k, wert: S[k] }));
      const SV = archView(S);
      for (const [k, spec] of Object.entries(SCHEMA)) {
        const objs = k === 'set' ? setObjs : (SV[k] || []);
        await this._writeTable(spec.table, spec, objs, this.snap[k], SV, spec.cols);
      }
      // Teilnahmen je Anlass
      let sheets = null, tables = null;
      for (const a of S.anl) {
        const objs = S.teil.filter(t => t.a === a.id).map(teilObj);
        const snap = this.snap.teil[a.id] || (this.snap.teil[a.id] = new Map());
        const tn = teilTable(a);
        if (!objs.length && !snap.size) continue;
        tables = tables || await this.wb.tableNames();
        if (!tables.has(tn)) {
          sheets = sheets || await this.wb.sheetNames();
          const name = teilSheet(a, sheets); sheets.add(name);
          await this.wb.createTable(name, tn, headersOf(TEIL_COLS), TEIL_COLS.map(c => c[2] || 's')); tables.add(tn);
          a.tab = name; this.snap.anl.delete(a.id); // Blattname im Anlass nachtragen
          await this._writeTable(SCHEMA.anl.table, SCHEMA.anl, S.anl, this.snap.anl, S, SCHEMA.anl.cols);
        }
        await this._writeTable(tn, { cols: TEIL_COLS }, objs, snap, SV, TEIL_COLS);
      }
      // Gelöschte Anlass-Vermerke: ihre Teilnahme-Zeilen leeren (das Blatt bleibt, falls jemand es noch braucht)
      for (const [aid, snap] of Object.entries(this.snap.teil)) {
        if (!snap.size || S.anl.some(a => a.id === aid)) continue;
        tables = tables || await this.wb.tableNames();
        const tn = teilTable({ id: aid });
        if (tables.has(tn)) await this._writeTable(tn, { cols: TEIL_COLS }, [], snap, SV, TEIL_COLS);
        delete this.snap.teil[aid];
      }
      const m = await this.wb.meta(); this.eTag = m.eTag;
    },

    async _writeTable(name, spec, objs, snap, S, cols) {
      const dataCols = cols.filter(c => c[2] !== 'x');
      const cur = new Map(objs.map(o => [keyOf(spec, o), o]));
      const sig = o => JSON.stringify(toRow(o, dataCols, {}));
      const changed = [], added = [], removed = [];
      cur.forEach((o, k) => { if (!snap.has(k)) added.push(k); else if (snap.get(k) !== sig(o)) changed.push(k); });
      if (!spec.append) snap.forEach((v, k) => { if (!cur.has(k)) removed.push(k); });
      if (!changed.length && !added.length && !removed.length) return;
      const t = await this.wb.readTable(name);
      const keyH = cols[0][1], kIdx = t.hidx[keyH];
      const missing = headersOf(cols).filter(h => !(h in t.hidx));
      if (missing.length) throw new Error('Im Blatt „' + t.sheet + '“ fehlen Spalten: ' + missing.join(', '));
      const order = t.headers;
      const lay = row => { const out = order.map(() => ''); headersOf(cols).forEach((h, i) => { out[t.hidx[h]] = row[i]; }); return out; };
      const rowOf = new Map(); const blanks = [];
      t.rows.forEach((v, i) => { const k = spec.append ? [v[t.hidx['Zeitpunkt']], v[t.hidx['bearbeitet von']], v[t.hidx['Änderung']]].join('|') : String(v[kIdx] ?? '').trim(); if (k && k !== '||') rowOf.set(k, i); else blanks.push(i); });
      // Geänderte Zeilen sammeln und zusammenhängende Zeilen in einem Aufruf schreiben (max. 200 Zeilen je Aufruf)
      const put = new Map();
      for (const k of changed) { const i = rowOf.get(k); if (i === undefined) added.push(k); else put.set(i, lay(toRow(cur.get(k), cols, S))); }
      const newRows = [];
      for (const k of added) { const row = lay(toRow(cur.get(k), cols, S)); if (rowOf.has(k)) put.set(rowOf.get(k), row); else if (blanks.length) put.set(blanks.shift(), row); else newRows.push(row); }
      const idx = [...put.keys()].sort((a, b) => a - b);
      for (let j = 0; j < idx.length;) { let e = j; while (e + 1 < idx.length && idx[e + 1] === idx[e] + 1 && e + 1 - j < 200) e++; await this.wb.patchRows(t, idx[j], idx.slice(j, e + 1).map(i => put.get(i))); j = e + 1; }
      changed.concat(added).forEach(k => snap.set(k, sig(cur.get(k))));
      if (newRows.length) for (let i = 0; i < newRows.length; i += 200) await this.wb.addRows(name, newRows.slice(i, i + 200));
      const del = removed.map(k => rowOf.get(k)).filter(i => i !== undefined).sort((a, b) => b - a);
      // Tabelle muss mindestens eine Datenzeile behalten: letzte Zeile leeren statt löschen
      let total = t.rows.length + newRows.length;
      // zusammenhängende Zeilen in einem Aufruf löschen, von unten nach oben
      for (let j = 0; j < del.length;) { let e = j; while (e + 1 < del.length && del[e + 1] === del[e] - 1) e++; const top = del[e], cnt = e - j + 1;
        if (total - cnt >= 1) { await this.wb.deleteRows(t, top, cnt); total -= cnt; }
        else { if (cnt > 1) await this.wb.deleteRows(t, top + 1, cnt - 1); total -= cnt - 1; await this.wb.patchRow(t, top, order.map(() => '')); }
        j = e + 1; }
      removed.forEach(k => snap.delete(k));
    },

    async reloadIfChanged() {
      if (this.mode !== 'graph' || this.pending || this.busy) return false;
      try { const m = await this.wb.meta(); if (m.eTag === this.eTag) return false; } catch (e) { return false; }
      const S = await this.load(); this.hooks && this.hooks.replace(S); return true;
    },

    /* Sicherungskopie der Mappe in OneDrive (Ordner „Kontaktbasis Sicherungen“ neben der Mappe) */
    async backup(keep) {
      if (this.mode !== 'graph') throw new Error('nur mit verbundener Mappe');
      await this.flush();
      const m = await this.wb.meta(); const parent = m.parentReference; const drive = GRAPH + '/drives/' + encodeURIComponent(parent.driveId);
      let folder;
      try { folder = await call('GET', drive + '/items/' + parent.id + ':/Kontaktbasis Sicherungen'); }
      catch (e) { if (e.status !== 404) throw e; folder = await call('POST', drive + '/items/' + parent.id + '/children', { name: 'Kontaktbasis Sicherungen', folder: {}, '@microsoft.graph.conflictBehavior': 'fail' }); }
      const d = new Date(); const z = n => String(n).padStart(2, '0');
      const name = (this.file.name || 'Kontaktbasis.xlsx').replace(/\.xlsx$/i, '') + ' ' + d.getFullYear() + '-' + z(d.getMonth() + 1) + '-' + z(d.getDate()) + ' ' + z(d.getHours()) + z(d.getMinutes()) + '.xlsx';
      await call('POST', this.wb.item + '/copy', { parentReference: { driveId: parent.driveId, id: folder.id }, name });
      if (keep) {
        try {
          const list = await call('GET', drive + '/items/' + folder.id + '/children?$select=id,name,createdDateTime&$top=200');
          const old = list.value.filter(x => /\.xlsx$/i.test(x.name)).sort((a, b) => b.createdDateTime.localeCompare(a.createdDateTime)).slice(keep);
          for (const x of old) await call('DELETE', drive + '/items/' + x.id);
        } catch (e) { /* Aufräumen ist optional */ }
      }
      return name;
    },

    /* Freigaben der Mappe (nur für das Konto, dem sie gehört) */
    async permissions() { const r = await call('GET', this.wb.item + '/permissions'); return r.value || []; },
    async removePermission(id) { return call('DELETE', this.wb.item + '/permissions/' + encodeURIComponent(id)); },
    /* Weitere Dateien neben der Mappe (Auszug, Vorschläge): schreiben, lesen freigeben, über Link lesen */
    async putBeside(name, bytes) {
      const m = await this.wb.meta(); const p = m.parentReference;
      const url = GRAPH + '/drives/' + encodeURIComponent(p.driveId) + '/items/' + encodeURIComponent(p.id) + ':/' + encodeURIComponent(name) + ':/content';
      const r = await callRaw('PUT', url, bytes, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
      return { driveId: p.driveId, id: r.id, name: r.name, webUrl: r.webUrl };
    },
    async inviteRead(f, email, send) {
      const r = await call('POST', GRAPH + '/drives/' + encodeURIComponent(f.driveId) + '/items/' + encodeURIComponent(f.id) + '/invite', { recipients: [{ email }], roles: ['read'], requireSignIn: true, sendInvitation: !!send, message: 'ABC Kontakte: nur lesen' });
      return r && r.value ? r.value : [];
    },
    async filePermissions(f) { const r = await call('GET', GRAPH + '/drives/' + encodeURIComponent(f.driveId) + '/items/' + encodeURIComponent(f.id) + '/permissions'); return r.value || []; },
    async readShared(link) {
      const f = await Workbook.fromShareLink(link);
      const buf = await callRaw('GET', GRAPH + '/drives/' + encodeURIComponent(f.driveId) + '/items/' + encodeURIComponent(f.itemId) + '/content');
      return { file: f, buf };
    },

    async connect(link, typ) {
      const file = await Workbook.fromShareLink(link); if (typ) file.typ = typ;
      localStorage.setItem(CONN_KEY, JSON.stringify(file));
      location.reload();
    },
    disconnect() { localStorage.removeItem(CONN_KEY); location.reload(); },

    setStatus(msg) { this.status = msg || (this.lastSaved ? 'gespeichert ' + this.lastSaved.toLocaleTimeString('de-DE', { hour: '2-digit', minute: '2-digit' }) : 'bereit'); const el = document.getElementById('kbStoreStatus'); if (el) el.textContent = this.status; },

    /* Oberfläche in den Einstellungen */
    panelHtml(esc) {
      const acc = Auth.account; const f = this.file;
      const ROLE = { eltern: 'Eltern: du darfst alles ändern', kind: 'Eigene Mappe eines Kindes', lesen: 'Nur lesen: die Mappe gehört einem anderen Konto' };
      if (this.mode === 'graph') return `<div class="panel"><div class="panel-h"><h3>Mappe in OneDrive</h3><span class="chip ${this.readOnly ? 'gold' : 'ok'}">${this.readOnly ? 'nur lesen' : 'verbunden'}</span></div><div class="rows">
        <div class="row"><div class="grow"><div class="t">${esc(f.name || 'Kontaktbasis.xlsx')}</div><div class="s">Angemeldet als ${esc(this.user)} · ${esc(ROLE[this.role] || '')} · <span id="kbStoreStatus">${esc(this.status)}</span></div></div></div></div>
        <div class="toolbar end"><button class="btn" data-act="kbReload">Neu laden</button><button class="btn" data-act="kbDisconnect">Mappe trennen</button><button class="btn" data-act="kbLogout">Abmelden</button></div></div>`;
      if (!CFG.clientId) return `<div class="panel"><div class="panel-h"><h3>Mappe in OneDrive</h3><span class="chip">Demo</span></div><div class="s">Die App läuft im Demo-Modus mit erfundenen Beispieldaten. Für den Betrieb mit eurer Mappe fehlt noch die Microsoft-Client-ID in <span class="mono">config.js</span> (siehe Anleitung).</div></div>`;
      if (!acc && !window.KB_TEST_TOKEN) return `<div class="panel"><div class="panel-h"><h3>Mappe in OneDrive</h3><span class="chip">nicht angemeldet</span></div><div class="s">Melde dich mit dem Microsoft-Konto an, in dessen OneDrive die Mappe liegt oder für das sie freigegeben ist.</div><div class="toolbar end"><button class="btn primary" data-act="kbLogin">Mit Microsoft anmelden</button></div></div>`;
      if (this.mode !== 'graph') return `<div class="panel"><div class="panel-h"><h3>Mappe in OneDrive</h3><span class="chip">angemeldet</span></div><div class="s">Angemeldet als ${esc(this.user)}. In OneDrive bei der Mappe „Teilen › Link kopieren“ und hier einfügen.</div>${this.error ? `<div class="s" style="color:var(--bad,#b3261e)">${esc(this.error)}</div>` : ''}<div class="addrow"><input type="url" id="kbLink" placeholder="https://1drv.ms/x/… oder https://onedrive.live.com/…" aria-label="Link zur Mappe"><button class="btn primary" data-act="kbConnect">Verbinden</button></div><div class="s" style="margin-top:8px"><label><input type="radio" name="kbTyp" value="familie" checked> Familienmappe der Eltern</label> &nbsp; <label><input type="radio" name="kbTyp" value="kind"> Meine eigene Mappe (Kind)</label></div><div class="s muted">Die Wahl gilt nur für eine neue, leere Mappe. Die App schreibt nur in Mappen, die dem angemeldeten Konto gehören.</div><div class="toolbar end"><button class="btn" data-act="kbLogout">Abmelden</button></div></div>`;
      return `<div class="panel"><div class="panel-h"><h3>Mappe in OneDrive</h3><span class="chip ok">verbunden</span></div><div class="rows">
        <div class="row"><div class="grow"><div class="t">${esc(f.name || 'Kontaktbasis.xlsx')}</div><div class="s">Angemeldet als ${esc(this.user)} · <span id="kbStoreStatus">${esc(this.status)}</span></div></div></div></div>
        <div class="toolbar end"><button class="btn" data-act="kbReload">Neu laden</button><button class="btn" data-act="kbDisconnect">Mappe trennen</button><button class="btn" data-act="kbLogout">Abmelden</button></div></div>`;
    },

    install(h) {
      this.hooks = h;
      Object.assign(h.ACT, {
        kbLogin: () => Auth.login(),
        kbLogout: () => Auth.logout(),
        kbRelogin: () => Auth.relogin(),
        kbConnect: async () => { const v = (document.getElementById('kbLink') || {}).value || ''; if (!v.trim()) { h.toast('Bitte den Link zur Mappe einfügen'); return; } h.toast('Mappe wird verbunden …'); const ty = (document.querySelector('input[name="kbTyp"]:checked') || {}).value; try { await this.connect(v, ty); } catch (e) { h.toast('Verbinden fehlgeschlagen: ' + e.message); } },
        kbDisconnect: () => this.disconnect(),
        kbReload: async () => { await this.flush(); const S = await this.load(); h.replace(S); h.toast('Daten neu geladen'); }
      });
      if (this.mode === 'graph') {
        document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'visible') this.reloadIfChanged().then(r => { if (r) h.toast('Neue Daten aus der Mappe geladen'); }); else this.flush(); });
        window.addEventListener('beforeunload', e => { if (this.pending || this.busy) { this.flush(); e.preventDefault(); e.returnValue = ''; } });
      }
    }
  };

  function teilObj(t) { const o = Object.assign({}, t); delete o.a; return o; }
  function emptyDefaults(S) {
    const T = new Date().toISOString().slice(0, 10);
    const d = {
      fam: [], per: [], org: [], kw: [], anl: [], teil: [], vorg: [], kind: [], log: [], ein: [], bild: [], korb: [],
      kats: ['Familie', 'Freunde'], dupIgn: [], filter: [], lastReview: T,
      sync: { every: { apple: 30, linkedin: 90, stoffels: 7, backup: 7 }, outlook: false, backupLast: '' },
      rechte: { kats: [], elternSehen: false },
      backupPlan: { rhythm: 'woche', behalten: 10, last: T },
      upd: { auto: true, checked: T }, firmAuto: false,
      // Beispieldaten der Demo nie in eine echte Mappe schreiben
      pflegeSeed: true, appleSeed: true, benchSeed: true, waSeed: true, v7Seed: 1, v10Seed: 1, v11Seed: true
    };
    const out = {}; Object.keys(d).forEach(k => { if (S[k] === undefined || S[k] === null || S[k] === '') out[k] = d[k]; });
    return out;
  }

  window.KB_STORE = Store;
  window.KB_SCHEMA = { SCHEMA, TEIL_COLS, REST, headersOf };
  window.KB_STORE_TEST = { toRow, fromRow, cellIn, cellOut, emptyDefaults, teilTable, teilSheet, archView, SKIP_SET };
})();
