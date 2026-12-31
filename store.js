/* Kontaktbasis – Speicherschicht (Version 2)
 *
 * Zwei Betriebsarten:
 *  - Demo:  erfundene Beispieldaten, gespeichert nur in diesem Browser (ohne Anmeldung).
 *  - Mappe: die App liest und schreibt die Excel-Mappe Kontaktbasis.xlsx in OneDrive
 *           über Microsoft Graph. Die Mappe ist die einzige Datenquelle; es gibt keinen Server.
 *           Statt in OneDrive kann sie auch als Google-Tabelle in Google Drive liegen (store-google.js).
 *           Laden, Speichern und Zusammenführen hier gelten für beide Ablageorte.
 *
 * Aufbau der Mappe: je Datenart ein Blatt mit einer benannten Tabelle (SCHEMA unten),
 * je Anlass ein eigenes Blatt mit den Empfängern. Spalten „(App) …“ schreibt die App nur
 * zur Information für Excel-Nutzer, sie werden beim Lesen ignoriert. „Weitere Daten“
 * enthält seltene Felder als JSON.
 *
 * Speichern: Änderungen werden gesammelt und nach kurzer Pause geschrieben. Vor jedem
 * Schreiben liest die App die Tabelle neu und schreibt nur die Zeilen, die sie selbst
 * geändert hat (Zuordnung über die ID). Was jemand anderes zwischenzeitlich geändert hat,
 * bleibt erhalten. Hat jemand dieselbe Zeile inzwischen geändert, schreibt die App sie nicht,
 * sondern zeigt beide Fassungen zur Wahl. Vor dem Schreiben prüft sie außerdem, dass an der
 * Zielposition noch die richtige ID steht (falls jemand in Excel sortiert hat).
 *
 * Offene Änderungen hält die App bis zum erfolgreichen Speichern auch im Gerät (kb-offen-v1),
 * damit sie ohne Netz oder nach dem Wegwischen der App nicht verloren gehen. Abmelden löscht sie.
 */
(function () {
  'use strict';
  const CFG = window.KB_CONFIG || {};
  const GRAPH = 'https://graph.microsoft.com/v1.0';
  const CONN_KEY = 'kb-mappe-v2';
  const OFFEN_KEY = 'kb-offen-v1';
  // Microsoft-Berechtigung: zuerst nur die eigenen Dateien. Das weitere Recht (auch Dateien, die
  // andere Konten freigegeben haben) fordert die App erst an, wenn eine Funktion es braucht.
  const SC_SMALL = CFG.scopes || ['User.Read', 'Files.ReadWrite'];
  const SC_WIDE = CFG.scopesWide || ['User.Read', 'Files.ReadWrite.All'];
  const WIDE_KEY = 'kb-recht-weit';
  const UMZUG_DATEI = 'ABC Kontakte Umzug.json';
  const googleFehler = c => c === 'access_denied' ? 'Bei Google wurde nicht zugestimmt' : c === 'recht_fehlt' ? 'Bei Google fehlt das Häkchen für Google Drive. Bitte neu anmelden und den Zugriff erlauben' : 'Die Anmeldung bei Google hat nicht geklappt (' + c + ')';
  const googleDa = () => !!(window.KB_GOOGLE && window.KB_GOOGLE_MAPPE);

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
    // Nutzungsprotokoll (tools/nutzung.js): nur Ablauf-Namen und Zähler je Monat und Gerät, keine Kontaktdaten
    nutz: { sheet: 'Nutzung', table: 'tblNutzung', cols: [['id', 'Schlüssel'], ['monat', 'Monat', 'd'], ['geraet', 'Gerät'], ['nutzer', 'Nutzer'], ['ablauf', 'Ablauf'], ['anzahl', 'Anzahl', 'n'], ['abbr', 'Abgebrochen', 'n']] },
    // Papierkorb: gelöschte Kontakte mit allem, was an ihnen hing (Kontaktwege, Teilnahmen, Bild …), wiederherstellbar
    korb: { sheet: 'Papierkorb', table: 'tblPapierkorb', cols: [['id', 'Eintrag'], ['datum', 'Gelöscht am', 'd'], ['von', 'Gelöscht von'], ['art', 'Art'], ['name', 'Name'], ['daten', 'Gespeicherte Daten', 'j']] },
    set: { sheet: 'Einstellungen', table: 'tblEinstellungen', cols: [['id', 'Schlüssel'], ['wert', 'Wert', 'j']] }
  };
  const TEIL_COLS = [['id', 'ID'], ['typ', 'Ebene'], ['_name', '(App) Name', 'x', (t, S) => { const p = S.per.find(x => x.id === t.id); if (p) return p.vorname + ' ' + p.nachname; const f = S.fam.find(x => x.id === t.id); return f ? 'Familie ' + f.name : ''; }],
    ['kanal', 'Kanal'], ['datum', 'Versendet am', 'd'], ['rueck', 'Rückmeldung'], ['notiz', 'Notiz']];
  const REST = 'Weitere Daten';
  const LIST_KEYS = ['fam', 'per', 'org', 'kw', 'anl', 'vorg', 'kind', 'log', 'bild', 'korb', 'nutz'];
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
  // Welche Spalten hat eine Tabelle? (für Datumsspalten in Google und beim Umzug)
  const colsOf = name => (Object.values(SCHEMA).find(x => x.table === name) || (/^tblA_/.test(name) ? { cols: TEIL_COLS } : { cols: [] })).cols;
  const gSchema = () => ({ blatt: Object.fromEntries(Object.values(SCHEMA).map(x => [x.sheet, x.table])), datum: new Set([...Object.values(SCHEMA).flatMap(x => x.cols), ...TEIL_COLS].filter(c => c[2] === 'd').map(c => c[1])) });
  const sheetRef = n => "worksheets('" + encodeURIComponent(n.replace(/'/g, "''")) + "')";
  const tableRef = n => "tables('" + encodeURIComponent(n) + "')";
  const headersOf = cols => [...cols.map(c => c[1]), REST];

  function cellOut(type, v) {
    if (v === undefined || v === null || v === '') return '';
    switch (type) {
      // 29.2. ohne Jahr: 1900 war kein Schaltjahr, als Zahl würde daraus der 1.3., deshalb als Text
      case 'd': if (v === '1900-02-29') return "'29.02."; return /^\d{4}-\d{2}-\d{2}$/.test(v) ? serialFromIso(v) : String(v);
      case 'b': return v ? 'ja' : '';
      case 'n': return v === '' ? '' : Number(v);
      case 'l': return Array.isArray(v) ? v.join('; ') : String(v);
      case 'j': return JSON.stringify(v);
      default: { const t = typeof v === 'string' ? v : String(v);
        // Excel soll Text nicht in Zahl, Datum oder Formel umwandeln (PLZ 01099, Telefonnummern, „=…“)
        return /^[=+\-@]/.test(t) || /^[\d\s.,:/T]+$/.test(t) ? "'" + t : t; }
    }
  }
  /* Gruppennamen mit Komma oder Strichpunkt wieder ganz machen (Fund 29.12.2026: beim Laden wurde am Komma getrennt).
     Bruchstücke, die hintereinander stehen und zusammen eine bekannte Gruppe ergeben, werden diese Gruppe. Gibt es jedes Stück selbst
     als Gruppe und deutet keine offene Klammer auf einen Bruch, bleiben sie getrennt. Eine von Hand mit Kommas getippte Liste wird geteilt. */
  const grpStuecke = g => g.split(/[;,]/).map(x => x.trim()).filter(Boolean);
  const grpBruch = x => (x.match(/\(/g) || []).length !== (x.match(/\)/g) || []).length;
  function gruppenGanz(list, kats) {
    kats = kats || []; const da = new Set(kats), out = []; let l = [...(list || [])];
    l = l.flatMap(g => !da.has(g) && /[;,]/.test(g) && grpStuecke(g).every(x => da.has(x)) ? grpStuecke(g) : [g]);
    const lang = kats.filter(k => /[;,]/.test(k)).map(k => [k, grpStuecke(k)]).filter(([, t]) => t.length > 1 && (t.some(grpBruch) || !t.every(x => da.has(x)))).sort((a, b) => b[1].length - a[1].length);
    for (let i = 0; i < l.length;) {
      // eine Stelle kann selbst noch ein Komma enthalten, deshalb wird der zusammengesetzte Rest verglichen
      let n = 0; const t = lang.find(([, t]) => { let k = 0, j = i; while (k < t.length && j < l.length) { const s = grpStuecke(l[j]); if (!s.length || s.some((x, m) => x !== t[k + m])) return false; k += s.length; j++; } n = j - i; return k === t.length; });
      if (t) { out.push(t[0]); i += n; } else out.push(l[i++]);
    }
    // Umsortiert oder einzeln entfernt: Ein Stück mit offener Klammer, das nur zu einer Gruppe passt, verrät den Bruch auch ohne seine Nachbarn
    let r = [...new Set(out)];
    r.filter(x => grpBruch(x)).forEach(x => { if (!r.includes(x)) return; const z = lang.filter(([k, t]) => k !== x && t.includes(x)); if (z.length !== 1) return;
      const [k, t] = z[0], alle = t.every(y => r.includes(y)), weg = new Set(t.filter(y => alle || grpBruch(y) || !da.has(y)));
      r = [...new Set(r.map(y => y === x ? k : y))].filter(y => y === k || !weg.has(y)); });
    return r;
  }
  function cellIn(type, v) {
    if (v === undefined || v === null) v = '';
    switch (type) {
      case 'd': return typeof v === 'number' && v > 0 ? isoFromSerial(v) : /^'?29\.02\.$/.test(String(v).trim()) ? '1900-02-29' : String(v).trim();
      case 'b': return /^(ja|wahr|true|1|x)$/i.test(String(v).trim());
      case 'n': return v === '' ? '' : Number(v);
      case 'l': return String(v).split(';').map(x => x.trim()).filter(Boolean); // nie am Komma: „Dienstleister (Arzt, Handwerk, Steuer)“ ist eine Gruppe
      case 'j': if (v === '') return undefined; try { return JSON.parse(v); } catch (e) { return String(v); }
      default: return typeof v === 'number' ? String(v) : String(v).replace(/^'/, '').trim();
    }
  }
  const ZELLE_MAX = 32000;
  function toRow(obj, cols, S) {
    const known = new Set(cols.map(c => c[0]));
    const row = cols.map(([k, , t, fn]) => t === 'x' ? (fn ? String(fn(obj, S) ?? '') : '') : cellOut(t, obj[k]));
    // „kategorie“ ist bei Personen nur die erste Gruppe und wird nicht gespeichert
    const derived = k => k === 'kategorie' && known.has('kreise');
    const rest = {}; Object.keys(obj).forEach(k => { if (!known.has(k) && obj[k] !== undefined && !derived(k)) rest[k] = obj[k]; });
    let j = Object.keys(rest).length ? JSON.stringify(rest) : '';
    // Excel nimmt höchstens 32.767 Zeichen je Zelle, sonst scheitert das ganze Speichern. Bei übergroßen Vorgängen im Eingang entfällt
    // zuerst die Kopie des Originals (nur für „Neu erkennen“), dann die Rohfassung je Zeile. Die Vorschläge selbst bleiben vollständig.
    if (j.length > ZELLE_MAX && rest.roh) { delete rest.roh; j = JSON.stringify(rest); }
    if (j.length > ZELLE_MAX && Array.isArray(rest.items)) j = JSON.stringify(Object.assign({}, rest, { items: rest.items.map(i => { const o = Object.assign({}, i); if (o.roh !== o.neu) delete o.roh; return o; }) }));
    row.push(j);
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
  // Fingerabdruck einer Zeile, so wie sie nach dem Schreiben aus Excel zurückkommt (Text ohne Leerraum am Rand,
  // Datum als Zahl, Apostroph vor Zahlen weg). So gilt die eigene, gerade geschriebene Zeile nie als fremde Änderung.
  function sigN(o, cols) {
    const dc = cols.filter(c => c[2] !== 'x'); const hidx = {}; headersOf(dc).forEach((h, i) => { hidx[h] = i; });
    const back = fromRow(toRow(o, dc, {}).map(v => typeof v === 'string' ? v.replace(/^'/, '') : v), hidx, dc);
    return JSON.stringify(toRow(back, dc, {}));
  }

  /* ---------- Gleichzeitige Änderungen zusammenführen ----------
     basis = Stand beim Laden, fremd = Mappe jetzt, meine = dieses Gerät. Jedes Feld für sich: was nur einer geändert hat, gilt. */
  const basisOf = (snapSig, cols) => { if (!snapSig) return {}; const dc = cols.filter(c => c[2] !== 'x'); const hidx = {}; headersOf(dc).forEach((h, i) => { hidx[h] = i; });
    try { return fromRow(JSON.parse(snapSig).map(v => typeof v === 'string' ? v.replace(/^'/, '') : v), hidx, dc); } catch (e) { return {}; } };
  const leer = v => v === undefined || v === null || v === '' || v === false || (Array.isArray(v) && !v.length);
  const stabil = v => Array.isArray(v) ? v.map(stabil) : v && typeof v === 'object' ? Object.fromEntries(Object.keys(v).filter(k => v[k] !== undefined).sort().map(k => [k, stabil(v[k])])) : typeof v === 'string' ? v.trim() : v;
  const gleich = (a, b) => (leer(a) && leer(b)) || JSON.stringify(stabil(a)) === JSON.stringify(stabil(b));
  const istObj = v => !!v && typeof v === 'object' && !Array.isArray(v);
  // Liste: Einträge mit id werden über die id zugeordnet, sonst über den Inhalt. Fremdes Hinzufügen und Entfernen gilt zusätzlich zum eigenen.
  function mergeList(b, f, m) {
    const mitId = [b, f, m].every(l => l.every(x => istObj(x) && x.id !== undefined));
    const key = x => mitId ? String(x.id) : JSON.stringify(stabil(x));
    const B = new Map(b.map(x => [key(x), x])), F = new Map(f.map(x => [key(x), x])), M = new Map(m.map(x => [key(x), x]));
    const out = [];
    M.forEach((x, k) => { if (B.has(k) && !F.has(k) && gleich(B.get(k), x)) return; // fremd entfernt
      out.push(mitId && F.has(k) ? mergeVal(B.get(k), F.get(k), x) : x); });
    // fremd neu: hinter dem Eintrag einsortieren, nach dem es dort steht
    let vor = null; F.forEach((x, k) => { if (!M.has(k) && (!B.has(k) || (mitId && !gleich(B.get(k), x)))) { const i = vor === null ? -1 : out.findIndex(y => key(y) === vor); out.splice(vor !== null && i < 0 ? out.length : i + 1, 0, x); } vor = k; });
    return out;
  }
  // Wert zusammenführen; haben beide denselben Einzelwert verschieden geändert, gilt die eigene Fassung
// Blätter, in denen jede Nummer nur einmal vorkommen darf (Kontakte)
  const EINDEUTIG = new Set(['per', 'fam', 'org']);
  function mergeVal(b, f, m) {
    if (gleich(f, m) || gleich(f, b)) return m;
    if (gleich(m, b)) return f;
    if (Array.isArray(f) && Array.isArray(m)) return mergeList(Array.isArray(b) ? b : [], f, m);
    if (istObj(f) && istObj(m)) { const o = {}, B = istObj(b) ? b : {}; new Set([...Object.keys(m), ...Object.keys(f)]).forEach(k => { const v = mergeVal(B[k], f[k], m[k]); if (v !== undefined) o[k] = v; }); return o; }
    return m;
  }
  // Aus den Kontaktwegen oder Gruppen abgeleitet: rechnet die App selbst neu, nie ein Streitfall
  const ABGELEITET = { per: ['kategorie', 'email', 'mobil'], fam: ['strasse', 'plz', 'ort', 'email', 'festnetz'] };
  const NEUER = ['geprueft', 'letzter']; // Datum: das spätere gilt
  // Zeile zusammenführen: { neu: Ergebnis mit eigener Fassung bei Streit, streit: Felder, die beide verschieden geändert haben }
  function mergeRow(k0, b, f, m) {
    const neu = Object.assign({}, m), streit = [];
    new Set([...Object.keys(f), ...Object.keys(m), ...Object.keys(b)]).forEach(k => {
      if (gleich(f[k], m[k]) || gleich(f[k], b[k])) return;
      const nimm = v => { if (v === undefined) delete neu[k]; else neu[k] = v; };
      if (gleich(m[k], b[k])) return nimm(f[k]);
      if ((ABGELEITET[k0] || []).includes(k)) return;
      if (NEUER.includes(k) && f[k] && m[k]) return nimm(f[k] > m[k] ? f[k] : m[k]);
      if ((Array.isArray(f[k]) || leer(f[k])) && (Array.isArray(m[k]) || leer(m[k])) && (Array.isArray(f[k]) || Array.isArray(m[k]))) return nimm(mergeList(Array.isArray(b[k]) ? b[k] : [], f[k] || [], m[k] || []));
      streit.push(k);
    });
    if (Array.isArray(neu.kreise) && 'kategorie' in neu) neu.kategorie = neu.kreise[0] || '';
    return { neu, streit };
  }
  const ersetze = (ziel, neu) => { Object.keys(ziel).forEach(k => { if (!(k in neu)) delete ziel[k]; }); Object.assign(ziel, neu); };

  /* ---------- Zugangs-IDs ---------- */
  // Mit einer Client-ID erkennen Microsoft (m) und Google (g) die App. Beide lassen sich in der App eintragen; ohne Eintrag
  // gilt die Vorgabe aus config.js. Eine neue ID gilt erst als bewährt, wenn der Dienst damit geantwortet hat. Kennt er sie
  // nicht, bleibt die Person auf seiner Fehlerseite stehen. Beim nächsten Öffnen gilt dann wieder die vorige ID, sonst käme
  // niemand mehr in die App.
  const IDS_KEY = 'kb-zugangs-ids', LINK_KEY = 'kb-zugangs-link', VORGABE = { m: CFG.clientId || '', g: CFG.googleClientId || '' };
  const ID_MUSTER = { m: /(?:^|[^0-9a-f-])([0-9a-f]{8}-(?:[0-9a-f]{4}-){3}[0-9a-f]{12})(?![0-9a-f-])/i, g: /(?:^|[^0-9a-z-])(\d+-[a-z0-9]+\.apps\.googleusercontent\.com)(?![a-z0-9.-])/i };
  const Ids = {
    lies() { try { return JSON.parse(localStorage.getItem(IDS_KEY)) || {}; } catch (e) { return {}; } },
    schreib(o) { try { localStorage.setItem(IDS_KEY, JSON.stringify(o)); } catch (e) {} },
    finde(d, text) { const m = String(text || '').match(ID_MUSTER[d]); return m ? m[1].toLowerCase() : ''; },
    // Eigener Eintrag dieses Geräts, leer = Vorgabe
    eigen(d) { if (d === 'm') return this.finde('m', this.lies().m); const G = window.KB_GOOGLE, z = G ? G.zugang() : {}; return z.eigen ? z.clientId : ''; },
    aktiv(d) { return this.eigen(d) || VORGABE[d]; },
    leg(d, id, am) { if (d === 'm') { const o = this.lies(); o.m = id; this.schreib(o); return; } const G = window.KB_GOOGLE; if (G) { G.setzeZugang({ clientId: id, email: G.zugang().email, am }); G.vergiss(); } },
    setze(d, id, am) {
      const war = this.aktiv(d); if ((id || VORGABE[d]) === war) return false;
      const o = this.lies(), alt = o.probe && o.probe[d] ? o.probe[d].alt : this.eigen(d);
      o.probe = Object.assign({}, o.probe, { [d]: { alt, war: !!(alt || VORGABE[d]) } }); if (o.falsch) delete o.falsch[d];
      if (!id || id === VORGABE[d] || id === alt) delete o.probe[d]; // zurück zu einer bewährten ID
      this.schreib(o); this.leg(d, id === VORGABE[d] ? '' : id, am); return true;
    },
    hinaus(d) { const o = this.lies(); if (o.probe && o.probe[d]) { o.probe[d].weg = Date.now(); this.schreib(o); } },
    zurueck(d) { const o = this.lies(); if (o.probe && o.probe[d] && o.probe[d].weg) { delete o.probe[d].weg; this.schreib(o); } },
    bewaehrt(d) { const o = this.lies(); if (!(o.probe && o.probe[d]) && !(o.falsch && o.falsch[d])) return; if (o.probe) delete o.probe[d]; if (o.falsch) delete o.falsch[d]; this.schreib(o); },
    gescheitert(d) {
      const o = this.lies(), p = o.probe && o.probe[d]; if (!p) return;
      o.falsch = Object.assign({}, o.falsch, { [d]: this.aktiv(d) }); this.meldung = d;
      if (p.war) delete o.probe[d]; else delete p.weg; // ohne vorige ID bleibt der Eintrag zum Verbessern stehen
      this.schreib(o); if (p.war) this.leg(d, p.alt);
    },
    falsch(d) { return (this.lies().falsch || {})[d] || ''; },
    text(d) { const n = d === 'g' ? 'Google' : 'Microsoft';
      return this.aktiv(d) === this.falsch(d) ? 'Die Anmeldung bei ' + n + ' kam nicht zurück. Hat ' + n + ' einen Fehler gezeigt, bitte die Zugangs-IDs prüfen.' : 'Mit der neuen ID hat die Anmeldung bei ' + n + ' nicht geklappt. Es gilt wieder die vorige.'; },
    // Beim Öffnen: Kam die Person mit einer Antwort zurück?
    start() {
      const G = window.KB_GOOGLE, p = this.lies().probe || {}, unbekannt = f => /unauthorized_client|invalid_client|invalid_request|unsupported_response_type/.test(f);
      if (G) { G.hinaus = () => this.hinaus('g');
        if (G.rueck && unbekannt(G.rueck.fehler)) this.gescheitert('g');
        else if (G.rueck) { let c = null; try { c = JSON.parse(localStorage.getItem(CONN_KEY)); } catch (e) {} if (c && c.art === 'google') this.zurueck('g'); else this.bewaehrt('g'); } // mit Mappe in Google erst, wenn sie sich öffnen lässt
        else if (p.g && p.g.weg) this.gescheitert('g'); }
      const f = (location.hash.match(/[#&]error=([^&]*)/) || [])[1];
      if (f && unbekannt(f)) this.gescheitert('m'); else if (f || /[#&]code=/.test(location.hash)) this.zurueck('m'); else if (p.m && p.m.weg) this.gescheitert('m');
      CFG.clientId = this.aktiv('m');
      this.nimmLink();
    },
    // Einrichtungslink für andere Geräte: beide IDs hinter dem #, sie gehen also an keinen Server
    link() { return location.origin + location.pathname.replace(/index\.html$/, '') + '#zugang=' + [this.aktiv('m'), this.aktiv('g')].join(','); },
    nimmLink() { if (!/^#zugang=/.test(location.hash)) return false; try { sessionStorage.setItem(LINK_KEY, location.hash); } catch (e) {} history.replaceState(null, '', location.pathname + location.search); return true; },
    // Alles entfernen, was die App in diesem Browser abgelegt hat. Tag/Nacht und die Zugangs-IDs bleiben, sonst ginge die nächste Anmeldung nicht.
    raeumeGeraet() {
      const G = window.KB_GOOGLE, z = G ? G.zugang() : {};
      try { Object.keys(localStorage).filter(k => /^(kontaktbasis|kb-)/.test(k) && k !== 'kb-modus' && k !== IDS_KEY).forEach(k => localStorage.removeItem(k)); } catch (e) {}
      if (z.eigen) G.setzeZugang({ clientId: z.clientId, am: z.am });
    }
  };
  Ids.start();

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
      if (r && r.account) Ids.bewaehrt('m');
      return this.account;
    },
    wideOn() { try { return localStorage.getItem(WIDE_KEY) === '1'; } catch (e) { return false; } },
    scopes() { return this.wideOn() ? SC_WIDE : SC_SMALL; },
    // Weiteres Recht anfordern. Microsoft fragt dabei einmal um Zustimmung (Seite lädt neu).
    async widen() {
      if (this.wideOn()) return false;
      try { localStorage.setItem(WIDE_KEY, '1'); } catch (e) {}
      if (window.KB_TEST_TOKEN || !this.app) return true;
      try { await this.app.acquireTokenSilent({ scopes: SC_WIDE, account: this.account }); return true; }
      catch (e) { Ids.hinaus('m'); await this.app.acquireTokenRedirect({ scopes: SC_WIDE, account: this.account }); throw new Error('Microsoft fragt nach der Zustimmung für freigegebene Dateien'); }
    },
    login() { Ids.hinaus('m'); return this.app.loginRedirect({ scopes: this.scopes(), prompt: 'select_account' }); },
    logout() {
      Ids.raeumeGeraet();
      return this.app.logoutRedirect({ account: this.account });
    },
    // Erneut mit Passwort anmelden (Entsperren nach Inaktivität)
    relogin() { Ids.hinaus('m'); return this.app.loginRedirect({ scopes: this.scopes(), prompt: 'login', loginHint: this.account && this.account.username }); },
    async token() {
      if (window.KB_TEST_TOKEN) return window.KB_TEST_TOKEN;
      try { const t = (await this.app.acquireTokenSilent({ scopes: this.scopes(), account: this.account })).accessToken; Ids.bewaehrt('m'); return t; }
      catch (e) {
        // Stilles Erneuern klappt nicht (abgelaufen, neue Berechtigung, oder Safari blockiert das unsichtbare Fenster):
        // dann über die Microsoft-Seite neu holen. Höchstens einmal pro Minute, damit keine Schleife entsteht.
        const code = String(e && (e.errorCode || e.code) || '');
        const interaktiv = (typeof msal !== 'undefined' && e instanceof msal.InteractionRequiredAuthError) ||
          /monitor_window_timeout|block_iframe_reload|login_required|interaction_required|consent_required|no_tokens_found|token_renewal_error/.test(code);
        let zuletzt = 0; try { zuletzt = +sessionStorage.getItem('kb-auth-umleitung') || 0; } catch (x) {}
        if (interaktiv && Date.now() - zuletzt > 60e3) {
          try { sessionStorage.setItem('kb-auth-umleitung', String(Date.now())); } catch (x) {}
          Ids.hinaus('m'); await this.app.acquireTokenRedirect({ scopes: this.scopes(), account: this.account, loginHint: this.account && this.account.username });
        }
        throw e;
      }
    },
    // Zugriff auf die Outlook-Kontakte: eigenes Recht, nur für den Abgleich (tools/abgleich.js) und erst, wenn jemand ihn einrichtet.
    // still: nie die Seite verlassen; geht es nicht ohne Rückfrage, Fehler mit code 'anmelden'
    async kontakte(still) {
      const scopes = CFG.scopesKontakte || [], ok = an => { try { if (an) localStorage.setItem('kb-ms-kontakte', '1'); else localStorage.removeItem('kb-ms-kontakte'); } catch (e) {} };
      if (window.KB_TEST_TOKEN) { ok(true); return window.KB_TEST_TOKEN; }
      // Mappe in Google Drive: Microsoft ist dann vielleicht noch gar nicht angemeldet
      if (this.app && !this.account && scopes.length && !still) { ok(false); await this.app.loginRedirect({ scopes, prompt: 'select_account' }); }
      if (!this.app || !this.account || !scopes.length) throw Object.assign(new Error('Dafür bitte zuerst bei Microsoft anmelden'), { code: 'anmelden' });
      try { const r = await this.app.acquireTokenSilent({ scopes, account: this.account }); ok(true); return r.accessToken; }
      catch (e) {
        const netz = /network|timed_out|post_request_failed/.test(String(e && (e.errorCode || e.code) || ''));
        if (netz && still) throw Object.assign(new Error('Keine Verbindung zu Microsoft'), { code: 'netz' });
        ok(false);
        if (!still) await this.app.acquireTokenRedirect({ scopes, account: this.account, loginHint: this.account.username });
        throw Object.assign(new Error('Microsoft braucht noch einmal deine Zustimmung für die Kontakte'), { code: 'anmelden' });
      }
    },
    kontakteDa() { try { return localStorage.getItem('kb-ms-kontakte') === '1' && (!!this.account || !!window.KB_TEST_TOKEN); } catch (e) { return false; } },
    konto() { return this.account && this.account.username || ''; }
  };

  // Dateien hoch- und herunterladen (Auszug für das Kind, Vorschläge)
  async function callRaw(method, url, bytes, type, again) {
    const token = await Auth.token();
    const res = await fetch(url, { method, headers: Object.assign({ Authorization: 'Bearer ' + token }, type ? { 'Content-Type': type } : {}), body: bytes || undefined });
    if (res.status === 403 && !again && await Auth.widen()) return callRaw(method, url, bytes, type, true);
    if (!res.ok) { const err = new Error(res.status + ' ' + res.statusText); err.status = res.status; throw err; }
    return method === 'GET' ? res.arrayBuffer() : res.json();
  }
  async function call(method, url, body, attempt = 0, hdr = null, full = false) {
    const token = await Auth.token();
    const res = await fetch(url, { method, headers: Object.assign({ Authorization: 'Bearer ' + token }, body ? { 'Content-Type': 'application/json' } : {}, hdr || {}), body: body ? JSON.stringify(body) : undefined });
    if ((res.status === 429 || res.status === 503 || res.status === 504) && attempt < 4) {
      await new Promise(r => setTimeout(r, (+res.headers.get('Retry-After') || 2 ** attempt) * 1000));
      return call(method, url, body, attempt + 1, hdr, full);
    }
    if (res.status === 403 && attempt < 5 && await Auth.widen()) return call(method, url, body, 5, hdr, full);
    if (!res.ok) {
      let msg = res.status + ' ' + res.statusText, code = '';
      try { const j = await res.json(); if (j.error) { code = j.error.code || ''; msg = code + ': ' + j.error.message; } } catch (e) {}
      const err = new Error(msg); err.status = res.status; err.code = code; throw err;
    }
    // Kopieren in OneDrive antwortet mit 202 und der Adresse, unter der man den Fortschritt abfragt
    if (full) return { status: res.status, location: res.headers.get('Location') || '' };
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
    // Excel-Sitzung: Excel hält die Mappe zwischen den Aufrufen offen, das spart viel Zeit
    async startSession(persist) {
      try { const r = await call('POST', this.base + 'createSession', { persistChanges: !!persist }); this.sid = r && r.id; this.sidAt = Date.now(); }
      catch (e) { this.sid = null; }
      return !!this.sid;
    }
    hdr() { if (this.sid) this.sidAt = Date.now(); return this.sid ? { 'workbook-session-id': this.sid } : null; }
    async api(m, p, b) {
      if (this.sid && Date.now() - this.sidAt > 4 * 60e3) this.sid = null; // Sitzungen laufen nach 5 Minuten Pause ab
      try { return await call(m, this.base + p, b, 0, this.hdr()); }
      catch (e) { if (this.sid && /session/i.test((e.code || '') + ' ' + e.message)) { this.sid = null; return call(m, this.base + p, b); } throw e; }
    }
    async tableNames() { const r = await this.api('GET', 'tables?$select=name'); return new Set(r.value.map(t => t.name)); }
    async sheetNames() { const r = await this.api('GET', 'worksheets?$select=name'); return new Set(r.value.map(t => t.name)); }
    static parseRange(r) {
      const m = r.address.match(/^'?(.*?)'?!\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$/);
      const sheet = m[1].replace(/''/g, "'"), c0 = colIndex(m[2]), r0 = +m[3];
      const headers = r.values[0].map(v => String(v ?? '').trim()); const hidx = {}; headers.forEach((h, i) => { if (h) hidx[h] = i; });
      return { sheet, c0, r0, headers, hidx, rows: r.values.slice(1) };
    }
    async readTable(name) { return Workbook.parseRange(await this.api('GET', tableRef(name) + '/range?$select=address,values')); }
    // Mehrere Tabellen in einer Anfrage lesen (Graph-Batch, je 20). Klappt das nicht, parallel einzeln.
    async readTables(names) {
      const out = {}; if (!names.length) return out;
      const rel = this.base.slice(GRAPH.length);
      const one = async n => { try { out[n] = await this.readTable(n); } catch (e) { out[n] = e; } };
      try {
        for (let i = 0; i < names.length; i += 20) {
          const part = names.slice(i, i + 20); const h = this.hdr();
          const r = await call('POST', GRAPH + '/$batch', { requests: part.map((n, j) => Object.assign({ id: String(j), method: 'GET', url: rel + tableRef(n) + '/range?$select=address,values' }, h ? { headers: h } : {})) });
          const again = [];
          (r.responses || []).forEach(x => { const n = part[+x.id];
            if (x.status === 200 && x.body && x.body.values) out[n] = Workbook.parseRange(x.body);
            else if (x.status === 404) { const e = new Error('ItemNotFound'); e.status = 404; out[n] = e; }
            else again.push(n); });
          part.forEach(n => { if (!(n in out) && !again.includes(n)) again.push(n); });
          await Promise.all(again.map(one));
        }
      } catch (e) {
        const rest = names.filter(n => !(n in out));
        for (let i = 0; i < rest.length; i += 4) await Promise.all(rest.slice(i, i + 4).map(one));
      }
      return out;
    }
    // ID-Spalte an bestimmten Zeilen lesen (Prüfung vor dem Schreiben)
    async readKeys(t, kIdx, i, n) {
      const L = colLetter(t.c0 + kIdx);
      const r = await this.api('GET', sheetRef(t.sheet) + "/range(address='" + L + (t.r0 + 1 + i) + ':' + L + (t.r0 + i + n) + "')?$select=values");
      return (r.values || []).map(v => String(v[0] ?? '').trim());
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
    content() { return callRaw('GET', this.item + '/content'); }
  }

  /* ---------- Umzug zwischen OneDrive und Google Drive ----------
     Überträgt alle Tabellen und vergleicht danach Zelle für Zelle. Was fehlt oder abweicht, trägt die App selbst nach und
     prüft erneut. Erst ohne jede Abweichung, und wenn sich die Quelle dabei nicht mehr geändert hat, gilt der Umzug. */
  // Vergleich wie beim Lesen der App: Leerraum am Rand, Zeilenende und das Textzeichen von Excel sind kein Unterschied
  const zn = v => v === undefined || v === null ? '' : typeof v === 'string' ? v.replace(/^'/, '').replace(/\r\n?/g, '\n').trim() : v;
  const zeile = v => JSON.stringify(v.map(zn));
  const voll = v => v.some(x => zn(x) !== '');
  // Was fehlt im Ziel, was steht dort zu viel oder falsch? (soll: Zeilen der Quelle, ist: Tabelle im Ziel)
  function abweichung(soll, ist) {
    const offen = new Map(); soll.forEach(v => { const k = zeile(v); offen.set(k, (offen.get(k) || 0) + 1); });
    const falsch = []; ist.rows.forEach((v, i) => { if (!voll(v)) return; const k = zeile(v), n = offen.get(k); if (n) offen.set(k, n - 1); else falsch.push(i); });
    const fehlt = []; soll.slice().reverse().forEach(v => { const k = zeile(v), n = offen.get(k); if (n) { offen.set(k, n - 1); fehlt.unshift(v); } });
    return { fehlt, falsch };
  }
  async function uebertrage(quelle, ziel, melde) {
    const zelleZiel = v => { const w = typeof v === 'string' ? v.replace(/^'/, '').replace(/\r\n?/g, '\n') : v ?? ''; return ziel.google || typeof w !== 'string' ? w : cellOut('s', w); };
    let nachgetragen = 0, zeilen = 0, namen = [];
    for (let runde = 0; runde < 6; runde++) {
      const stand = (await quelle.meta()).eTag;
      namen = [...await quelle.tableNames()];
      const Q = await quelle.readTables(namen);
      for (const n of namen) if (Q[n] instanceof Error) throw Q[n];
      // leere und selbst angelegte Google-Blätter (keine Anlass-Spalten) gehören nicht zur App
      namen = namen.filter(n => Q[n].headers.some(Boolean) && !(quelle.google && /^tblA_/.test(n) && !Q[n].headers.includes('Ebene')));
      const da = await ziel.tableNames();
      const neu = namen.filter(n => !da.has(n)).map(n => { const c = colsOf(n); return { sheet: Q[n].sheet, table: n, headers: Q[n].headers, types: Q[n].headers.map(h => (c.find(x => x[1] === h) || [])[2] || 's') }; });
      if (neu.length && ziel.createTables) await ziel.createTables(neu);
      else for (let i = 0; i < neu.length; i++) { melde('Blätter werden angelegt: ' + (i + 1) + ' von ' + neu.length); await ziel.createTable(neu[i].sheet, neu[i].table, neu[i].headers, neu[i].types); }
      let ab = 0, erst = runde === 0; zeilen = 0;
      const Z = await ziel.readTables(namen);
      for (let i = 0; i < namen.length; i++) {
        const n = namen[i], z = Z[n]; if (z instanceof Error) throw z;
        melde((erst ? 'Übertragen: ' : 'Vergleichen: ') + (i + 1) + ' von ' + namen.length);
        if (JSON.stringify(z.headers) !== JSON.stringify(Q[n].headers)) { const e = new Error('Im Blatt „' + Q[n].sheet + '“ stimmen die Spalten nicht überein'); throw e; }
        const soll = Q[n].rows.filter(voll); zeilen += soll.length;
        const { fehlt, falsch } = abweichung(soll, z); if (!fehlt.length && !falsch.length) continue;
        ab += Math.max(fehlt.length, falsch.length);
        const ersetzt = falsch.splice(0, Math.min(falsch.length, fehlt.length));
        for (const j of ersetzt) await ziel.patchRow(z, j, fehlt.shift().map(zelleZiel));
        for (const j of falsch.reverse()) await ziel.patchRow(z, j, z.headers.map(() => ''));
        // in Paketen: höchstens 200 Zeilen und rund 1,5 MB (Bilder)
        let paket = [], gross = 0;
        const ab_ = async () => { if (paket.length) await ziel.addRows(n, paket); paket = []; gross = 0; };
        for (const v of fehlt) { const w = v.map(zelleZiel), g = JSON.stringify(w).length; if (paket.length >= 200 || gross + g > 15e5) await ab_(); paket.push(w); gross += g; }
        await ab_();
      }
      if (!erst) nachgetragen += ab;
      if (!erst && !ab && (await quelle.meta()).eTag === stand) return { tabellen: namen.length, zeilen, nachgetragen };
    }
    throw new Error('Quelle und Ziel stimmen nach mehreren Versuchen noch nicht überein');
  }

  /* ---------- Laden und Speichern ---------- */
  const Store = {
    mode: 'demo', wb: null, file: null, snap: {}, status: 'bereit', lastSaved: null, pending: false, gen: 0, streit: new Set(), timer: null, busy: null, hooks: null, error: null, user: '',

    async boot() {
      const conn = (() => { try { return JSON.parse(localStorage.getItem(CONN_KEY)); } catch (e) { return null; } })();
      let account = null;
      if (Auth.ready && !window.KB_TEST_TOKEN) { try { account = await Auth.init(); } catch (e) { this.error = 'Anmeldung: ' + e.message; } }
      if (conn && conn.art === 'google') return this.bootGoogle(conn);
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

    /* ---------- Google als Ablageort ---------- */
    get google() { return !!(this.file && this.file.art === 'google'); },
    get ort() { return this.google ? 'Google Drive' : 'OneDrive'; },
    get anbieter() { return this.google ? 'Google' : 'Microsoft'; },
    async bootGoogle(conn) {
      const G = window.KB_GOOGLE; this.file = conn; this.user = conn.konto || '';
      const zurueck = G.rueck && ['mappe', 'entsperren'].includes(G.rueck.zweck) && G.rueck;
      if (zurueck && zurueck.ansicht && !location.hash) history.replaceState(null, '', zurueck.ansicht);
      if (!G.hat(G.RECHT.drive)) {
        if (navigator.onLine === false) this.error = 'keine Internetverbindung';
        else if (!zurueck && this.googleStill()) return new Promise(() => {}); // Seite wechselt kurz zu Google und lädt neu
        else this.error = zurueck && zurueck.fehler && !/_required$/.test(zurueck.fehler) ? googleFehler(zurueck.fehler) : 'Bitte neu bei Google anmelden';
        this.neuAnmelden = true; return this.mode;
      }
      this.wb = new window.KB_GOOGLE_MAPPE(conn, gSchema()); this.mode = 'graph';
      try {
        const k = await window.KB_GOOGLE_MAPPE.konto(); this.user = k.name; G.merkeKonto(k.email);
        const m = await this.wb.meta(); this.owner = !!m.file.ownedByMe; this.readOnly = !this.owner;
        if (conn.konto !== k.name || conn.name !== m.name) { conn.konto = k.name; conn.name = m.name; localStorage.setItem(CONN_KEY, JSON.stringify(conn)); }
        window.KB_BOOT_STATE = await this.load(); Ids.bewaehrt('g');
      } catch (e) { if (e.status === 404) Ids.gescheitert('g'); this.error = 'Mappe konnte nicht geladen werden: ' + (e.status === 404 ? 'in diesem Google-Konto nicht gefunden. Ist es das richtige Konto?' : e.message); this.neuAnmelden = true; this.mode = 'demo'; window.KB_BOOT_STATE = null; }
      return this.mode;
    },
    // Neuen Zugang ohne Rückfrage holen: Seite wechselt kurz zu Google. Höchstens einmal pro Minute, damit keine Schleife entsteht.
    googleStill() {
      const G = window.KB_GOOGLE; let zuletzt = 0; try { zuletzt = +sessionStorage.getItem('kb-google-still') || 0; } catch (e) {}
      if (!G.zugang().clientId || Ids.falsch('g') === G.zugang().clientId || Date.now() - zuletzt < 60e3) return false;
      try { sessionStorage.setItem('kb-google-still', String(Date.now())); } catch (e) { return false; }
      this.umleitung = true; G.anmelden({ zweck: 'mappe', rechte: [G.RECHT.drive], still: true, ansicht: location.hash }); return true;
    },
    // Liegt alles noch nicht Gespeicherte sicher in diesem Gerät, sodass die Seite neu laden darf?
    offenSicher() {
      if (!this.pending) return true;
      this.keepOffen(this.S, true); let o = null; try { o = JSON.parse(localStorage.getItem(OFFEN_KEY)); } catch (e) {}
      return !this.offenN || !!(o && o.item === this.file.itemId);
    },
    // Zugang im laufenden Betrieb erneuern: nie mitten in einer Eingabe, und nur wenn Offenes sicher im Gerät liegt
    googleErneuern(jetzt) {
      if (!this.google || window.KB_GOOGLE.hat(window.KB_GOOGLE.RECHT.drive) || navigator.onLine === false) return false;
      if (this.hooks && this.hooks.ruhig && !this.hooks.ruhig()) return false;
      if (!jetzt && Date.now() - (this.eingabe || 0) < 8000) return false;
      if (!this.offenSicher()) return false;
      if (jetzt) { this.umleitung = true; window.KB_GOOGLE.anmelden({ zweck: 'mappe', rechte: [window.KB_GOOGLE.RECHT.drive], ansicht: location.hash }); return true; }
      return this.googleStill();
    },
    googleLogin(zweck, waehlen) {
      const G = window.KB_GOOGLE;
      if (!G.zugang().clientId) { this.idsDlg(() => this.googleLogin(zweck, waehlen)); return; }
      this.umleitung = true; G.anmelden({ zweck, rechte: [G.RECHT.drive], waehlen, ansicht: location.hash });
    },

    // Umzug: legt am anderen Ort eine neue Mappe an und füllt sie. Die bisherige Mappe wird nur gelesen.
    async umziehen(melde) {
      if (this.mode !== 'graph' || this.readOnly) throw new Error('Nur mit eigener Mappe möglich');
      await this.flush();
      if (this.pending || this.streit.size || this.error) throw new Error('Erst müssen alle Änderungen gespeichert sein');
      const G = window.KB_GOOGLE, quelle = this.wb, alt = this.file, d = new Date(), z = n => String(n).padStart(2, '0');
      let ziel, neu;
      melde('Neue Mappe wird angelegt …');
      if (!this.google) {
        const Q = await quelle.readTables(Object.values(SCHEMA).map(x => x.table));
        const start = Object.values(SCHEMA).filter(x => Q[x.table] && !(Q[x.table] instanceof Error)).map(x => ({ sheet: Q[x.table].sheet, table: x.table, headers: Q[x.table].headers, types: Q[x.table].headers.map(h => (x.cols.find(c => c[1] === h) || [])[2] || 's') }));
        ziel = await window.KB_GOOGLE_MAPPE.neu((alt.name || 'Kontaktbasis').replace(/\.xlsx$/i, ''), gSchema(), start);
        const k = await window.KB_GOOGLE_MAPPE.konto(); G.merkeKonto(k.email);
        neu = { art: 'google', itemId: ziel.id, name: ziel.file.name, konto: k.name };
      } else {
        const X = window.XLSX, b = X.utils.book_new(); X.utils.book_append_sheet(b, X.utils.aoa_to_sheet([['Mappe der App ABC Kontakte, aus Google Drive übernommen am ' + z(d.getDate()) + '.' + z(d.getMonth() + 1) + '.' + d.getFullYear()]]), 'Info');
        const name = (alt.name || 'Kontaktbasis') + ' aus Google ' + z(d.getDate()) + '.' + z(d.getMonth() + 1) + '.' + d.getFullYear() + '.xlsx';
        const f = await callRaw('PUT', GRAPH + '/me/drive/root:/' + encodeURIComponent(name) + ':/content?@microsoft.graph.conflictBehavior=rename', new Uint8Array(X.write(b, { type: 'array', bookType: 'xlsx' })), 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
        neu = { driveId: f.parentReference.driveId, itemId: f.id, name: f.name, parentId: f.parentReference.id };
        ziel = new Workbook(neu); await ziel.startSession(true);
      }
      let r;
      try {
        r = await uebertrage(quelle, ziel, melde);
        // Seit der letzten Prüfung darf hier nichts Neues entstanden sein
        if (this.pending || this.busy) { await this.flush(); r = await uebertrage(quelle, ziel, melde); }
        if (ziel.google) await ziel.vermerk({ abcKontakte: 'mappe' });
      } catch (e) {
        try { if (ziel.google) await ziel.papierkorb(); else await call('DELETE', ziel.item); } catch (x) {}
        throw e;
      }
      // Andere Geräte, die noch die alte Mappe öffnen, sollen vom Umzug erfahren. Die alte Mappe selbst bleibt unverändert.
      try { await this.umzugVermerken({ von: alt.itemId, nach: neu, am: d.toISOString() }); } catch (e) { r.ohneVermerk = true; }
      localStorage.setItem(CONN_KEY, JSON.stringify(neu)); localStorage.removeItem(OFFEN_KEY);
      try { sessionStorage.setItem('kb-umzug', JSON.stringify(Object.assign(r, { ort: neu.art === 'google' ? 'Google Drive' : 'OneDrive' }))); } catch (e) {}
      this.umleitung = true; return r;
    },
    async umzugVermerken(v) {
      if (this.google) return this.wb.vermerk({ abcUmzug: v.nach.itemId, abcUmzugAm: v.am });
      return this.putBeside(UMZUG_DATEI, new TextEncoder().encode(JSON.stringify(v)), 'application/json');
    },
    // Ist diese Mappe inzwischen umgezogen (auf einem anderen Gerät)?
    async umzugPruefen() {
      try {
        if (this.google) { const a = (this.wb.info || {}).appProperties || {}; return a.abcUmzug ? { am: a.abcUmzugAm, ort: 'OneDrive', nach: null } : null; }
        const p = (await this.wb.meta()).parentReference;
        const l = await call('GET', GRAPH + '/drives/' + encodeURIComponent(p.driveId) + '/items/' + encodeURIComponent(p.id) + "/children?$select=id,name&$filter=name eq '" + UMZUG_DATEI + "'");
        const f = (l.value || []).find(x => x.name === UMZUG_DATEI); if (!f) return null;
        const v = JSON.parse(new TextDecoder().decode(await callRaw('GET', GRAPH + '/drives/' + encodeURIComponent(p.driveId) + '/items/' + encodeURIComponent(f.id) + '/content')));
        return v.von === this.file.itemId && v.nach && v.nach.art === 'google' ? { am: v.am, ort: 'Google Drive', nach: v.nach } : null;
      } catch (e) { return null; }
    },
    // Auf diesem Gerät zur umgezogenen Mappe wechseln
    async umstellen(v) {
      await this.flush(); if (this.pending || this.offenN) throw new Error('Auf diesem Gerät sind Änderungen noch nicht gespeichert');
      this.umleitung = true;
      if (v.nach) { localStorage.setItem(CONN_KEY, JSON.stringify(v.nach)); location.reload(); } else this.disconnect();
    },
    async neueGoogleMappe() {
      const w = await window.KB_GOOGLE_MAPPE.neu('Kontaktbasis', gSchema(), Object.values(SCHEMA).map(x => ({ sheet: x.sheet, table: x.table, headers: headersOf(x.cols), types: x.cols.map(c => c[2] || 's') })));
      await w.vermerk({ abcKontakte: 'mappe' });
      localStorage.setItem(CONN_KEY, JSON.stringify({ art: 'google', itemId: w.id, name: w.file.name })); location.reload();
    },

    async ensureTables(have) {
      if (this.wb.createTables) { const neu = Object.values(SCHEMA).filter(x => !have.has(x.table)); if (neu.length) await this.wb.createTables(neu.map(x => ({ sheet: x.sheet, table: x.table, headers: headersOf(x.cols), types: x.cols.map(c => c[2] || 's') }))); neu.forEach(x => have.add(x.table)); return; }
      for (const k of Object.keys(SCHEMA)) { const s = SCHEMA[k]; if (!have.has(s.table)) { await this.wb.createTable(s.sheet, s.table, headersOf(s.cols), s.cols.map(c => c[2] || 's')); have.add(s.table); } }
    },

    // Mappe lesen. Der bisherige Stand (snap) wird erst ersetzt, wenn alles da ist: Bricht das Laden ab, bleibt die App arbeitsfähig.
    // still: nur übernehmen, wenn hier währenddessen niemand etwas geändert hat (sonst null)
    async load(still) {
      const t0 = Date.now(), gen = this.gen;
      // Eine Excel-Sitzung für Laden und Speichern (schreibt direkt in die Mappe)
      if (!this.wb.sid) await this.wb.startSession(!this.readOnly);
      const have = await this.wb.tableNames();
      if (!this.readOnly) await this.ensureTables(have);
      const S = {}, snap = {}, tables = {};
      // Alle Tabellen gebündelt lesen statt nacheinander
      const got = await this.wb.readTables(Object.values(SCHEMA).map(s => s.table).filter(n => have.has(n)));
      for (const [k, spec] of Object.entries(SCHEMA)) {
        let t = got[spec.table];
        if (!t) { if (!this.readOnly) throw new Error('Tabelle ' + spec.table + ' fehlt'); t = { hidx: {}, rows: [], headers: [] }; }
        else if (t instanceof Error) { if (!this.readOnly || t.status !== 404) throw t; t = { hidx: {}, rows: [], headers: [] }; }
        if (EINDEUTIG.has(k)) await this.nummernTrennen(k, spec, t);
        tables[k] = t;
        const list = t.rows.map(v => fromRow(v, t.hidx, spec.cols)).filter(o => spec.append ? o.text : o.id);
        if (k === 'set') { list.forEach(o => { S[o.id] = o.wert; }); }
        else S[k] = list;
        snap[k] = new Map(list.map(o => [keyOf(spec, o), sigN(o, spec.cols)]));
      }
      // Protokoll: neueste zuerst wie in der App
      S.log.sort((a, b) => String(b.ts).localeCompare(String(a.ts)));
      // Teilnahmen: ein Blatt je Anlass
      S.teil = []; snap.teil = {};
      const tgot = await this.wb.readTables(S.anl.map(teilTable).filter(n => have.has(n)));
      for (const a of S.anl) {
        const tn = teilTable(a); if (!have.has(tn)) { snap.teil[a.id] = new Map(); continue; }
        const t = tgot[tn]; if (t instanceof Error) throw t; if (!a.tab) a.tab = t.sheet;
        const list = t.rows.map(v => Object.assign(fromRow(v, t.hidx, TEIL_COLS), { a: a.id })).filter(o => o.id);
        list.forEach(o => { if (!o.typ) o.typ = a.ebene || (o.id[0] === 'F' ? 'F' : 'P'); });
        S.teil.push(...list);
        snap.teil[a.id] = new Map(list.map(o => [o.id, sigN(teilObj(o), TEIL_COLS)]));
      }
      Object.assign(S, emptyDefaults(S));
      // Der Stand der Mappe (snap) bleibt, wie er ist: so schreibt das nächste Speichern die heile Fassung zurück
      this.grpGeheilt = 0; const kn = (S.kats || []).filter(k => typeof k === 'string');
      S.per.forEach(p => { if (!Array.isArray(p.kreise)) return; const g = gruppenGanz(p.kreise, kn); if (g.join('|') !== p.kreise.join('|')) { p.kreise = g; p.kategorie = g[0] || ''; this.grpGeheilt++; } });
      // Art der Mappe: Familienmappe (Eltern) oder eigene Mappe eines Kindes; neue Mappen übernehmen die Wahl beim Verbinden
      if (!S.mappenTyp && this.file.typ && !this.readOnly) S.mappenTyp = this.file.typ;
      this.role = this.readOnly ? 'lesen' : (S.mappenTyp === 'kind' ? 'kind' : 'eltern');
      const m = await this.wb.meta();
      if (m.file && m.file.trashed) throw new Error('Die Mappe liegt im Papierkorb von Google Drive. Bitte dort wiederherstellen.');
      if (still && (this.gen !== gen || this.pending || this.busy)) return null;
      const alt = this.snap; this.fremd = !gleicherStand(alt, snap);
      this.snap = snap; this.tables = tables; this.sent = {}; this.eTag = m.eTag; this.lastSaved = new Date();
      this.loadMs = Date.now() - t0;
      this.restored = this.restoreOffen(S);
      return S;
    },

    /* Zwei verschiedene Kontakte mit derselben Nummer (früher auf zwei Geräten zugleich angelegt, Zeile in Excel kopiert): Die App fände
       immer nur den ersten. Der spätere bekommt eine eigene Nummer, auf jedem Gerät dieselbe. Nur lesend: nur für die Anzeige. */
    async nummernTrennen(k, spec, t) {
      const kIdx = t.hidx[spec.cols[0][1]]; if (kIdx === undefined) return;
      const nr = v => String(v[kIdx] ?? '').trim(), da = new Set(t.rows.map(nr)), erste = new Map();
      for (let i = 0; i < t.rows.length; i++) {
        const id = nr(t.rows[i]); if (!id) continue; if (!erste.has(id)) { erste.set(id, i); continue; }
        let n = 1; while (da.has(id + '0' + n)) n++; const neu = id + '0' + n;
        const name = v => { const o = fromRow(v, t.hidx, spec.cols); return o.name || [o.vorname, o.nachname].filter(Boolean).join(' ') || o.id; };
        if (!this.readOnly) {
          try { if (((await this.wb.readKeys(t, kIdx, i, 1))[0] || '') !== id) return; // gerade umsortiert: beim nächsten Laden
            await this.wb.patchRow(t, i, t.headers.map((h, c) => c === kIdx ? neu : null)); }
          catch (e) { console.error(e); return; }
        }
        (this.doppelt = this.doppelt || []).push({ alt: name(t.rows[erste.get(id)]), neu: name(t.rows[i]) });
        da.add(neu); erste.set(neu, i); t.rows[i][kIdx] = neu;
      }
    },

    /* ---------- Offene Änderungen im Gerät halten ---------- */
    sigOf(o, cols) { return sigN(o, cols); },
    setObjsOf(S) { return Object.keys(S).filter(k => !SKIP_SET.has(k) && S[k] !== undefined && typeof S[k] !== 'function').map(k => ({ id: k, wert: S[k] })); },
    // Was ist gegenüber dem letzten Stand der Mappe geändert? (je Tabelle: geänderte/neue Objekte, gelöschte Schlüssel)
    diff(S) {
      const out = {}; let n = 0;
      const one = (key, spec, objs, snap, cols) => {
        if (!snap) return; const put = [], del = []; const seen = new Set();
        objs.forEach(o => { const k = keyOf(spec, o); seen.add(k); if (snap.get(k) !== this.sigOf(o, cols)) put.push(o); });
        if (!spec.append) snap.forEach((v, k) => { if (!seen.has(k)) del.push(k); });
        if (put.length || del.length) { const basis = {}; put.map(o => keyOf(spec, o)).concat(del).forEach(k => { if (snap.has(k)) basis[k] = snap.get(k); }); out[key] = { put, del, basis }; n += put.length + del.length; }
      };
      const SV = archView(S);
      for (const [k, spec] of Object.entries(SCHEMA)) one(k, spec, k === 'set' ? this.setObjsOf(S) : (SV[k] || []), this.snap[k], spec.cols);
      (S.anl || []).forEach(a => one('teil:' + a.id, { cols: TEIL_COLS }, (S.teil || []).filter(x => x.a === a.id).map(teilObj), this.snap.teil && this.snap.teil[a.id] || new Map(), TEIL_COLS));
      return { tables: out, n };
    },
    // sofort: nach dem Speichern gleich aufräumen. Sonst spielt ein Nachladen, das direkt danach beginnt, den älteren Zwischenstand wieder ein.
    keepOffen(S, sofort) {
      clearTimeout(this.keepT);
      const tu = () => {
        try { const d = this.diff(S); this.offenN = d.n;
          if (d.n) { const o = { item: this.file.itemId, at: new Date().toISOString(), tables: d.tables };
            try { localStorage.setItem(OFFEN_KEY, JSON.stringify(o)); }
            catch (e) { Object.values(o.tables).forEach(t => { delete t.basis; }); localStorage.setItem(OFFEN_KEY, JSON.stringify(o)); } } // Speicher knapp: ohne Ausgangsstand
          else localStorage.removeItem(OFFEN_KEY);
        } catch (e) {}
        this.setStatus(this.statusMsg);
      };
      if (sofort) tu(); else this.keepT = setTimeout(tu, 250);
    },
    restoreOffen(S) {
      let o = null; try { o = JSON.parse(localStorage.getItem(OFFEN_KEY)); } catch (e) {}
      if (!o || o.item !== this.file.itemId || !o.tables || this.readOnly) return 0;
      let n = 0;
      for (const [key, d] of Object.entries(o.tables)) {
        // Hat inzwischen jemand anderes dieselben Einträge geändert, gilt der Ausgangsstand von damals als bekannt:
        // das Speichern führt dann beide Fassungen zusammen oder fragt, statt die fremde zu überschreiben.
        const sn = key.startsWith('teil:') ? this.snap.teil[key.slice(5)] : this.snap[key]; if (sn && d.basis) Object.entries(d.basis).forEach(([k, v]) => sn.set(k, v));
        if (key === 'set') { d.put.forEach(x => { S[x.id] = x.wert; n++; }); d.del.forEach(id => { delete S[id]; n++; }); continue; }
        if (key.startsWith('teil:')) { const aid = key.slice(5);
          d.put.forEach(x => { const i = S.teil.findIndex(y => y.a === aid && y.id === x.id); const v = Object.assign({}, x, { a: aid }); if (i < 0) S.teil.push(v); else S.teil[i] = v; n++; });
          d.del.forEach(id => { const i = S.teil.findIndex(y => y.a === aid && y.id === id); if (i >= 0) { S.teil.splice(i, 1); n++; } }); continue; }
        const spec = SCHEMA[key]; if (!spec || !Array.isArray(S[key])) continue;
        d.put.forEach(x => { const i = S[key].findIndex(y => keyOf(spec, y) === keyOf(spec, x)); if (i < 0) S[key].push(x); else S[key][i] = x; n++; });
        d.del.forEach(k => { const i = S[key].findIndex(y => keyOf(spec, y) === k); if (i >= 0) { S[key].splice(i, 1); n++; } });
      }
      if (n) { this.S = S; this.gen++; this.pending = true; }
      return n;
    },

    schedule(S) {
      if (this.mode !== 'graph') return;
      if (this.readOnly) { this.setStatus('nur lesen, nichts wird gespeichert'); if (this.hooks && this.hooks.nurLesen) this.hooks.nurLesen(); return; }
      this.S = S; this.gen++; this.pending = true; this.pendSince = this.pendSince || Date.now(); this.setStatus('Änderungen werden gespeichert …');
      this.keepOffen(S);
      clearTimeout(this.timer); this.timer = setTimeout(() => this.flush(), 1200);
    },

    async flush() {
      if (this.busy) { await this.busy; if (this.pending) return this.flush(); return; }
      if (!this.pending) return;
      this.pending = false;
      this.busy = this._write(this.S).then(() => { this.lastSaved = new Date(); this.error = null; if (!this.pending) this.pendSince = 0; this.keepOffen(this.S, true); this.setStatus(); if (this.nachlesen) { this.nachlesen = false; setTimeout(this.nach || (() => this.reloadIfChanged()), 50); } },
        e => { this.error = navigator.onLine === false ? 'keine Internetverbindung' : e instanceof TypeError ? 'keine Verbindung zu ' + this.anbieter : e.message; this.pending = true; this.keepOffen(this.S); this.setStatus(e.moved ? e.message : 'Speichern fehlgeschlagen: ' + this.error); clearTimeout(this.timer); this.timer = setTimeout(() => this.flush(), e.moved ? 1500 : 15000); if (e.code === 'anmelden') this.googleErneuern(); })
        .finally(() => { this.busy = null; if (!this.error && this.afterWrite) { try { this.afterWrite(); } catch (e) {} } });
      return this.busy;
    },

    async _write(S) {
      const setObjs = this.setObjsOf(S);
      this.conf = []; this.merged = 0;
      // Hat inzwischen jemand anderes gespeichert? Dann den alten Änderungsstempel behalten: danach liest die App dessen Änderungen nach.
      const vorher = this.eTag, m0 = await this.wb.meta(), fremd = !!vorher && m0.eTag !== vorher;
      // Archivierte Kontakte stehen in denselben Blättern wie die aktiven
      const SV = archView(S);
      for (const [k, spec] of Object.entries(SCHEMA)) {
        const objs = k === 'set' ? setObjs : (SV[k] || []);
        await this._writeTable(spec.table, spec, objs, this.snap[k], SV, spec.cols, k, k === 'set' ? (id, neu) => { S[id] = neu.wert; } : null);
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
        await this._writeTable(tn, { cols: TEIL_COLS }, objs, snap, SV, TEIL_COLS, 'teil', (id, neu) => { const x = S.teil.find(t => t.a === a.id && t.id === id); if (x) ersetze(x, Object.assign({}, neu, { a: a.id })); });
      }
      // Gelöschte Anlass-Vermerke: ihre Teilnahme-Zeilen leeren (das Blatt bleibt, falls jemand es noch braucht)
      for (const [aid, snap] of Object.entries(this.snap.teil)) {
        if (!snap.size || S.anl.some(a => a.id === aid)) continue;
        tables = tables || await this.wb.tableNames();
        const tn = teilTable({ id: aid });
        if (tables.has(tn)) await this._writeTable(tn, { cols: TEIL_COLS }, [], snap, SV, TEIL_COLS);
        delete this.snap.teil[aid];
      }
      const m = await this.wb.meta(); if (!fremd) this.eTag = m.eTag; this.sent = {};
      this.nachlesen = fremd;
      if (this.conf.length && this.hooks && this.hooks.conflict) { const c = this.conf; this.conf = []; this.hooks.conflict(c); }
    },

    /* Konflikt auflösen: 'mappe' übernimmt die Fassung aus der Mappe, 'meine' schreibt die eigene */
    resolve(c, wahl) {
      const S = this.S || (this.hooks && this.hooks.state && this.hooks.state()); const spec = SCHEMA[c.k]; const snap = this.snap[c.k];
      if (!S || !spec || !snap) return;
      this.streit.delete(c.k + '|' + c.id);
      // archivierte Kontakte liegen in eigener Liste (archP …)
      let list = S[c.k]; let i = list.findIndex(o => keyOf(spec, o) === c.id);
      if (i < 0 && ARCH[c.k] && Array.isArray(S[ARCH[c.k]])) { const j = S[ARCH[c.k]].findIndex(o => keyOf(spec, o) === c.id); if (j >= 0) { list = S[ARCH[c.k]]; i = j; } }
      if (wahl === 'mappe') {
        if (c.theirs) { if (i >= 0) list[i] = c.theirs; else list.push(c.theirs); snap.set(c.id, c.roh || this.sigOf(c.theirs, spec.cols)); }
        else { if (i >= 0) list.splice(i, 1); snap.delete(c.id); }
      } else {
        // eigene Fassung: Stand der Mappe als bekannt merken, dann normal schreiben
        if (c.theirs) snap.set(c.id, c.roh || this.sigOf(c.theirs, spec.cols)); else snap.delete(c.id);
      }
      this.schedule(S);
    },

    async _writeTable(name, spec, objs, snap, S, cols, k0, setz) {
      const dataCols = cols.filter(c => c[2] !== 'x');
      const cur = new Map(objs.map(o => [keyOf(spec, o), o]));
      const sig = o => sigN(o, cols);
      // Was dieses Gerät an die Zeilen schon geschickt hat (auch wenn die Antwort ausblieb): keine fremde Änderung
      const sent = (this.sent || (this.sent = {}))[name] || (this.sent[name] = new Map());
      const mark = ks => ks.forEach(k => { const o = cur.get(k); if (!o) return; const st = sent.get(k) || new Set(); st.add(sig(o)); sent.set(k, st); });
      const changed = [], added = [], removed = [];
      cur.forEach((o, k) => { if (!snap.has(k)) added.push(k); else if (snap.get(k) !== sig(o)) changed.push(k); });
      if (!spec.append) snap.forEach((v, k) => { if (!cur.has(k)) removed.push(k); });
      // Einträge, zu denen noch eine Entscheidung offen ist, ruhen bis dahin
      if (k0 && this.streit.size) [changed, added, removed].forEach(l => { for (let j = l.length - 1; j >= 0; j--) if (this.streit.has(k0 + '|' + l[j])) l.splice(j, 1); });
      if (!changed.length && !added.length && !removed.length) return;
      const t = await this.wb.readTable(name);
      const keyH = cols[0][1], kIdx = t.hidx[keyH];
      const missing = headersOf(cols).filter(h => !(h in t.hidx));
      if (missing.length) throw new Error('Im Blatt „' + t.sheet + '“ fehlen Spalten: ' + missing.join(', '));
      const order = t.headers;
      // Eigene Spalten der Person in vorhandenen Zeilen nie anfassen: null heißt bei Excel und Google „Zelle unverändert lassen“
      const lay = (row, alt) => { const out = order.map(() => alt ? null : ''); headersOf(cols).forEach((h, i) => { out[t.hidx[h]] = row[i]; }); return out; };
      const rowOf = new Map(); const blanks = [];
      t.rows.forEach((v, i) => { const k = spec.append ? [v[t.hidx['Zeitpunkt']], v[t.hidx['bearbeitet von']], v[t.hidx['Änderung']]].join('|') : String(v[kIdx] ?? '').trim(); if (k && k !== '||') rowOf.set(k, i); else blanks.push(i); });
      // Leere Zeilen nur in einer noch leeren Tabelle füllen. Sonst immer anhängen: Zwei Geräte könnten im selben Moment dieselbe leere Zeile nehmen
      if (rowOf.size) blanks.length = 0;
      // Gleichzeitige Änderungen: Sieht die Zeile in der Mappe anders aus als beim Laden, hat jemand anderes sie
      // inzwischen geändert. Dann nichts überschreiben, sondern beide Fassungen zur Wahl stellen.
      // Erst feldweise zusammenführen: Hat jeder etwas anderes geändert, gilt beides, ohne Rückfrage. Nur wenn beide
      // dasselbe Feld verschieden geändert haben, entscheidet die Person (Einstellungen und Teilnahmen: eigene Fassung).
      if (!spec.append && k0 && k0 !== 'vorg' && k0 !== 'nutz') {
        for (const list of [changed, added]) for (let j = list.length - 1; j >= 0; j--) {
          const k = list[j], i = rowOf.get(k); if (i === undefined) continue;
          const theirs = fromRow(t.rows[i], t.hidx, cols), s = sig(theirs); if (s === snap.get(k)) continue;
          const mine = cur.get(k); if (s === sig(mine)) { snap.set(k, s); list.splice(j, 1); continue; }
          if (sent.has(k) && sent.get(k).has(s)) { snap.set(k, s); continue; }
          const basis = basisOf(snap.get(k), cols); let r;
          if (k0 === 'set') r = { neu: { id: k, wert: mergeVal(basis.wert, theirs.wert, mine.wert) }, streit: [] };
          else r = mergeRow(k0, basis, theirs, mine);
          if (r.streit.length && k0 !== 'teil') { const f2 = Object.assign({}, r.neu); r.streit.forEach(x => { if (theirs[x] === undefined) delete f2[x]; else f2[x] = theirs[x]; });
            ersetze(mine, r.neu); this.conf.push({ k: k0, id: k, mine, theirs: f2, roh: s }); this.streit.add(k0 + '|' + k); list.splice(j, 1); continue; }
          if (setz) { setz(k, r.neu); cur.set(k, r.neu); } else ersetze(mine, r.neu);
          this.merged++; snap.set(k, s); if (sig(cur.get(k)) === s) list.splice(j, 1);
        }
        if (!changed.length && !added.length && !removed.length) return;
      }
      if (!spec.append && k0 && k0 !== 'set' && k0 !== 'teil') {
        const isConf = k => { const i = rowOf.get(k); const was = snap.get(k);
          if (i === undefined) return was !== undefined && removed.indexOf(k) < 0 ? { theirs: null } : null; // in der Mappe gelöscht
          const theirs = fromRow(t.rows[i], t.hidx, cols); const s = sig(theirs);
          if (s === was) return null;
          if (cur.has(k) && s === sig(cur.get(k))) { snap.set(k, s); return null; } // schon gleich
          if (sent.has(k) && sent.get(k).has(s)) { snap.set(k, s); return null; } // eigene frühere Fassung
          return { theirs }; };
        for (const list of [changed, removed]) for (let j = list.length - 1; j >= 0; j--) {
          const k = list[j]; const c = isConf(k); if (!c) continue;
          this.conf.push({ k: k0, id: k, mine: cur.get(k) || null, theirs: c.theirs }); this.streit.add(k0 + '|' + k); list.splice(j, 1);
        }
        if (!changed.length && !added.length && !removed.length) return;
      }
      // Geänderte Zeilen sammeln und zusammenhängende Zeilen in einem Aufruf schreiben (max. 200 Zeilen je Aufruf)
      // keyAt: welche Zeile zu welchem Eintrag gehört, damit der Schnappschuss nach jedem geschriebenen Block stimmt
      const put = new Map(), keyAt = new Map();
      for (const k of changed) { const i = rowOf.get(k); if (i === undefined) added.push(k); else { put.set(i, lay(toRow(cur.get(k), cols, S), true)); keyAt.set(i, k); } }
      const newRows = [], newKeys = [], ganz = new Set(); // ganz: bisher leere Zeilen, vollständig schreiben
      for (const k of added) { const row = lay(toRow(cur.get(k), cols, S), rowOf.has(k)); const i = rowOf.has(k) ? rowOf.get(k) : blanks.length ? blanks.shift() : undefined;
        if (i === undefined) { newRows.push(row); newKeys.push(k); } else { put.set(i, row); keyAt.set(i, k); if (!rowOf.has(k)) ganz.add(i); } }
      // Nur Zellen schreiben, die sich ändern: Speichert ein anderes Gerät im selben Moment ein anderes Feld derselben Zeile, bleibt es stehen
      put.forEach((row, i) => { if (!ganz.has(i)) put.set(i, row.map((v, c) => v === null || zn(v) === zn(t.rows[i][c]) ? null : v)); });
      const idx = [...put.keys()].sort((a, b) => a - b);
      // Vor dem Schreiben prüfen, ob an der Zielposition noch die erwartete ID steht (jemand könnte in Excel sortiert haben)
      const want = i => spec.append ? null : String(t.rows[i][kIdx] ?? '').trim();
      const check = async (i0, n) => { if (spec.append || kIdx === undefined) return; const got = await this.wb.readKeys(t, kIdx, i0, n);
        for (let q = 0; q < n; q++) if ((got[q] || '') !== want(i0 + q)) { const e = new Error('Die Mappe wurde gerade in Excel umsortiert. Die App liest neu und speichert gleich noch einmal.'); e.moved = true; throw e; } };
      const done = ks => ks.forEach(k => { if (k !== undefined) snap.set(k, sig(cur.get(k))); });
      mark(changed.concat(added));
      if (this.wb.google) return this._writeGoogle(name, t, { kIdx, idx, put, keyAt, want, done, newRows, newKeys, removed, rowOf, snap });
      for (let j = 0; j < idx.length;) { let e = j; while (e + 1 < idx.length && idx[e + 1] === idx[e] + 1 && e + 1 - j < 200) e++; await check(idx[j], e - j + 1);
        const part = idx.slice(j, e + 1); await this.wb.patchRows(t, idx[j], part.map(i => put.get(i))); done(part.map(i => keyAt.get(i))); j = e + 1; }
      for (let i = 0; i < newRows.length; i += 200) { await this.wb.addRows(name, newRows.slice(i, i + 200)); done(newKeys.slice(i, i + 200)); }
      const del = removed.map(k => rowOf.get(k)).filter(i => i !== undefined).sort((a, b) => b - a);
      // Tabelle muss mindestens eine Datenzeile behalten: letzte Zeile leeren statt löschen
      let total = t.rows.length + newRows.length;
      // zusammenhängende Zeilen in einem Aufruf löschen, von unten nach oben
      for (let j = 0; j < del.length;) { let e = j; while (e + 1 < del.length && del[e + 1] === del[e] - 1) e++; const top = del[e], cnt = e - j + 1; await check(top, cnt);
        if (total - cnt >= 1) { await this.wb.deleteRows(t, top, cnt); total -= cnt; }
        else { if (cnt > 1) await this.wb.deleteRows(t, top + 1, cnt - 1); total -= cnt - 1; await this.wb.patchRow(t, top, order.map(() => '')); }
        j = e + 1; }
      removed.forEach(k => snap.delete(k));
    },

    // Google erlaubt 60 Aufrufe je Minute und Konto: alle Blöcke einer Tabelle zusammen prüfen, schreiben und löschen
    async _writeGoogle(name, t, w) {
      const bloecke = l => { const out = []; l.forEach(i => { const b = out[out.length - 1]; if (b && b.i + b.n === i) b.n++; else out.push({ i, n: 1 }); }); return out; };
      const pruefe = async bl => { if (w.want(bl[0].i) === null || w.kIdx === undefined) return; (await this.wb.readKeysMany(t, w.kIdx, bl)).forEach((ks, j) => ks.forEach((k, q) => { if (k !== w.want(bl[j].i + q)) { const e = new Error('Die Mappe wurde gerade in der Google-Tabelle umsortiert. Die App liest neu und speichert gleich noch einmal.'); e.moved = true; throw e; } })); };
      for (let i = 0; i < w.idx.length; i += 200) { const teil = w.idx.slice(i, i + 200), bl = bloecke(teil); await pruefe(bl);
        await this.wb.patchMany(t, bl.map(b => ({ i: b.i, rows: Array.from({ length: b.n }, (_, q) => w.put.get(b.i + q)) }))); w.done(teil.map(x => w.keyAt.get(x))); }
      for (let i = 0; i < w.newRows.length; i += 200) { await this.wb.addRows(name, w.newRows.slice(i, i + 200)); w.done(w.newKeys.slice(i, i + 200)); }
      const del = w.removed.map(k => w.rowOf.get(k)).filter(i => i !== undefined).sort((a, b) => a - b);
      if (del.length) { const bl = bloecke(del); await pruefe(bl); await this.wb.deleteMany(t, bl); }
      w.removed.forEach(k => w.snap.delete(k));
    },

    // Änderungen von anderen Geräten nachladen. Nie mitten in eine Eingabe hinein (hooks.ruhig) und nie über eigene offene Änderungen.
    async reloadIfChanged() {
      const ruhig = () => !this.hooks || !this.hooks.ruhig || this.hooks.ruhig();
      if (this.mode !== 'graph' || this.pending || this.busy || this.lade || this.streit.size || !ruhig()) return false;
      this.lade = true;
      try {
        const m = await this.wb.meta(); if (m.eTag === this.eTag) return false;
        const alt = { snap: this.snap, tables: this.tables, eTag: this.eTag, sent: this.sent };
        const S = await this.load(true); if (!S) return false;
        if (!this.fremd) { Object.assign(this, alt, { eTag: this.eTag }); return false; } // nur der Stempel ist neu (z. B. eigenes Speichern), Inhalt gleich
        if (!ruhig()) { Object.assign(this, alt); return false; } // inzwischen tippt jemand: beim nächsten Mal
        if (this.hooks) this.hooks.replace(S);
        return true;
      } catch (e) { if (e.code === 'anmelden') this.googleErneuern(); return false; }
      finally { this.lade = false; }
    },

    /* Sicherungskopie der Mappe in OneDrive (Ordner „Kontaktbasis Sicherungen“ neben der Mappe) */
    async backup(keep) {
      if (this.mode !== 'graph') throw new Error('nur mit verbundener Mappe');
      await this.flush();
      if (this.google) { const d = new Date(), z = n => String(n).padStart(2, '0'); return this.wb.backup((this.file.name || 'Kontaktbasis') + ' ' + d.getFullYear() + '-' + z(d.getMonth() + 1) + '-' + z(d.getDate()) + ' ' + z(d.getHours()) + z(d.getMinutes()), keep); }
      const m = await this.wb.meta(); const parent = m.parentReference; const drive = GRAPH + '/drives/' + encodeURIComponent(parent.driveId);
      let folder;
      try { folder = await call('GET', drive + '/items/' + parent.id + ':/Kontaktbasis Sicherungen'); }
      catch (e) { if (e.status !== 404) throw e; folder = await call('POST', drive + '/items/' + parent.id + '/children', { name: 'Kontaktbasis Sicherungen', folder: {}, '@microsoft.graph.conflictBehavior': 'fail' }); }
      const d = new Date(); const z = n => String(n).padStart(2, '0');
      const name = (this.file.name || 'Kontaktbasis.xlsx').replace(/\.xlsx$/i, '') + ' ' + d.getFullYear() + '-' + z(d.getMonth() + 1) + '-' + z(d.getDate()) + ' ' + z(d.getHours()) + z(d.getMinutes()) + '.xlsx';
      const r = await call('POST', this.wb.item + '/copy', { parentReference: { driveId: parent.driveId, id: folder.id }, name }, 0, null, true);
      // OneDrive kopiert im Hintergrund. Erst aufräumen, wenn die neue Kopie sicher da ist.
      const ok = await this.waitCopy(r && r.location, drive + '/items/' + folder.id + ':/' + encodeURIComponent(name));
      if (!ok) throw new Error('Die Kopie ist nach 2 Minuten noch nicht fertig. Alte Sicherungen bleiben erhalten.');
      if (keep) {
        try {
          const list = await call('GET', drive + '/items/' + folder.id + '/children?$select=id,name,createdDateTime&$top=200');
          const old = list.value.filter(x => /\.xlsx$/i.test(x.name)).sort((a, b) => b.createdDateTime.localeCompare(a.createdDateTime)).slice(keep);
          for (const x of old) await call('DELETE', drive + '/items/' + x.id);
        } catch (e) { /* Aufräumen ist optional */ }
      }
      return name;
    },
    async waitCopy(monitor, byName) {
      const t0 = Date.now(); const pause = ms => new Promise(r => setTimeout(r, ms));
      while (Date.now() - t0 < 120e3) {
        if (monitor) { try { const j = await (await fetch(monitor)).json(); if (j.status === 'completed') return true; if (j.status === 'failed') throw new Error('OneDrive meldet: Kopie fehlgeschlagen'); } catch (e) { if (/fehlgeschlagen/.test(e.message)) throw e; monitor = ''; } }
        else { try { const f = await call('GET', byName + '?$select=id,size'); if (f && f.size > 0) return true; } catch (e) { if (e.status !== 404) throw e; } }
        await pause(window.KB_TEST_TOKEN ? 200 : 2000);
      }
      return false;
    },
    // Ganze Mappe als Datei (für eine Kopie außerhalb von OneDrive)
    async download() { await this.flush(); return this.wb.content(); },

    /* Freigaben der Mappe (nur für das Konto, dem sie gehört) */
    async permissions() { if (this.google) return this.wb.permissions(); const r = await call('GET', this.wb.item + '/permissions'); return r.value || []; },
    async removePermission(id) { if (this.google) return this.wb.removePermission(id); return call('DELETE', this.wb.item + '/permissions/' + encodeURIComponent(id)); },
    /* Weitere Dateien neben der Mappe (Auszug, Vorschläge): schreiben, lesen freigeben, über Link lesen */
    async putBeside(name, bytes, typ) {
      if (this.google) throw new Error('mit einer Mappe in Google Drive nicht möglich');
      const m = await this.wb.meta(); const p = m.parentReference;
      const url = GRAPH + '/drives/' + encodeURIComponent(p.driveId) + '/items/' + encodeURIComponent(p.id) + ':/' + encodeURIComponent(name) + ':/content';
      const r = await callRaw('PUT', url, bytes, typ || 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
      return { driveId: p.driveId, id: r.id, name: r.name, webUrl: r.webUrl };
    },
    async inviteRead(f, email, send) {
      await Auth.widen();
      const r = await call('POST', GRAPH + '/drives/' + encodeURIComponent(f.driveId) + '/items/' + encodeURIComponent(f.id) + '/invite', { recipients: [{ email }], roles: ['read'], requireSignIn: true, sendInvitation: !!send, message: 'ABC Kontakte: nur lesen' });
      return r && r.value ? r.value : [];
    },
    async filePermissions(f) { const r = await call('GET', GRAPH + '/drives/' + encodeURIComponent(f.driveId) + '/items/' + encodeURIComponent(f.id) + '/permissions'); return r.value || []; },
    async readShared(link) {
      await Auth.widen();
      const f = await Workbook.fromShareLink(link);
      const buf = await callRaw('GET', GRAPH + '/drives/' + encodeURIComponent(f.driveId) + '/items/' + encodeURIComponent(f.itemId) + '/content');
      return { file: f, buf };
    },

    async connect(link, typ) {
      const file = await Workbook.fromShareLink(link); if (typ) file.typ = typ;
      localStorage.setItem(CONN_KEY, JSON.stringify(file));
      location.reload();
    },
    // Erster Start: Mappen im eigenen OneDrive anbieten, damit niemand erst einen Link kopieren muss.
    // Liest nur Dateinamen, die nach der Mappe klingen, und nur im Laufwerk des angemeldeten Kontos.
    // Mehrere Mappen: Ordner und Zahl der Personen dazu, damit die richtige erkennbar ist. Auszüge, Exporte und Listen ohne Kontakttabelle fallen weg.
    async findeMappen() {
      const el = document.getElementById('kbFund'); if (!el || el.dataset.an) return; el.dataset.an = '1';
      if (!this.fund && googleDa() && window.KB_GOOGLE.hat(window.KB_GOOGLE.RECHT.drive)) try { el.textContent = 'Mappen in Google Drive werden gesucht …'; this.fund = await window.KB_GOOGLE_MAPPE.finde(gSchema()); this.sortFund(); if (!this.fund.length) this.fundLeer = true; } catch (e) { this.fund = []; this.fundFehler = e.message; }
      if (!this.fund) try {
        const r = await call('GET', GRAPH + "/me/drive/root/search(q='Kontakt')?$select=id,name,lastModifiedDateTime,parentReference&$top=50");
        const l = (r.value || []).filter(x => /\.xlsx$/i.test(x.name) && /kontakt/i.test(x.name) && x.parentReference && !/Sicherung/i.test(x.parentReference.path || x.parentReference.name || '') && !/ \d{4}-\d\d-\d\d \d{4}\.xlsx$/.test(x.name) && !/^ABC Kontakte (Familie für|Vorschläge von) |^Einladungsliste_/.test(x.name))
          .sort((a, b) => String(b.lastModifiedDateTime).localeCompare(String(a.lastModifiedDateTime))).slice(0, 8);
        el.textContent = l.length ? 'Mappen in diesem OneDrive werden angesehen …' : '';
        this.fund = (await Promise.all(l.map(x => this.sieheMappe(x)))).filter(Boolean); this.sortFund();
      } catch (e) { this.fund = []; }
      const box = document.getElementById('kbFund'); if (!box) return;
      const F = this.fund; const mk = (c, t) => { const d = document.createElement('div'); d.className = c; if (t) d.textContent = t; return d; };
      // Maßstab ist der letzte Eintrag im Verlauf, nicht das Dateidatum: Kopieren macht eine alte Mappe in OneDrive „neu“.
      // Empfehlung nur, wenn alle lesbar sind, eine den neuesten Verlauf hat und nicht viel kleiner ist als die anderen.
      const best = F.length > 1 && F[0].n > 0 && !!F[0].ts && F.every((x, i) => !i || (x.n != null && x.ts < F[0].ts && x.n <= F[0].n * 2));
      const rows = F.map((x, i) => { const row = mk('row'), g = mk('grow'), t = mk('t', x.name); t.setAttribute('translate', 'no'); t.style.cssText = 'white-space:normal;overflow-wrap:anywhere'; g.append(t);
        if (best && !i) g.append(mk('s', 'Aktuelle Mappe: hier wurde zuletzt gearbeitet'));
        else if (best && x.n > 0) g.append(mk('s', 'Älterer Stand, bitte nicht benutzen'));
        g.append(mk('s', x.n == null ? 'Inhalt gerade nicht lesbar' : x.n === 0 ? 'Leer, noch keine Personen' : x.n === 1 ? '1 Person' : x.n + ' Personen'));
        if (x.ordner) { const o = mk('s', x.ordner); o.setAttribute('translate', 'no'); const z = mk('s', 'Ordner:'); z.append(' ', o); o.style.display = 'inline'; g.append(z); }
        g.append(mk('s', (x.ts ? 'Letzter Eintrag im Verlauf ' : 'Datei zuletzt geändert ') + new Date(x.ts || x.lastModifiedDateTime).toLocaleString('de-DE', { day: '2-digit', month: '2-digit', year: 'numeric', hour: '2-digit', minute: '2-digit' })));
        const b = document.createElement('button'); b.className = 'btn' + (F.length === 1 || (best && !i) ? ' primary' : ''); b.dataset.act = 'kbNimm'; b.dataset.i = i; b.textContent = 'Diese Mappe öffnen'; row.append(g, b); return row; });
      if (F.length > 1) rows.unshift(mk('s', 'In diesem ' + (F[0].art === 'google' ? 'Google Drive' : 'OneDrive') + ' liegen mehrere Mappen. Alle Geräte müssen dieselbe öffnen, sonst laufen die Kontakte auseinander. Öffnen löscht nichts.'));
      if (this.fundFehler) rows.push(mk('s', this.fundFehler)); else if (this.fundLeer) rows.push(mk('s', 'In diesem Google Drive liegt noch keine Mappe der App.'));
      box.replaceChildren(...rows);
    },
    sortFund() { this.fund.sort((a, b) => (b.n > 0) - (a.n > 0) || b.ts.localeCompare(a.ts) || b.n - a.n); },
    // Nur die Spalten Personen-ID und Zeitpunkt (Verlauf) lesen, ohne Sitzung und ohne etwas zu ändern. null = keine Mappe dieser App
    async sieheMappe(x) {
      const item = GRAPH + '/drives/' + encodeURIComponent(x.parentReference.driveId) + '/items/' + encodeURIComponent(x.id);
      const spalte = (sp, name) => call('GET', item + '/workbook/' + tableRef(sp.table) + "/columns('" + encodeURIComponent(name) + "')/range?$select=values").then(r => r.values.slice(1).map(v => String(v[0] ?? '').trim()).filter(Boolean));
      const [n, ts, p] = await Promise.all([
        spalte(SCHEMA.per, 'Personen-ID').then(l => l.length, e => e.status === 404 ? -1 : null),
        spalte(SCHEMA.log, 'Zeitpunkt').then(l => l.map(t => t.replace(' ', 'T')).filter(t => /^\d{4}-\d\d-\d\dT\d\d:\d\d/.test(t)).reduce((a, t) => t > a ? t : a, ''), () => ''),
        x.parentReference.path ? x.parentReference : call('GET', item + '?$select=parentReference').then(r => r.parentReference, () => null)]);
      if (n === -1) return null;
      return Object.assign({}, x, { n, ts, ordner: this.ordnerText(p) });
    },
    ordnerText(p) { let o = String((p && p.path) || ''); if (!o) return ''; try { o = decodeURIComponent(o); } catch (e) {} return 'OneDrive' + o.replace(/^.*?root:/, '').replace(/\//g, ' › '); },
    // Einstellungen: Ordner der geöffneten Mappe, damit gleichnamige Dateien unterscheidbar sind
    async zeigeOrdner() {
      if (this.google) return;
      if (this.ordner == null) try { this.ordner = this.ordnerText((await this.wb.meta()).parentReference); } catch (e) { return; }
      document.querySelectorAll('.kbOrdner').forEach(el => { el.textContent = this.ordner; el.parentElement.hidden = !this.ordner; });
    },
    nimm(x) { if (x.art === 'google') { localStorage.setItem(CONN_KEY, JSON.stringify({ art: 'google', itemId: x.id, name: x.name })); location.reload(); return; }
      const typ = (document.querySelector('input[name="kbTyp"]:checked') || {}).value;
      localStorage.setItem(CONN_KEY, JSON.stringify({ driveId: x.parentReference.driveId, itemId: x.id, name: x.name, parentId: x.parentReference.id, typ })); location.reload(); },
    disconnect() { localStorage.removeItem(CONN_KEY); localStorage.removeItem(OFFEN_KEY); location.reload(); },

    setStatus(msg) { this.statusMsg = msg; this.status = msg || (this.lastSaved ? 'gespeichert ' + this.lastSaved.toLocaleTimeString(window.KB_I18N ? window.KB_I18N.locale() : 'de-DE', { hour: '2-digit', minute: '2-digit' }) : 'bereit'); const el = document.getElementById('kbStoreStatus'); if (el) el.textContent = this.status;
      if (this.hooks && this.hooks.offen) this.hooks.offen(this.offenInfo()); },
    // Hinweis „x Änderungen noch nicht gespeichert“: sofort bei Fehler oder ohne Netz, sonst nach 5 Sekunden
    offenInfo() { const n = this.offenN || 0; if (!n || this.mode !== 'graph') return null;
      if (this.streit.size) return { n: this.streit.size, streit: true };
      const late = this.error || navigator.onLine === false || (this.pendSince && Date.now() - this.pendSince > 5000);
      return late ? { n, error: this.error } : null; },

    /* Oberfläche in den Einstellungen */
    panelHtml(esc) { return this.ortHtml(esc) + this.idsHtml(esc); },
    idsHtml(esc) {
      const g = googleDa(), m = Ids.meldung ? `<div class="s" role="alert" style="color:var(--bad,#b3261e)">${esc(Ids.text(Ids.meldung))}</div>` : '';
      if (this.mode !== 'graph') return `${m}<div><button class="btn ghost sm" data-act="kbIds">Zugangs-IDs eintragen oder ändern</button></div>`;
      return `<div class="panel" id="kbIdsPanel"><div class="panel-h"><h3>Zugangs-IDs</h3></div>${m}<div class="s">Mit diesen IDs erkennen Microsoft und Google die App.</div><div class="rows">
        ${g ? `<div class="row"><div class="grow"><div class="t">Google</div></div><span class="chip ${Ids.aktiv('g') ? 'ok' : ''}">${Ids.eigen('g') ? 'eingetragen' : Ids.aktiv('g') ? 'Vorgabe der App' : 'noch nicht eingetragen'}</span></div>` : ''}
        <div class="row"><div class="grow"><div class="t">Microsoft</div></div><span class="chip ${Ids.aktiv('m') ? 'ok' : ''}">${Ids.eigen('m') ? 'eigene ID' : Ids.aktiv('m') ? 'Vorgabe der App' : 'noch nicht eingetragen'}</span></div></div>
        <div class="toolbar end"><button class="btn" data-act="kbIds">Zugangs-IDs ansehen und ändern</button></div></div>`;
    },
    // Fenster zum Eintragen. weiter: läuft nach dem Speichern (z. B. die Anmeldung, für die die ID fehlte)
    idsDlg(weiter, link) {
      const h = this.hooks, g = googleDa(), esc = t => String(t).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
      this.idsWeiter = typeof weiter === 'function' ? weiter : null;
      const vg = Ids.finde('g', link) || Ids.aktiv('g') || Ids.falsch('g'), vm = Ids.finde('m', link) || Ids.aktiv('m'), heim = location.origin + location.pathname.replace(/index\.html$/, '');
      const feld = (id, name, wert, muster) => `<label for="${id}" class="s" style="display:block;margin-top:6px">${name}</label><input type="text" id="${id}" value="${esc(wert)}" autocomplete="off" autocapitalize="off" autocorrect="off" spellcheck="false" placeholder="${muster}" style="width:100%">`;
      const vorgabe = (d, n) => VORGABE[d] ? `<div class="s muted" style="margin-top:6px"><span>Die App bringt schon eine gültige ID mit. Ändern müsst ihr sie nur, wenn ihr die App selbst neu bei ${n} registriert habt.</span> <button class="btn ghost sm" data-act="kbIdsVorgabe" data-d="${d}">Vorgabe einsetzen</button></div>` : '';
      const adresse = `<code translate="no" style="overflow-wrap:anywhere">${esc(heim)}</code> <button class="btn ghost sm" data-act="kbIdsKopie" data-w="adresse">Adresse kopieren</button>`;
      const schritte = l => `<div style="display:grid;gap:8px;margin-top:8px">${l.map((t, i) => `<div style="display:flex;gap:8px"><span class="step-n">${i + 1}</span><span class="s">${t}</span></div>`).join('')}</div>`;
      const url = (u, t) => `<a href="${u}" target="_blank" rel="noopener noreferrer">${t}</a>`;
      h.modal('Zugangs-IDs', `${link ? '<div class="s" style="margin-bottom:8px"><b>Aus dem Einrichtungslink übernommen.</b> Bitte nur speichern, wenn der Link von euch selbst stammt.</div>' : ''}
        <div class="s">Mit diesen IDs erkennen Google und Microsoft die App. Sie sind nicht geheim. Passwörter und Clientschlüssel gehören nicht hierher.</div>
        ${g ? `<h3 style="margin:16px 0 0">Google</h3>${feld('ids-g', 'Client-ID von Google', vg, '….apps.googleusercontent.com')}
        ${vorgabe('g', 'Google')}
        <details style="margin-top:8px"${vg ? '' : ' open'}><summary class="s" style="cursor:pointer">So bekommt ihr die Client-ID (einmalig, kostenlos)</summary>${schritte([
          url('https://console.cloud.google.com/projectcreate', 'Bei Google ein Projekt anlegen') + ' <span>mit dem Google-Konto, in dem die Kontakte liegen sollen.</span>',
          `<span>Diese drei Schnittstellen öffnen und jeweils einschalten:</span> ${url('https://console.cloud.google.com/apis/library/drive.googleapis.com', 'Google Drive')}, ${url('https://console.cloud.google.com/apis/library/sheets.googleapis.com', 'Google Tabellen')}, ${url('https://console.cloud.google.com/apis/library/people.googleapis.com', 'Google Kontakte')}`,
          url('https://console.cloud.google.com/auth/overview', 'Die Anmeldung einrichten') + ' <span>(Name der App und E-Mail-Adresse, Zielgruppe „Extern“). Danach unter „Zielgruppe“ das eigene Google-Konto als Testnutzer eintragen.</span>',
          url('https://console.cloud.google.com/auth/clients', 'Einen Client erstellen') + ' <span>mit dem Typ „Webanwendung“. Als autorisierte Weiterleitungs-URI genau diese Adresse eintragen:</span> ' + adresse,
          '<span>Die Client-ID kopieren und oben einsetzen. Den Clientschlüssel braucht die App nicht.</span>'])}</details>` : ''}
        <h3 style="margin:18px 0 0">Microsoft</h3>${feld('ids-m', 'Anwendungs-ID (Client-ID) von Microsoft', vm, '00000000-0000-0000-0000-000000000000')}
        ${vorgabe('m', 'Microsoft')}
        <details style="margin-top:8px"${vm ? '' : ' open'}><summary class="s" style="cursor:pointer">So bekommt ihr eine eigene ID</summary>${schritte([
          url('https://entra.microsoft.com/', 'Bei Microsoft Entra anmelden') + ' <span>und unter „App-Registrierungen“ eine neue Registrierung anlegen.</span>',
          '<span>Als Kontotypen „Konten in einem beliebigen Organisationsverzeichnis und persönliche Microsoft-Konten“ wählen.</span>',
          '<span>Als Umleitungs-URI die Plattform „Single-Page-Anwendung (SPA)“ und genau diese Adresse eintragen:</span> ' + adresse,
          '<span>Die Anwendungs-ID (Client-ID) kopieren und oben einsetzen.</span>'])}</details>
        <h3 style="margin:18px 0 0">Weitere Geräte</h3><div class="s">Geräte, die eure Mappe öffnen, übernehmen die Google-ID von selbst. Für ein ganz neues Gerät gibt es einen Einrichtungslink. Als App auf dem iPhone-Home-Bildschirm: den Link dort in eines der Felder einsetzen.</div>
        <div style="margin-top:6px"><button class="btn sm" data-act="kbIdsKopie" data-w="link">Einrichtungslink kopieren</button></div>
        <div class="s" id="idsFehler" role="alert" style="margin-top:10px;color:var(--bad,#b3261e)"></div>`,
        `<button class="btn" data-act="close">Abbrechen</button><button class="btn primary" data-act="kbIdsSichern">${this.idsWeiter ? 'Speichern und anmelden' : 'Speichern'}</button>`);
      // Ein eingesetzter Einrichtungslink füllt beide Felder
      ['ids-g', 'ids-m'].forEach(id => { const el = document.getElementById(id); if (el) el.addEventListener('input', () => { if (!/#zugang=/.test(el.value)) return; const t = el.value;
        [['g', 'ids-g'], ['m', 'ids-m']].forEach(([d, i]) => { const f = document.getElementById(i), w = Ids.finde(d, t); if (f && (w || f === el)) f.value = w || Ids.aktiv(d); }); }); });
    },
    async idsSichern() {
      const h = this.hooks, wert = id => ((document.getElementById(id) || {}).value || '').trim(), sag = t => { const el = document.getElementById('idsFehler'); if (el) { el.textContent = t; el.scrollIntoView({ block: 'nearest' }); } };
      const tg = wert('ids-g'), tm = wert('ids-m'), g = Ids.finde('g', tg), m = Ids.finde('m', tm); sag('');
      if (/GOCSPX-/i.test(tg + tm)) return sag('Das ist der Clientschlüssel. Er ist geheim und gehört nicht hierher. Gebraucht wird die Client-ID.');
      if (tg && !g) return sag('Die Client-ID von Google beginnt mit Ziffern und endet auf .apps.googleusercontent.com.');
      if (tm && !m) return sag('Die ID von Microsoft besteht aus 32 Zeichen in fünf Gruppen, getrennt durch Striche.');
      if (!g && !VORGABE.g && this.idsWeiter) return sag('Bitte die Client-ID von Google eintragen.');
      // Google zeigt der App nur Dateien, die mit demselben Google-Projekt angelegt wurden (Zahl vor dem Strich)
      if (googleDa() && this.google && (g || VORGABE.g).split('-')[0] !== Ids.aktiv('g').split('-')[0]) return sag('Eure Mappe liegt in Google Drive und lässt sich nur mit der bisherigen Google-ID öffnen. Bitte zuerst unter „Ablageort“ nach OneDrive umziehen.');
      const neuM = (m || VORGABE.m) !== Ids.aktiv('m');
      if (neuM && this.mode === 'graph') { await this.flush(); if (!this.offenSicher()) return sag('Erst müssen alle Änderungen gespeichert sein.'); }
      const weiter = this.idsWeiter; this.idsWeiter = null;
      const neuG = googleDa() && Ids.setze('g', g); if (neuG && !g) this.idsVergessen();
      if (neuM) Ids.setze('m', m);
      Ids.meldung = ''; h.closeModal(); h.toast(neuG || neuM ? 'Zugangs-IDs gespeichert' : 'Zugangs-IDs unverändert');
      if (neuM) { this.umleitung = true; setTimeout(() => location.reload(), 500); return; } // die Microsoft-Anmeldung liest die ID nur beim Start
      if (weiter) weiter(); else h.render();
    },
    // Die Google-ID steht auch in der Mappe, damit andere Geräte sie nicht abtippen müssen. Dorthin kommt nur eine bewährte.
    idsVergessen() { const S = this.hooks.state(); if (this.mode === 'graph' && !this.readOnly && S && S.googleId) { S.googleId = { id: '', am: Date.now() }; this.schedule(S); } },
    idsAbgleich() {
      const S = this.hooks.state(), G = window.KB_GOOGLE; if (!S || !googleDa()) return;
      const w = S.googleId || {}, id = Ids.finde('g', w.id), z = G.zugang(), am = +w.am || 0;
      if (!this.google && id && id !== z.clientId && id !== Ids.falsch('g') && (!z.clientId || am > z.am)) { Ids.setze('g', id, am); return; }
      const o = Ids.lies(); if (this.readOnly || !z.eigen || id === z.clientId || (am && am >= z.am) || (o.probe && o.probe.g) || Ids.falsch('g') === z.clientId) return;
      S.googleId = { id: z.clientId, am: z.am || Date.now() }; this.schedule(S);
    },
    ortHtml(esc) {
      const acc = Auth.account; const f = this.file;
      const ROLE = { eltern: 'Eltern: du darfst alles ändern', kind: 'Eigene Mappe eines Kindes', lesen: 'Nur lesen: die Mappe gehört einem anderen Konto' };
      if (this.mode === 'graph') setTimeout(() => this.zeigeOrdner(), 0);
      if (this.mode === 'graph') return `<div class="panel"><div class="panel-h"><h3>Mappe in ${this.ort}</h3><span class="chip ${this.readOnly ? 'gold' : 'ok'}">${this.readOnly ? 'nur lesen' : 'verbunden'}</span></div><div class="rows">
        <div class="row"><div class="grow"><div class="t">${esc(f.name || 'Kontaktbasis.xlsx')}</div><div class="s">Angemeldet als ${esc(this.user)} · ${esc(ROLE[this.role] || '')} · <span id="kbStoreStatus">${esc(this.status)}</span></div><div class="s" hidden>Ordner: <span class="kbOrdner" translate="no"></span></div></div></div></div>
        <div class="toolbar end"><button class="btn" data-act="kbReload">Neu laden</button><button class="btn" data-act="kbDisconnect">Mappe trennen</button><button class="btn" data-act="kbLogout">Abmelden</button></div></div>${this.umzugHtml(esc)}`;
      if (this.google && this.neuAnmelden) return `<div class="panel"><div class="panel-h"><h3>Mappe in Google Drive</h3><span class="chip">nicht angemeldet</span></div><div class="t" translate="no">${esc(f.name || 'Kontaktbasis')}</div>
        <div class="s" style="margin-top:6px;overflow-wrap:anywhere">${esc(this.error || '')}</div><div class="toolbar end"><button class="btn" data-act="kbDisconnect">Andere Mappe</button><button class="btn primary" data-act="kbGoogle" data-z="mappe">Mit Google anmelden</button></div></div>`;
      if (googleDa() && window.KB_GOOGLE.hat(window.KB_GOOGLE.RECHT.drive)) { setTimeout(() => this.findeMappen(), 0);
        return `<div class="panel"><div class="panel-h"><h3>Mappe in Google Drive</h3><span class="chip">angemeldet</span></div><div id="kbFund" class="rows" aria-live="polite"></div>
        <div class="s muted" style="margin-top:8px">Liegt eure Mappe noch in OneDrive? Dann meldet euch zuerst mit Microsoft an und wählt danach unter Einstellungen › Konten „Nach Google Drive umziehen“. So kommen alle Daten mit.</div>
        <div class="toolbar end"><button class="btn" data-act="kbGoogleNeu">Neue, leere Mappe anlegen</button><button class="btn" data-act="kbGoogleAb">Doch OneDrive benutzen</button></div></div>`; }
      if (!CFG.clientId) return `<div class="panel"><div class="panel-h"><h3>Mappe in OneDrive</h3><span class="chip">Demo</span></div><div class="s">Die App läuft im Demo-Modus mit erfundenen Beispieldaten. Für den Betrieb mit eurer Mappe fehlt noch die Zugangs-ID.</div><div class="toolbar end"><button class="btn primary" data-act="kbIds">Zugangs-IDs eintragen</button></div></div>`;
      if (!acc && !window.KB_TEST_TOKEN) return `<div class="panel"><div class="panel-h"><h3>Mappe in OneDrive</h3><span class="chip">nicht angemeldet</span></div><div class="s">Melde dich mit dem Microsoft-Konto an, in dessen OneDrive die Mappe liegt oder für das sie freigegeben ist.</div><div class="toolbar end"><button class="btn primary" data-act="kbLogin">Mit Microsoft anmelden</button></div>
        ${googleDa() ? `<div class="s" style="border-top:1px solid var(--line,#ddd);margin-top:12px;padding-top:12px">Liegt die Mappe in Google Drive? Dann genügt das Google-Konto, ein Microsoft-Konto ist nicht nötig.</div>${this.error ? `<div class="s" style="color:var(--bad,#b3261e)">${esc(this.error)}</div>` : ''}<div class="toolbar end"><button class="btn" data-act="kbGoogle" data-z="mappe">Mit Google anmelden</button></div>` : ''}</div>`;
      if (this.mode !== 'graph') {
        setTimeout(() => this.findeMappen(), 0);
        const opt = (v, t, d, on) => `<label style="display:flex;gap:10px;align-items:flex-start;padding:10px 12px;border:1px solid var(--line,#ddd);border-radius:10px;cursor:pointer"><input type="radio" name="kbTyp" value="${v}" ${on ? 'checked' : ''} style="margin-top:3px;flex:none"><span><span class="t" style="display:block;font-weight:600">${t}</span><span class="s muted">${d}</span></span></label>`;
        return `<div class="panel"><div class="panel-h"><h3>Mappe in OneDrive</h3><span class="chip">angemeldet</span></div>
        <div class="s">Angemeldet als ${esc(this.user)}.</div>
        <div id="kbFund" class="rows" style="margin-top:8px" aria-live="polite"></div>
        ${this.error ? `<div class="s" style="color:var(--bad,#b3261e);margin-top:8px;overflow-wrap:anywhere">${esc(this.error)}</div>` : ''}
        <div class="t" style="margin:14px 0 6px;font-weight:600">1. Welche Mappe?</div>
        <div role="radiogroup" aria-label="Art der Mappe" style="display:grid;gap:8px">${opt('familie', 'Familienmappe', 'Die gemeinsame Mappe der Eltern', true)}${opt('kind', 'Eigene Mappe eines Kindes', 'Zum Beispiel Claras eigene Kontakte', false)}</div>
        <div class="t" style="margin:14px 0 6px;font-weight:600">2. Link zur Mappe</div>
        <div class="s muted" style="margin-bottom:6px">In OneDrive bei der Mappe „Teilen › Link kopieren“ und hier einfügen.</div>
        <div class="addrow"><input type="url" id="kbLink" placeholder="Link einfügen" aria-label="Link zur Mappe"><button class="btn primary" data-act="kbConnect">Verbinden</button></div>
        <div class="s muted" style="margin-top:8px">Die Wahl gilt nur für eine neue, leere Mappe. Die App schreibt nur in Mappen, die dem angemeldeten Konto gehören.</div>
        <div class="toolbar end"><button class="btn" data-act="kbLogout">Abmelden</button></div></div>`;
      }
      return `<div class="panel"><div class="panel-h"><h3>Mappe in OneDrive</h3><span class="chip ok">verbunden</span></div><div class="rows">
        <div class="row"><div class="grow"><div class="t">${esc(f.name || 'Kontaktbasis.xlsx')}</div><div class="s">Angemeldet als ${esc(this.user)} · <span id="kbStoreStatus">${esc(this.status)}</span></div></div></div></div>
        <div class="toolbar end"><button class="btn" data-act="kbReload">Neu laden</button><button class="btn" data-act="kbDisconnect">Mappe trennen</button><button class="btn" data-act="kbLogout">Abmelden</button></div></div>`;
    },

    umzugHtml() {
      if (this.readOnly || this.role === 'kind' || !googleDa()) return '';
      const nach = this.google ? 'OneDrive' : 'Google Drive';
      return `<div class="panel" id="kbUmzug"><div class="panel-h"><h3>Ablageort</h3><span class="chip ok">${this.ort}</span></div>
        <div class="s">Eure Kontakte liegen in ${this.ort}. Sie können stattdessen in ${nach} liegen. Beim Umzug kopiert die App alles in eine neue Mappe und vergleicht jede Zelle. Was dabei fehlt, trägt sie selbst nach. Die bisherige Mappe bleibt unverändert.</div>
        <div class="toolbar end"><button class="btn" data-act="kbUmzug">Nach ${nach} umziehen …</button></div></div>`;
    },
    umzugDlg() {
      const h = this.hooks, G = window.KB_GOOGLE, zuG = !this.google, nach = zuG ? 'Google Drive' : 'OneDrive';
      const da = zuG ? G.hat(G.RECHT.drive) && G.rest() > 15 * 60e3 : !!(Auth.account || window.KB_TEST_TOKEN);
      const S = h.state(), clara = zuG && S && ((S.rechte || {}).auszug || (S.rechte || {}).vorschlagLink);
      h.modal('Nach ' + nach + ' umziehen', `<div class="howto"><div><span class="step-n">1</span><span>${zuG ? 'Mit dem Google-Konto anmelden, in dem die Kontakte künftig liegen sollen. Die App sieht dort nur Dateien, die sie selbst anlegt.' : 'Mit dem Microsoft-Konto anmelden, in dessen OneDrive die Mappe liegen soll.'}</span></div>
        <div><span class="step-n">2</span><span>Umzug starten und die App offen lassen, bis sie fertig ist. Bitte ändert in dieser Zeit auf keinem Gerät etwas.</span></div>
        <div><span class="step-n">3</span><span>Danach auf jedem anderen Gerät die App öffnen. Sie zeigt dort einen Hinweis zum Umstellen.</span></div></div>
        ${zuG ? '<div class="s muted" style="margin-top:8px">In Google Drive arbeiten alle mit demselben Google-Konto. Andere Konten können die Mappe in der App nicht öffnen.</div>' : ''}
        ${clara ? '<div class="s" style="margin-top:8px;color:var(--bad,#b3261e)">Der Auszug und die Vorschläge für das Kind funktionieren nur mit OneDrive und ruhen nach dem Umzug.</div>' : ''}
        <div class="s" id="kbUmzugStand" role="status" style="margin-top:10px"></div>`,
        `<button class="btn" data-act="close">Abbrechen</button>${da ? '<button class="btn primary" data-act="kbUmzugLos">Umzug starten</button>' : `<button class="btn primary" data-act="${zuG ? 'kbGoogle' : 'kbLogin'}" data-z="umzug">Mit ${zuG ? 'Google' : 'Microsoft'} anmelden</button>`}`);
    },
    // Hinweis oben: Diese Mappe ist auf einem anderen Gerät umgezogen
    async umzugHinweis() {
      if (this.mode !== 'graph' || document.getElementById('kbUmgezogen')) return;
      const v = await this.umzugPruefen(); if (!v) return; this.umgezogen = v;
      const d = document.createElement('div'); d.id = 'kbUmgezogen'; d.setAttribute('role', 'status');
      d.style.cssText = 'position:fixed;top:10px;left:50%;transform:translateX(-50%);z-index:49;background:var(--gold-soft,#fff4d6);color:var(--gold,#7a5a00);border:1px solid currentColor;border-radius:10px;padding:8px 10px 8px 14px;display:flex;gap:10px;align-items:center;width:max-content;max-width:calc(100% - 32px)';
      const t = document.createElement('span'); t.textContent = 'Eure Kontakte liegen jetzt in ' + v.ort + '. Hier ist noch die alte Mappe offen, bitte nichts mehr darin ändern.';
      const b = document.createElement('button'); b.className = 'btn sm primary'; b.dataset.act = 'kbUmstellen'; b.textContent = 'Umstellen'; d.append(t, b); document.body.appendChild(d);
    },

    install(h) {
      this.hooks = h;
      ['pointerdown', 'keydown'].forEach(e => document.addEventListener(e, () => { this.eingabe = Date.now(); }, { passive: true, capture: true }));
      Object.assign(h.ACT, {
        kbLogin: () => Auth.login(),
        kbLogout: () => { if (googleDa()) { window.KB_GOOGLE.vergiss(); if (this.google || !Auth.account) { this.umleitung = true; Ids.raeumeGeraet(); if (!Auth.account) { location.reload(); return; } } } return Auth.logout(); },
        kbRelogin: () => this.google ? this.googleLogin('entsperren', true) : Auth.relogin(),
        kbGoogle: d => this.googleLogin(d.z || 'mappe', true),
        kbGoogleAb: () => { window.KB_GOOGLE.vergiss(); location.reload(); },
        kbGoogleNeu: async () => { if (this.legtAn) return; this.legtAn = true; h.toast('Mappe wird angelegt …'); try { await this.neueGoogleMappe(); } catch (e) { this.legtAn = false; h.toast('Anlegen fehlgeschlagen: ' + e.message); } },
        kbUmzug: () => this.umzugDlg(),
        kbIds: () => this.idsDlg(),
        kbIdsSichern: () => this.idsSichern(),
        kbIdsVorgabe: d => { const el = document.getElementById('ids-' + d.d); if (el) el.value = VORGABE[d.d]; },
        kbIdsKopie: d => { const t = d.w === 'link' ? Ids.link() : location.origin + location.pathname.replace(/index\.html$/, ''), nein = () => h.toast('Kopieren ging nicht: ' + t);
          try { navigator.clipboard.writeText(t).then(() => h.toast('Kopiert'), nein); } catch (e) { nein(); } },
        kbUmzugLos: async () => { if (this.zieht) return; this.zieht = true; const st = t => { const el = document.getElementById('kbUmzugStand'); if (el) el.textContent = t; };
          document.querySelectorAll('[data-act="kbUmzugLos"]').forEach(b => { b.disabled = true; });
          try { await this.umziehen(st); st('Alles angekommen. Die App öffnet jetzt die neue Mappe …'); setTimeout(() => location.reload(), 600); }
          catch (e) { this.zieht = false; st('Umzug abgebrochen: ' + e.message + '. Es bleibt alles beim Alten.'); document.querySelectorAll('[data-act="kbUmzugLos"]').forEach(b => { b.disabled = false; }); } },
        kbUmstellen: async () => { try { await this.umstellen(this.umgezogen); } catch (e) { h.toast(e.message); } },
        kbConnect: async () => { const v = (document.getElementById('kbLink') || {}).value || ''; if (!v.trim()) { h.toast('Bitte den Link zur Mappe einfügen'); return; } h.toast('Mappe wird verbunden …'); const ty = (document.querySelector('input[name="kbTyp"]:checked') || {}).value; try { await this.connect(v, ty); } catch (e) { h.toast('Verbinden fehlgeschlagen: ' + e.message); } },
        kbNimm: d => { const x = (this.fund || [])[+d.i]; if (x) this.nimm(x); },
        // Ungespeichertes geht beim Trennen verloren: erst speichern, sonst warnen
        kbDisconnect: async () => { let liegt = false; try { liegt = this.mode !== 'graph' && !!localStorage.getItem(OFFEN_KEY); } catch (e) {} if (liegt && !this.trennen) { this.trennen = true; h.toast('Auf diesem Gerät liegen noch nicht gespeicherte Änderungen. Bitte erst anmelden. Noch einmal tippen trennt trotzdem, dann gehen sie verloren.'); return; }
          if (this.offenN && !this.trennen) { try { await this.flush(); } catch (e) {} if (this.offenN) { this.trennen = true; h.toast('Noch nicht alles gespeichert. Noch einmal tippen trennt trotzdem, dann gehen diese Änderungen verloren.'); return; } } this.disconnect(); },
        kbReload: async () => { if (this.googleErneuern(true)) return; h.toast('Daten werden neu geladen …'); await this.flush();
          if (this.pending) { h.toast('Erst speichern: ' + (this.error || 'es gibt noch offene Änderungen')); return; }
          try { const S = await this.load(true); if (!S) { h.toast('Bitte noch einmal versuchen'); return; } h.replace(S); h.toast('Daten neu geladen'); } catch (e) { h.toast('Laden fehlgeschlagen: ' + e.message); } }
      });
      const link = () => { let l = ''; try { l = sessionStorage.getItem(LINK_KEY) || ''; sessionStorage.removeItem(LINK_KEY); } catch (e) {} if (l) this.idsDlg(null, l); };
      setTimeout(link, 600); window.addEventListener('hashchange', () => { if (Ids.nimmLink()) link(); });
      if (this.mode === 'graph') setTimeout(() => this.idsAbgleich(), 1500);
      if (googleDa()) { const rk = window.KB_GOOGLE.rueck;
        if (rk && rk.zweck === 'umzug' && this.mode === 'graph' && !this.google) setTimeout(() => { if (rk.fehler) h.toast(googleFehler(rk.fehler)); this.umzugDlg(); }, 600);
        else if (rk && rk.zweck === 'mappe' && rk.fehler && this.mode !== 'graph' && !this.google) this.error = googleFehler(rk.fehler); }
      if (this.mode === 'graph') {
        if (!this.readOnly) setTimeout(() => this.umzugHinweis(), 2500);
        try { const u = JSON.parse(sessionStorage.getItem('kb-umzug')); sessionStorage.removeItem('kb-umzug');
          if (u) setTimeout(() => { h.umgezogen(u); h.toast('Umzug nach ' + u.ort + ' fertig: ' + u.zeilen + ' Zeilen verglichen, alles angekommen' + (u.nachgetragen ? ' (' + u.nachgetragen + ' davon automatisch nachgetragen)' : '')); }, 900); } catch (e) {}
        window.addEventListener('online', () => { if (this.pending) this.flush(); });
        setInterval(() => { if (this.pending || this.offenN) this.setStatus(this.statusMsg); }, 3000);
        // Was andere ändern, erscheint beim Zurückkehren und sonst spätestens nach einer Minute von selbst
        const nach = () => { if (document.visibilityState === 'visible') this.reloadIfChanged().then(r => { if (r) h.toast('Änderungen von einem anderen Gerät geladen'); }); };
        document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'visible') nach(); else this.flush(); });
        this.nach = nach; window.addEventListener('focus', nach); window.addEventListener('online', nach); setInterval(nach, 60e3);
        window.addEventListener('beforeunload', e => { if (!this.umleitung && (this.pending || this.busy)) { this.flush(); e.preventDefault(); e.returnValue = ''; } });
      }
    }
  };

  // Steht in beiden Ständen dasselbe? (Nutzungszähler zählen nicht als Änderung)
  function gleicherStand(a, b) {
    const eq = (x, y) => { x = x || new Map(); y = y || new Map(); if (x.size !== y.size) return false; for (const [k, v] of x) if (y.get(k) !== v) return false; return true; };
    return [...new Set([...Object.keys(a || {}), ...Object.keys(b)])].filter(k => k !== 'nutz').every(k => k === 'teil'
      ? [...new Set([...Object.keys((a || {}).teil || {}), ...Object.keys(b.teil || {})])].every(i => eq(((a || {}).teil || {})[i], (b.teil || {})[i])) : eq((a || {})[k], b[k]));
  }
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

  Store.auth = Auth;
  window.KB_STORE = Store;
  window.KB_SCHEMA = { SCHEMA, TEIL_COLS, REST, headersOf };
  window.KB_GRUPPEN = { ganz: gruppenGanz, stuecke: grpStuecke, bruch: grpBruch };
  window.KB_STORE_TEST = { abweichung, uebertrage, mergeRow, mergeVal, toRow, fromRow, cellIn, cellOut, emptyDefaults, teilTable, teilSheet, archView, SKIP_SET };
})();
