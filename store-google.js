/* ABC Kontakte – Mappe in Google Drive
 *
 * Die Mappe ist hier eine Google-Tabelle mit denselben Blättern und Spalten wie die Excel-Mappe in OneDrive.
 * Die Klasse GoogleMappe hat dieselben Aufrufe wie „Workbook“ in store.js; Laden, Speichern und Zusammenführen
 * bleiben dort und gelten für beide Ablageorte. Anmeldung: google.js.
 *
 * Google kennt über die Schnittstelle keine benannten Tabellen wie Excel. Jedes Blatt trägt deshalb unsichtbar den
 * Tabellennamen (developerMetadata „abcTabelle“) und bleibt so auch nach dem Umbenennen auffindbar.
 *
 * Recht „drive.file“: Die App sieht nur Dateien, die sie selbst angelegt hat, nie das übrige Google Drive.
 */
(function () {
  'use strict';
  const G = window.KB_GOOGLE;
  const SHEETS = 'https://sheets.googleapis.com/v4/spreadsheets', DRIVE = 'https://www.googleapis.com/drive/v3/files';
  const META = 'abcTabelle', TYP = 'application/vnd.google-apps.spreadsheet', XLSX_TYP = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
  const enc = encodeURIComponent;
  const sheetName = n => "'" + n.replace(/'/g, "''") + "'";
  const colLetter = i => { let s = ''; i++; while (i > 0) { const m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); } return s; };
  // Werte kommen unverändert an („RAW“), das Apostroph als Textzeichen für Excel braucht es hier nicht
  const wert = v => typeof v === 'string' ? v.replace(/^'/, '') : v === undefined || v === null ? '' : v;
  const zelle = (v, datum) => { const w = wert(v); if (w === '') return {};
    const z = { userEnteredValue: typeof w === 'number' ? { numberValue: w } : typeof w === 'boolean' ? { boolValue: w } : { stringValue: String(w) } };
    if (datum && typeof w === 'number') z.userEnteredFormat = { numberFormat: { type: 'DATE', pattern: 'dd.mm.yyyy' } };
    return z; };

  class GoogleMappe {
    // schema: { blatt: {Blattname: Tabellenname}, datum: Set der Datumsspalten }
    constructor(file, schema) { this.google = true; this.file = file; this.id = file.itemId; this.schema = schema; this.base = SHEETS + '/' + enc(this.id); this.map = null; }
    api(m, p, b, einmalig) { return G.ruf(m, this.base + p, b, einmalig); }
    async startSession() { this.sid = 'google'; return true; }

    async karte() {
      const r = await this.api('GET', '?fields=' + enc('sheets(properties(sheetId,title),developerMetadata(metadataKey,metadataValue))'));
      const map = new Map(); this.titel = new Set();
      (r.sheets || []).forEach(s => { const { sheetId, title } = s.properties; this.titel.add(title);
        const m = (s.developerMetadata || []).find(x => x.metadataKey === META);
        // ohne Vermerk: am Blattnamen erkennen (feste Blätter; Anlässe beginnen mit ihrer ID)
        const tab = m ? m.metadataValue : this.schema.blatt[title] || 'tblA_' + title.split(' ')[0].replace(/[^A-Za-z0-9]/g, '_');
        if (m || !map.has(tab)) map.set(tab, { sheetId, title }); });
      return (this.map = map);
    }
    async tableNames() { return new Set((await this.karte()).keys()); }
    async sheetNames() { await this.karte(); return new Set(this.titel); }
    async ort(name) { let x = this.map && this.map.get(name); if (!x) x = (await this.karte()).get(name); if (!x) { const e = new Error('ItemNotFound'); e.status = 404; throw e; } return x; }

    tabelle(x, values) {
      const headers = ((values || [])[0] || []).map(v => String(v ?? '').trim()), hidx = {}; headers.forEach((h, i) => { if (h) hidx[h] = i; });
      // Google lässt leere Zellen am Ende einer Zeile weg
      const rows = (values || []).slice(1).map(v => headers.map((h, i) => v[i] === undefined || v[i] === null ? '' : v[i]));
      return { sheet: x.title, sheetId: x.sheetId, c0: 0, r0: 1, headers, hidx, rows };
    }
    async lies(bereiche) {
      const r = await this.api('GET', '/values:batchGet?majorDimension=ROWS&valueRenderOption=UNFORMATTED_VALUE&dateTimeRenderOption=SERIAL_NUMBER&' + bereiche.map(b => 'ranges=' + enc(b)).join('&'));
      return (r.valueRanges || []).map(v => v.values || []);
    }
    async readTable(name) { const t = (await this.readTables([name]))[name]; if (t instanceof Error) throw t; return t; }
    async readTables(names, nochmal) {
      const out = {}, da = [];
      for (const n of names) { try { da.push([n, await this.ort(n)]); } catch (e) { if (e.status !== 404) throw e; out[n] = e; } }
      try { for (let i = 0; i < da.length; i += 40) { const teil = da.slice(i, i + 40); (await this.lies(teil.map(x => sheetName(x[1].title)))).forEach((v, j) => { out[teil[j][0]] = this.tabelle(teil[j][1], v); }); } }
      catch (e) { if (e.status !== 400 || nochmal) throw e; this.map = null; return this.readTables(names, true); } // Blatt inzwischen umbenannt
      return out;
    }
    // Schlüsselspalte an mehreren Stellen lesen: bloecke = [{i, n}]
    async readKeysMany(t, kIdx, bloecke) {
      const L = colLetter(kIdx);
      const v = await this.lies(bloecke.map(b => sheetName(t.sheet) + '!' + L + (b.i + 2) + ':' + L + (b.i + 1 + b.n)));
      return bloecke.map((b, j) => Array.from({ length: b.n }, (_, q) => String(((v[j] || [])[q] || [])[0] ?? '').trim()));
    }
    async readKeys(t, kIdx, i, n) { return (await this.readKeysMany(t, kIdx, [{ i, n }]))[0]; }
    // Mehrere Zeilenblöcke in einem Aufruf schreiben: [{i, rows}]. Google wendet sie ganz oder gar nicht an.
    patchMany(t, bloecke) {
      return this.api('POST', '/values:batchUpdate', { valueInputOption: 'RAW', data: bloecke.map(b => ({ range: sheetName(t.sheet) + '!A' + (b.i + 2) + ':' + colLetter(t.headers.length - 1) + (b.i + 1 + b.rows.length), majorDimension: 'ROWS', values: b.rows.map(r => r.map(v => v === null ? null : wert(v))) })) });
    }
    patchRows(t, i, rows) { return this.patchMany(t, [{ i, rows }]); }
    patchRow(t, i, vals) { return this.patchMany(t, [{ i, rows: [vals] }]); }
    // Neue Zeilen hängt Google selbst hinter die letzte Zeile mit Inhalt, auch wenn ein anderes Gerät gerade dasselbe tut
    async addRows(name, rows) {
      const x = await this.ort(name); const kopf = ((await this.lies([sheetName(x.title) + '!1:1']))[0][0] || []).map(h => String(h).trim());
      return this.api('POST', ':batchUpdate', { requests: [{ appendCells: { sheetId: x.sheetId, fields: 'userEnteredValue,userEnteredFormat.numberFormat', rows: rows.map(r => ({ values: r.map((v, i) => zelle(v, this.schema.datum.has(kopf[i]))) })) } }] }, true);
    }
    // Zeilenblöcke löschen, von unten nach oben: [{i, n}]
    deleteMany(t, bloecke) { return this.api('POST', ':batchUpdate', { requests: bloecke.slice().sort((a, b) => b.i - a.i).map(b => ({ deleteDimension: { range: { sheetId: t.sheetId, dimension: 'ROWS', startIndex: b.i + 1, endIndex: b.i + 1 + b.n } } })) }, true); }
    deleteRows(t, i, n) { return this.deleteMany(t, [{ i, n }]); }
    deleteRow(t, i) { return this.deleteMany(t, [{ i, n: 1 }]); }
    createTable(sheet, table, headers, types) { return this.createTables([{ sheet, table, headers, types }]); }
    // Alle Blätter in einem Schritt anlegen: [{sheet, table, headers, types}]
    async createTables(liste, weg) {
      const requests = []; const belegt = new Set([...(this.map || new Map()).values()].map(x => x.sheetId));
      liste.forEach(({ sheet, table, headers, types }) => {
        let sheetId; do { sheetId = 1 + Math.floor(Math.random() * 2e9); } while (belegt.has(sheetId)); belegt.add(sheetId);
        requests.push({ addSheet: { properties: { sheetId, title: sheet, gridProperties: { rowCount: 1000, columnCount: headers.length, frozenRowCount: 1 } } } },
          { createDeveloperMetadata: { developerMetadata: { metadataKey: META, metadataValue: table, visibility: 'DOCUMENT', location: { sheetId } } } },
          { updateCells: { start: { sheetId, rowIndex: 0, columnIndex: 0 }, fields: 'userEnteredValue,userEnteredFormat.textFormat.bold', rows: [{ values: headers.map(h => ({ userEnteredValue: { stringValue: h }, userEnteredFormat: { textFormat: { bold: true } } })) }] } });
        (types || []).forEach((t, i) => { if (t === 'd') requests.push({ repeatCell: { range: { sheetId, startRowIndex: 1, startColumnIndex: i, endColumnIndex: i + 1 }, cell: { userEnteredFormat: { numberFormat: { type: 'DATE', pattern: 'dd.mm.yyyy' } } }, fields: 'userEnteredFormat.numberFormat' } }); });
      });
      (weg || []).forEach(sheetId => requests.push({ deleteSheet: { sheetId } }));
      await this.api('POST', ':batchUpdate', { requests }, true); this.map = null;
    }

    /* ---------- Datei in Google Drive ---------- */
    datei(m, p, b, einmalig) { return G.ruf(m, DRIVE + '/' + enc(this.id) + p, b, einmalig); }
    async meta() { const f = await this.datei('GET', '?fields=id,name,version,modifiedTime,ownedByMe,trashed,parents,webViewLink,appProperties'); this.info = f; return { eTag: 'v' + f.version, name: f.name, file: f }; }
    content() { return G.ruf('GET', DRIVE + '/' + enc(this.id) + '/export?mimeType=' + enc(XLSX_TYP), null, false, true); }
    async permissions() {
      const r = await this.datei('GET', '/permissions?fields=permissions(id,type,role,emailAddress,displayName)');
      return (r.permissions || []).map(p => ({ id: p.id, roles: [{ owner: 'owner', organizer: 'owner', fileOrganizer: 'write', writer: 'write' }[p.role] || 'read'],
        grantedToV2: { user: { email: p.emailAddress, displayName: p.displayName } }, link: p.type === 'anyone' ? { scope: 'anonymous' } : p.type === 'domain' ? { scope: 'organization' } : undefined }));
    }
    removePermission(id) { return this.datei('DELETE', '/permissions/' + enc(id)); }
    async backup(name, keep) {
      const f = (await this.meta()).file, parent = (f.parents || [])[0];
      const q = "mimeType='application/vnd.google-apps.folder' and trashed=false and appProperties has { key='abcKontakte' and value='sicherungen' }";
      const da = await G.ruf('GET', DRIVE + '?fields=files(id)&q=' + enc(q));
      const ordner = (da.files || [])[0] || await G.ruf('POST', DRIVE + '?fields=id', { name: 'Kontaktbasis Sicherungen', mimeType: 'application/vnd.google-apps.folder', appProperties: { abcKontakte: 'sicherungen' }, parents: parent ? [parent] : undefined }, true);
      const k = await this.datei('POST', '/copy?fields=id,name', { name, parents: [ordner.id], appProperties: { abcKontakte: 'sicherung', abcVon: this.id } }, true);
      if (!k || !k.id) throw new Error('Google hat die Kopie nicht angelegt. Alte Sicherungen bleiben erhalten.');
      if (keep) {
        try { // alte Kopien dieser Mappe in den Papierkorb von Google Drive (dort noch 30 Tage)
          const l = await G.ruf('GET', DRIVE + '?pageSize=200&orderBy=' + enc('createdTime desc') + '&fields=files(id)&q=' + enc("trashed=false and '" + ordner.id + "' in parents and appProperties has { key='abcVon' and value='" + this.id + "' }"));
          for (const x of (l.files || []).slice(keep)) if (x.id !== k.id) await G.ruf('PATCH', DRIVE + '/' + enc(x.id), { trashed: true });
        } catch (e) { /* Aufräumen ist optional */ }
      }
      return name;
    }
    vermerk(appProperties) { return this.datei('PATCH', '?fields=id', { appProperties }); }
    papierkorb() { return this.datei('PATCH', '?fields=id', { trashed: true }); }

    // Neue Google-Tabelle. „unfertig“, bis alles darin steht: so bietet die App nie eine halbe Mappe an.
    static async neu(name, schema, tabellen) {
      const r = await G.ruf('POST', SHEETS + '?fields=spreadsheetId,sheets(properties(sheetId))', { properties: { title: name, locale: 'de_DE' } }, true);
      const w = new GoogleMappe({ art: 'google', itemId: r.spreadsheetId, name }, schema);
      try { await w.vermerk({ abcKontakte: 'unfertig' }); await w.createTables(tabellen, (r.sheets || []).map(s => s.properties.sheetId)); }
      catch (e) { await w.papierkorb().catch(() => {}); throw e; }
      return w;
    }
    // Mappen dieses Google-Kontos mit Personenzahl und letztem Eintrag im Verlauf
    static async finde(schema) {
      const q = "mimeType='" + TYP + "' and trashed=false and (appProperties has { key='abcKontakte' and value='mappe' } or appProperties has { key='abcKontakte' and value='sicherung' })";
      const r = await G.ruf('GET', DRIVE + '?pageSize=50&orderBy=' + enc('modifiedTime desc') + '&fields=files(id,name,modifiedTime,appProperties)&q=' + enc(q));
      // Sicherungen nur, wenn jemand sie bewusst umbenannt hat; umgezogene Mappen gar nicht
      const l = (r.files || []).filter(f => !(f.appProperties || {}).abcUmzug && !/ \d{4}-\d\d-\d\d \d{4}$/.test(f.name)).slice(0, 8);
      return Promise.all(l.map(async f => {
        const x = { art: 'google', id: f.id, name: f.name, lastModifiedDateTime: f.modifiedTime, n: null, ts: '' };
        try { const w = new GoogleMappe({ itemId: f.id }, schema); await w.karte(); const p = await w.ort('tblPersonen'), v = await w.ort('tblProtokoll');
          const [a, b] = await w.lies([sheetName(p.title) + '!A2:A', sheetName(v.title) + '!A2:A']);
          x.n = a.filter(z => String(z[0] ?? '').trim()).length;
          x.ts = b.map(z => String(z[0] ?? '').replace(' ', 'T')).filter(t => /^\d{4}-\d\d-\d\dT\d\d:\d\d/.test(t)).reduce((m, t) => t > m ? t : m, ''); } catch (e) { /* bleibt „nicht lesbar“ */ }
        return x; }));
    }
    static async konto() { const r = await G.ruf('GET', 'https://www.googleapis.com/drive/v3/about?fields=user(displayName,emailAddress)'); return { name: r.user.displayName || r.user.emailAddress, email: r.user.emailAddress }; }
  }
  window.KB_GOOGLE_MAPPE = GoogleMappe;
})();
