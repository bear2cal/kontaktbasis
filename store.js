/* Kontaktbasis – Datenzugriff
 * Zwei Backends mit derselben Schnittstelle:
 *  - DemoBackend: Beispieldaten im Browser (keine Anmeldung nötig)
 *  - GraphBackend: liest und schreibt die Excel-Mappe in OneDrive über Microsoft Graph
 * Datensätze werden mit den Spaltenüberschriften der Mappe als Schlüssel ausgetauscht.
 * _r ist die Zeilennummer im Arbeitsblatt.
 */
(function () {
  'use strict';

  const TABLES = {
    Familien:  { table: 'tblFamilien',  sheet: 'Familien',  key: 'Familien-ID' },
    Personen:  { table: 'tblPersonen',  sheet: 'Personen',  key: 'Personen-ID' },
    'Anlässe': { table: 'tblAnlaesse',  sheet: 'Anlässe',   key: 'Anlass-ID' },
    Eingang:   { table: 'tblEingang',   sheet: 'Eingang',   key: 'Eingegangen am' },
    Protokoll: { table: 'tblProtokoll', sheet: 'Protokoll', key: 'Protokoll-Nr.' }
  };
  const TEMPLATE = {
    Familie: { sheet: 'Vorlage_Familie', last: 'O', historie: ['Historie Personen', 'Historie Familien'] },
    Person:  { sheet: 'Vorlage_Person',  last: 'Q', historie: ['Historie Personen'] }
  };
  // erste Spalte, ab der in den Historie-Blättern Tab-Namen stehen (0-basiert)
  const HISTORIE_FIRST = { 'Historie Personen': 6, 'Historie Familien': 5 };
  const TAB_ROWS = 301;
  const DATE_HEADERS = new Set(['Hochzeitstag', 'Geburtstag', 'Zuletzt geprüft', 'Datum', 'Eingegangen am', 'Erledigt am', 'Versendet am', 'Eingeladen am']);

  const isoFromSerial = n => { const d = new Date(Date.UTC(1899, 11, 30) + Math.round(n) * 864e5); return d.toISOString().slice(0, 10); };
  const serialFromIso = s => { const [y, m, d] = s.split('-').map(Number); return Math.round((Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 864e5); };
  const colLetter = i => { let s = ''; i++; while (i > 0) { const m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); } return s; };
  const colIndex = l => l.split('').reduce((a, c) => a * 26 + c.charCodeAt(0) - 64, 0) - 1;

  function cellIn(h, v) {
    if (v === null || v === undefined) return '';
    if (DATE_HEADERS.has(h) && typeof v === 'number' && v > 0) return isoFromSerial(v);
    return typeof v === 'string' ? v : String(v);
  }
  function cellOut(h, v) {
    if (v === null || v === undefined || v === '') return '';
    if (DATE_HEADERS.has(h) && /^\d{4}-\d{2}-\d{2}$/.test(v)) return serialFromIso(v);
    return String(v);
  }
  // zusammenhängende Spaltenblöcke bilden, damit nur Eingabespalten beschrieben werden
  function runs(headerIdx, headers) {
    const cols = headers.map(h => { if (!(h in headerIdx)) throw new Error('Spalte „' + h + '“ fehlt in der Mappe'); return [headerIdx[h], h]; }).sort((a, b) => a[0] - b[0]);
    const out = []; let cur = null;
    cols.forEach(([i, h]) => { if (cur && i === cur.end + 1) { cur.end = i; cur.h.push(h); } else { cur = { start: i, end: i, h: [h] }; out.push(cur); } });
    return out;
  }
  function recordsFromValues(values, startRow, keyHeader) {
    const headers = values[0].map(v => String(v ?? '').trim());
    const idx = {}; headers.forEach((h, i) => { if (h) idx[h] = i; });
    const recs = [];
    for (let i = 1; i < values.length; i++) {
      const row = values[i];
      const k = keyHeader ? row[idx[keyHeader]] : row[0];
      if (k === '' || k === null || k === undefined) continue;
      const r = { _r: startRow + i };
      headers.forEach((h, j) => { if (h) r[h] = cellIn(h, row[j]); });
      recs.push(r);
    }
    return { headers, idx, recs };
  }

  /* ---------------- Demo ---------------- */
  class DemoBackend {
    constructor() {
      this.kind = 'demo';
      const KEY = 'kb-demo-v2';
      this.KEY = KEY;
      let d = null; try { d = JSON.parse(localStorage.getItem(KEY)); } catch (e) {}
      this.d = d && d.Familien ? d : JSON.parse(JSON.stringify(window.KB_DEMO));
    }
    reset() { this.d = JSON.parse(JSON.stringify(window.KB_DEMO)); this._save(); }
    _save() { try { localStorage.setItem(this.KEY, JSON.stringify(this.d)); } catch (e) {} }
    async loadAll() {
      const c = JSON.parse(JSON.stringify(this.d));
      return { Familien: c.Familien, Personen: c.Personen, 'Anlässe': c['Anlässe'], Eingang: c.Eingang, Protokoll: c.Protokoll, Listen: c.Listen };
    }
    async readTab(name) { return JSON.parse(JSON.stringify(this.d.tabs[name] || [])); }
    _put(arr, rec, headers, keyHeader) {
      let row = rec._r ? arr.find(x => x._r === rec._r) : null;
      if (!row) {
        const used = new Set(arr.map(x => x._r)); let r = 2; while (used.has(r)) r++;
        row = { _r: r }; arr.push(row); rec._r = r;
      }
      headers.forEach(h => { row[h] = rec[h] ?? ''; });
      if (keyHeader && !row[keyHeader]) arr.splice(arr.indexOf(row), 1);
      return rec._r;
    }
    async writeRecord(tk, rec, headers) { const r = this._put(this.d[tk], rec, headers, TABLES[tk].key); this._save(); return r; }
    async writeTabRow(tab, rec, headers) { const arr = this.d.tabs[tab] || (this.d.tabs[tab] = []); const key = 'Familien-ID' in rec ? 'Familien-ID' : 'Personen-ID'; const r = this._put(arr, rec, headers, key); this._save(); return r; }
    async writeTabBulk(tab, recs, headers) { for (const r of recs) { r._r = undefined; await this.writeTabRow(tab, r, headers); } }
    async createTab(tab, ebene) { if (this.d.tabs[tab]) throw new Error('Den Tab „' + tab + '“ gibt es schon'); this.d.tabs[tab] = []; this._save(); }
    async addHistorie() {}
  }

  /* ---------------- Microsoft Graph ---------------- */
  const GRAPH = 'https://graph.microsoft.com/v1.0';
  const sheetRef = n => "worksheets('" + encodeURIComponent(n.replace(/'/g, "''")) + "')";

  class GraphBackend {
    constructor(getToken, file) {
      this.kind = 'graph';
      this.getToken = getToken;
      this.file = file; // {driveId,itemId,name}
      this.base = GRAPH + '/drives/' + encodeURIComponent(file.driveId) + '/items/' + encodeURIComponent(file.itemId) + '/workbook/';
      this.meta = {}; this.tabMeta = {};
    }
    static async resolveShareLink(getToken, link) {
      const b64 = btoa(unescape(encodeURIComponent(link.trim()))).replace(/=+$/, '').replace(/\//g, '_').replace(/\+/g, '-');
      const res = await GraphBackend.call(getToken, 'GET', GRAPH + '/shares/u!' + b64 + '/driveItem?$select=id,name,parentReference');
      return { driveId: res.parentReference.driveId, itemId: res.id, name: res.name };
    }
    static async call(getToken, method, url, body, attempt = 0) {
      const token = await getToken();
      const res = await fetch(url, { method, headers: Object.assign({ Authorization: 'Bearer ' + token }, body ? { 'Content-Type': 'application/json' } : {}), body: body ? JSON.stringify(body) : undefined });
      if ((res.status === 429 || res.status === 503 || res.status === 504) && attempt < 4) {
        const wait = (+res.headers.get('Retry-After') || 2 ** attempt) * 1000;
        await new Promise(r => setTimeout(r, wait));
        return GraphBackend.call(getToken, method, url, body, attempt + 1);
      }
      if (!res.ok) {
        let msg = res.status + ' ' + res.statusText;
        try { const j = await res.json(); if (j.error) msg = j.error.code + ': ' + j.error.message; } catch (e) {}
        const err = new Error(msg); err.status = res.status; throw err;
      }
      return res.status === 204 ? null : res.json();
    }
    api(method, path, body) { return GraphBackend.call(this.getToken, method, this.base + path, body); }

    async loadTable(tk) {
      const t = TABLES[tk];
      const res = await this.api('GET', 'tables/' + t.table + '/range?$select=address,values');
      const m = res.address.match(/!\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)$/);
      const startRow = +m[2], startCol = colIndex(m[1]), endRow = +m[4];
      const { headers, idx, recs } = recordsFromValues(res.values, startRow, t.key);
      const absIdx = {}; Object.keys(idx).forEach(h => absIdx[h] = idx[h] + startCol);
      this.meta[tk] = { headers, idx: absIdx, startRow, endRow, sheet: t.sheet };
      return recs;
    }
    async loadAll() {
      const out = {};
      for (const tk of Object.keys(TABLES)) out[tk] = await this.loadTable(tk);
      out.Listen = await this.loadLists();
      return out;
    }
    async loadLists() {
      const res = await this.api('GET', sheetRef('Listen') + "/range(address='A1:P30')?$select=values");
      const lists = {}; const v = res.values;
      for (let c = 0; c < v[0].length; c++) {
        const h = String(v[0][c] || '').trim(); if (!h) continue;
        lists[h] = v.slice(1).map(r => String(r[c] ?? '').trim()).filter(x => x && !x.startsWith('Namen in'));
      }
      return lists;
    }
    async _firstEmptyRow(sheet, colIdx, startRow, endRow) {
      const L = colLetter(colIdx);
      const res = await this.api('GET', sheetRef(sheet) + "/range(address='" + L + (startRow + 1) + ':' + L + endRow + "')?$select=values");
      const i = res.values.findIndex(r => r[0] === '' || r[0] === null);
      if (i < 0) throw new Error('Im Blatt „' + sheet + '“ ist keine freie Zeile mehr. Bitte die Tabelle in Excel verlängern.');
      return startRow + 1 + i;
    }
    async _writeRuns(sheet, idx, row, rec, headers) {
      for (const run of runs(idx, headers)) {
        const vals = []; for (let c = run.start; c <= run.end; c++) { const h = Object.keys(idx).find(k => idx[k] === c); vals.push(cellOut(h, rec[h])); }
        const addr = colLetter(run.start) + row + ':' + colLetter(run.end) + row;
        await this.api('PATCH', sheetRef(sheet) + "/range(address='" + addr + "')", { values: [vals] });
      }
    }
    async writeRecord(tk, rec, headers) {
      if (!this.meta[tk]) await this.loadTable(tk);
      const m = this.meta[tk]; const t = TABLES[tk];
      if (!rec._r) rec._r = await this._firstEmptyRow(m.sheet, m.idx[t.key], m.startRow, m.endRow);
      await this._writeRuns(m.sheet, m.idx, rec._r, rec, headers);
      return rec._r;
    }
    async readTab(name) {
      const res = await this.api('GET', sheetRef(name) + "/range(address='A1:Q" + TAB_ROWS + "')?$select=values");
      const { headers, idx, recs } = recordsFromValues(res.values, 1, null);
      this.tabMeta[name] = { headers, idx };
      return recs;
    }
    async writeTabRow(name, rec, headers) {
      if (!this.tabMeta[name]) await this.readTab(name);
      const m = this.tabMeta[name];
      if (!rec._r) rec._r = await this._firstEmptyRow(name, 0, 1, TAB_ROWS);
      await this._writeRuns(name, m.idx, rec._r, rec, headers);
      return rec._r;
    }
    // nur für einen frisch angelegten Tab: Zeilen 2..n+1 in einem Schritt je Spaltenblock schreiben
    async writeTabBulk(name, recs, headers) {
      if (!recs.length) return;
      if (!this.tabMeta[name]) await this.readTab(name);
      const m = this.tabMeta[name];
      for (const run of runs(m.idx, headers)) {
        const hs = []; for (let c = run.start; c <= run.end; c++) hs.push(Object.keys(m.idx).find(k => m.idx[k] === c));
        const vals = recs.map(r => hs.map(h => cellOut(h, r[h])));
        const addr = colLetter(run.start) + 2 + ':' + colLetter(run.end) + (recs.length + 1);
        await this.api('PATCH', sheetRef(name) + "/range(address='" + addr + "')", { values: vals });
      }
      recs.forEach((r, i) => { r._r = i + 2; });
    }
    async createTab(name, ebene) {
      const tpl = TEMPLATE[ebene];
      await this.api('POST', 'worksheets/add', { name });
      const src = await this.api('GET', sheetRef(tpl.sheet) + "/range(address='A1:" + tpl.last + TAB_ROWS + "')?$select=formulas,numberFormat");
      const CH = 60;
      for (let s = 0; s < TAB_ROWS; s += CH) {
        const e = Math.min(TAB_ROWS, s + CH);
        const addr = 'A' + (s + 1) + ':' + tpl.last + e;
        await this.api('PATCH', sheetRef(name) + "/range(address='" + addr + "')", { formulas: src.formulas.slice(s, e), numberFormat: src.numberFormat.slice(s, e) });
      }
      try {
        await this.api('PATCH', sheetRef(name) + "/range(address='A1:" + tpl.last + "1')/format/font", { bold: true });
        await this.api('POST', sheetRef(name) + "/range(address='A1:" + tpl.last + "1')/format/autofitColumns");
        await this.api('POST', sheetRef(name) + '/freezePanes/freezeRows', { count: 1 });
      } catch (e) { /* Formatierung ist optional */ }
      delete this.tabMeta[name];
    }
    async addHistorie(name, ebene) {
      for (const sh of TEMPLATE[ebene].historie) {
        const res = await this.api('GET', sheetRef(sh) + "/range(address='A1:AZ1')?$select=values");
        const row = res.values[0];
        if (row.some(v => String(v).trim() === name)) continue;
        let i = HISTORIE_FIRST[sh]; while (i < row.length && String(row[i] ?? '').trim() !== '') i++;
        if (i >= row.length) throw new Error('In „' + sh + '“ ist keine freie Spalte mehr.');
        await this.api('PATCH', sheetRef(sh) + "/range(address='" + colLetter(i) + "1')", { values: [[name]] });
      }
    }
  }

  window.KBStore = { DemoBackend, GraphBackend, TABLES, TEMPLATE, DATE_HEADERS, _test: { isoFromSerial, serialFromIso, colLetter, colIndex, runs, recordsFromValues } };
})();
