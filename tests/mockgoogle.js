// Nachgebautes Google (Anmeldung, Sheets und Drive), nur die Aufrufe aus google.js und store-google.js. Nur für Tests.
// Verhält sich wo möglich wie das Original: leere Zellen am Zeilenende fehlen beim Lesen, Sammelaufrufe gelten ganz oder gar nicht.
class MockGoogle {
  constructor() { this.files = {}; this.calls = []; this.reqs = []; this.n = 0; this.konto = { displayName: 'Familie Test', emailAddress: 'familie@example.org' }; this.tokens = new Set(); this.sitzung = true; this.recht = true; }
  err(status, message) { return Object.assign(new Error(message), { status }); }
  neu(f) { const id = 'G' + (++this.n) + 'abcdefghijklmnopqrstuvwxyz'; this.files[id] = Object.assign({ id, version: 1, modifiedTime: new Date(2026, 11, 28, 12, 0, this.n).toISOString(), createdTime: new Date(2026, 11, 28, 12, 0, this.n).toISOString(), ownedByMe: true, trashed: false, parents: ['ROOT'], appProperties: {} }, f); return this.files[id]; }
  file(id) { const f = this.files[id]; if (!f) throw this.err(404, 'Requested entity was not found.'); return f; }
  blatt(f, title) { const s = f.sheets.find(x => x.title === title); if (!s) throw this.err(400, 'Unable to parse range: ' + title); return s; }
  bereich(r) { const m = r.match(/^'((?:[^']|'')+)'(?:!(.*))?$/); const o = { title: m[1].replace(/''/g, "'"), r0: 0, r1: 1e9, c0: 0, c1: 1e9 }; if (m[2] === '1:1') { o.r1 = 0; return o; }
    if (m[2]) { const k = m[2].match(/^([A-Z]+)(\d+)(?::([A-Z]+)(\d*))?$/); const c = l => l.split('').reduce((a, x) => a * 26 + x.charCodeAt(0) - 64, 0) - 1; o.c0 = c(k[1]); o.r0 = +k[2] - 1; o.c1 = k[3] ? c(k[3]) : o.c0; o.r1 = k[3] ? (k[4] ? +k[4] - 1 : 1e9) : o.r0; } return o; }
  lies(f, r) { const o = this.bereich(r), s = this.blatt(f, o.title); const out = [];
    for (let i = o.r0; i <= Math.min(o.r1, s.rows.length - 1); i++) { const z = (s.rows[i] || []).slice(o.c0, o.c1 + 1).map(v => v === undefined ? '' : v); while (z.length && z[z.length - 1] === '') z.pop(); out.push(z); }
    while (out.length && !out[out.length - 1].length) out.pop(); return Object.assign({ range: r, majorDimension: 'ROWS' }, out.length ? { values: out } : {}); }
  geaendert(f) { f.version++; f.modifiedTime = new Date().toISOString(); }
  batch(f, requests) {
    const S = JSON.parse(JSON.stringify(f.sheets)); const von = id => { const s = S.find(x => x.sheetId === id); if (!s) throw this.err(400, 'No grid with id: ' + id); return s; };
    const w = c => { const v = c.userEnteredValue; return v ? Object.values(v)[0] : ''; };
    for (const q of requests) { const [k, a] = Object.entries(q)[0];
      if (k === 'addSheet') { if (S.some(x => x.title === a.properties.title)) throw this.err(400, 'A sheet with the name "' + a.properties.title + '" already exists.'); S.push({ sheetId: a.properties.sheetId, title: a.properties.title, rows: [], meta: [], datum: [] }); }
      else if (k === 'createDeveloperMetadata') { const m = a.developerMetadata; von(m.location.sheetId).meta.push({ metadataKey: m.metadataKey, metadataValue: m.metadataValue }); }
      else if (k === 'updateCells') { const s = von(a.start.sheetId); a.rows.forEach((r, i) => { s.rows[a.start.rowIndex + i] = r.values.map(w); }); }
      else if (k === 'repeatCell') von(a.range.sheetId).datum.push(a.range.startColumnIndex);
      else if (k === 'deleteSheet') { von(a.sheetId); S.splice(S.findIndex(x => x.sheetId === a.sheetId), 1); if (!S.length) throw this.err(400, "You can't remove all the sheets in a document."); }
      else if (k === 'appendCells') { const s = von(a.sheetId); let n = s.rows.length; while (n && !(s.rows[n - 1] || []).some(v => v !== '' && v !== undefined)) n--; a.rows.forEach((r, i) => { if (this.verliere && this.verliere(s.title, r)) return; s.rows.splice(n++, 0, r.values.map(w)); }); }
      else if (k === 'deleteDimension') { const s = von(a.range.sheetId); s.rows.splice(a.range.startIndex, a.range.endIndex - a.range.startIndex); }
      else throw this.err(400, 'unbekannt: ' + k); }
    f.sheets = S; this.geaendert(f); return {};
  }
  handle(method, url, body) {
    const u = new URL(url), p = decodeURIComponent(u.pathname); this.calls.push(method + ' ' + p); this.reqs.push({ method, url, body }); let m;
    if (this.vorher) { const h = this.vorher(method, p, body); if (h) throw h; }
    if (u.host === 'sheets.googleapis.com') {
      if (p === '/v4/spreadsheets') { const f = this.neu({ name: body.properties.title, mimeType: 'application/vnd.google-apps.spreadsheet', sheets: [{ sheetId: 0, title: 'Tabellenblatt1', rows: [], meta: [], datum: [] }] }); return { spreadsheetId: f.id, sheets: [{ properties: { sheetId: 0 } }] }; }
      m = p.match(/^\/v4\/spreadsheets\/([^/:]+)(.*)$/); const f = this.file(m[1]), rest = m[2];
      if (rest === '') return { sheets: f.sheets.map(s => Object.assign({ properties: { sheetId: s.sheetId, title: s.title } }, s.meta.length ? { developerMetadata: s.meta } : {})) };
      if (rest === ':batchUpdate') return this.batch(f, body.requests);
      if (rest === '/values:batchGet') return { valueRanges: u.searchParams.getAll('ranges').map(r => this.lies(f, r)) };
      if (rest === '/values:batchUpdate') { if (body.valueInputOption !== 'RAW') throw this.err(400, 'RAW erwartet');
        body.data.forEach(d => { const o = this.bereich(d.range), s = this.blatt(f, o.title); d.values.forEach((r, i) => { const z = s.rows[o.r0 + i] = s.rows[o.r0 + i] || []; r.forEach((v, j) => { if (v !== null) z[o.c0 + j] = v; }); }); }); this.geaendert(f); return {}; }
    }
    if (p === '/drive/v3/about') return { user: this.konto };
    if (p === '/drive/v3/files' && method === 'GET') { const q = u.searchParams.get('q'); const props = [...q.matchAll(/appProperties has \{ key='([^']+)' and value='([^']+)' \}/g)], par = (q.match(/'([^']+)' in parents/) || [])[1], mt = (q.match(/mimeType='([^']+)'/) || [])[1];
      const l = Object.values(this.files).filter(f => !f.trashed && (!par || f.parents.includes(par)) && (!mt || f.mimeType === mt) && props.some(x => f.appProperties[x[1]] === x[2])); const by = (u.searchParams.get('orderBy') || '').split(' ')[0]; if (by) l.sort((a, b) => String(b[by]).localeCompare(String(a[by]))); return { files: l }; }
    if (p === '/drive/v3/files' && method === 'POST') return this.neu(Object.assign({}, body, { parents: body.parents || ['ROOT'] }));
    if (m = p.match(/^\/drive\/v3\/files\/([^/]+)(\/.*)?$/)) { const f = this.file(m[1]);
      if (!m[2] && method === 'GET') return f;
      if (!m[2] && method === 'PATCH') { const { appProperties, ...r } = body; Object.assign(f, r); if (appProperties) Object.assign(f.appProperties, appProperties); f.version++; return { id: f.id }; }
      if (m[2] === '/copy') return this.neu({ name: body.name, mimeType: f.mimeType, parents: body.parents, appProperties: Object.assign({}, f.appProperties, body.appProperties), sheets: JSON.parse(JSON.stringify(f.sheets)) });
      if (m[2] === '/export') return Buffer.from('PK-google-xlsx');
      if (m[2] === '/permissions') return { permissions: f.perms || [{ id: 'own', role: 'owner', type: 'user', displayName: 'Familie Test', emailAddress: 'familie@example.org' }] };
      if (m[2].startsWith('/permissions/') && method === 'DELETE') { f.perms = f.perms.filter(x => x.id !== m[2].split('/')[2]); return null; } }
    throw this.err(400, 'Mock Google: unbekannt ' + method + ' ' + p);
  }
  mappen() { return Object.values(this.files).filter(f => f.appProperties.abcKontakte === 'mappe' && !f.trashed); }
  objs(f, tab) { const s = f.sheets.find(x => x.meta.some(m => m.metadataValue === tab)); const h = s.rows[0]; return s.rows.slice(1).filter(r => (r || []).some(v => v !== '' && v !== undefined)).map(r => Object.fromEntries(h.map((x, i) => [x, r[i] === undefined ? '' : r[i]]))); }
}
async function attachGoogle(page, g) {
  // Anmeldeseite: leitet wie Google zurück. prompt=none scheitert ohne Sitzung im Browser.
  await page.route(/accounts\.google\.com\/o\/oauth2\/v2\/auth/, async r => { const q = new URL(r.request().url()).searchParams; g.logins = (g.logins || []).concat([Object.fromEntries(q)]);
    const p = new URLSearchParams({ state: q.get('state') });
    if (q.get('prompt') === 'none' && !g.sitzung) p.set('error', 'interaction_required'); else { const t = 'tok' + g.logins.length; g.tokens.add(t); p.set('access_token', t); p.set('expires_in', String(g.dauer || 3600)); p.set('scope', g.recht ? q.get('scope') : 'openid'); g.sitzung = true; }
    await r.fulfill({ status: 302, headers: { Location: q.get('redirect_uri') + '#' + p } }); });
  const cors = { 'access-control-allow-origin': '*', 'access-control-allow-headers': '*', 'access-control-allow-methods': '*' };
  await page.route(/^https:\/\/(sheets|www)\.googleapis\.com\//, async route => { const q = route.request(); if (q.method() === 'OPTIONS') return route.fulfill({ status: 204, headers: cors });
    let body = null; try { body = q.postDataJSON(); } catch (e) {}
    try { if (!g.tokens.has((q.headers().authorization || '').replace('Bearer ', ''))) throw g.err(401, 'Invalid Credentials');
      const r = g.handle(q.method(), q.url(), body); if (Buffer.isBuffer(r)) return await route.fulfill({ status: 200, headers: cors, contentType: 'application/octet-stream', body: r });
      await route.fulfill({ status: r === null ? 204 : 200, headers: cors, contentType: 'application/json', body: r === null ? '' : JSON.stringify(r) }); }
    catch (e) { await route.fulfill({ status: e.status || 500, headers: cors, contentType: 'application/json', body: JSON.stringify({ error: { code: e.status, message: e.message } }) }); } });
}
module.exports = { MockGoogle, attachGoogle };
