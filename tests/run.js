/* Automatische Prüfung von ABC Kontakte, läuft bei jedem Pull Request (.github/workflows/tests.yml).
 * Nur erfundene Demodaten, keine Anmeldung, kein Netz nach außen (Microsoft Graph ist nachgebaut).
 * Aufruf: cd tests && npm ci && npx playwright install chromium && node run.js
 */
const http = require('http'), fs = require('fs'), path = require('path');
const { chromium } = require('playwright');
const { MockWB, attach } = require('./mockgraph.js');
const ROOT = path.resolve(__dirname, '..');
const TYPES = { '.html': 'text/html', '.js': 'application/javascript', '.css': 'text/css', '.json': 'application/json', '.png': 'image/png', '.woff2': 'font/woff2', '.webmanifest': 'application/manifest+json' };
const wait = ms => new Promise(r => setTimeout(r, ms));
let fails = 0; const ok = (cond, msg) => { console.log((cond ? '  ✓ ' : '  ✗ ') + msg); if (!cond) fails++; };

const server = http.createServer((req, res) => {
  const p = path.join(ROOT, decodeURIComponent(req.url.split('?')[0]).replace(/\/$/, '/index.html'));
  if (!p.startsWith(ROOT) || !fs.existsSync(p) || fs.statSync(p).isDirectory()) { res.writeHead(404); res.end(); return; }
  res.writeHead(200, { 'Content-Type': TYPES[path.extname(p)] || 'application/octet-stream' }); fs.createReadStream(p).pipe(res);
});

(async () => {
  await new Promise(r => server.listen(0, '127.0.0.1', r));
  const BASE = 'http://127.0.0.1:' + server.address().port + '/index.html';
  const b = await chromium.launch();
  const page = async (ctxOpts = {}) => {
    const ctx = await b.newContext(Object.assign({ viewport: { width: 1280, height: 860 }, serviceWorkers: 'block' }, ctxOpts)); const pg = await ctx.newPage(); const errs = [], outside = [];
    pg.on('pageerror', e => errs.push(e.message + (process.env.STACK ? e.stack : ''))); pg.on('dialog', d => d.accept().catch(() => {}));
    pg.on('console', m => { if (/Content Security Policy|Refused to/.test(m.text())) errs.push('CSP: ' + m.text().slice(0, 160)); });
    await pg.route(/^https?:\/\/(?!127\.0\.0\.1|graph\.microsoft\.com|api\.onedrive\.com)/, r => { outside.push(r.request().url()); r.abort(); });
    return { ctx, pg, errs, outside };
  };

  console.log('1. Demo startet ohne Fehler');
  { const { ctx, pg, errs } = await page();
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1500);
    for (const v of ['kontakte', 'pruefen', 'gruppen', 'ehrentage', 'auswertung', 'protokoll', 'einstellungen', 'start']) { await pg.evaluate(v => { location.hash = v; }, v); await pg.waitForTimeout(300); }
    ok(await pg.evaluate(() => window.XLSX && XLSX.version >= '0.20.2'), 'Excel-Bibliothek ab 0.20.2 aus vendor/');
    ok((await pg.locator('#klist, .view').count()) > 0, 'Ansichten werden gezeigt');
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));

    console.log('2. vCard-Rundlauf (Demodaten)');
    const r = await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(); let n = 0; const bad = [];
      S.per.forEach(p => { const rec = A.parseVcard(A.toVcard(p.id))[0] || {}; n++;
        const want = [p.vorname, p.nachname, p.geburtstag || ''].join('|'), got = [rec.vorname, rec.nachname, rec.geburtstag || ''].join('|');
        if (want !== got) bad.push(want + ' ≠ ' + got); });
      return { n, bad: bad.slice(0, 5) }; });
    ok(r.n > 5 && r.bad.length === 0, r.n + ' Personen als vCard hin und zurück ' + r.bad.join('; '));

    console.log('3. Excel-Rundlauf über die Speicherschicht');
    const x = await pg.evaluate(() => { const { SCHEMA, headersOf } = window.KB_SCHEMA, T = window.KB_STORE_TEST, S = window.KB_TEST_API.S(); const bad = []; let n = 0;
      const wb = XLSX.utils.book_new();
      for (const [k, spec] of Object.entries(SCHEMA)) { if (k === 'set') continue; const rows = (S[k] || []).map(o => T.toRow(o, spec.cols, S).map(v => typeof v === 'string' ? v.replace(/^'/, '') : v));
        XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([headersOf(spec.cols), ...rows]), spec.sheet.slice(0, 31)); }
      const back = XLSX.read(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }), { type: 'array' });
      for (const [k, spec] of Object.entries(SCHEMA)) { if (k === 'set') continue; const aoa = XLSX.utils.sheet_to_json(back.Sheets[spec.sheet.slice(0, 31)], { header: 1, defval: '' });
        const hidx = {}; aoa[0].forEach((h, i) => { hidx[h] = i; }); const dc = spec.cols.filter(c => c[2] !== 'x');
        aoa.slice(1).forEach((v, i) => { const o = T.fromRow(v, hidx, spec.cols); const a = JSON.stringify(T.toRow(o, dc, {})), e = JSON.stringify(T.toRow(S[k][i], dc, {})); n++; if (a !== e) bad.push(k + ' ' + (S[k][i].id || i)); }); }
      return { n, bad: bad.slice(0, 5) }; });
    ok(x.n > 20 && x.bad.length === 0, x.n + ' Zeilen in alle Blätter geschrieben und gleich zurückgelesen ' + x.bad.join(', '));

    console.log('3a. Nutzungsprotokoll zählt Abläufe, aber keine Kontaktdaten');
    await pg.evaluate(() => { location.hash = 'kontakte'; }); await pg.waitForTimeout(300);
    const n0 = await pg.evaluate(() => JSON.stringify(window.KB_TEST_NUTZUNG.NZ().m));
    ok(/Ansicht kontakte/.test(n0), 'Seitenwechsel gezählt');
    // Dialog öffnen und ohne Speichern schließen = Abbruch
    const opener = pg.locator('[data-act="newAny"], [data-act="newPerson"]').first();
    if (await opener.count()) { await opener.click(); await pg.waitForTimeout(300); await pg.keyboard.press('Escape'); await pg.waitForTimeout(200); }
    const nz = await pg.evaluate(() => { const T = window.KB_TEST_NUTZUNG, A = window.KB_TEST_API, S = A.S(); const m = T.NZ().m[T.monat()]; const b = T.bericht(T.monat());
      const namen = S.per.map(p => p.nachname).concat(S.per.map(p => p.vorname)).filter(x => x && x.length > 3);
      return { abbr: Object.values(m).some(z => z[1] > 0), leak: namen.filter(x => new RegExp('\\b' + x + '\\b').test(b)).slice(0, 3), b: b.slice(0, 60) }; });
    ok(nz.abbr, 'geschlossener Dialog als Abbruch gezählt');
    ok(nz.leak.length === 0 && /Nutzungsbericht/.test(nz.b), 'Monatsbericht ohne Namen aus den Kontakten ' + nz.leak.join(', '));
    await pg.evaluate(() => { location.hash = 'einstellungen'; }); await pg.waitForTimeout(300);
    await pg.click('[data-act="stab"][data-t="app"]'); await pg.waitForTimeout(200);
    ok(await pg.locator('#nzPanel [data-act="nzBericht"]').count() === 1, 'Einstellungen zeigen „Nutzung der Abläufe“ mit Monatsbericht');
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('4. Laden und Speichern mit nachgebauter Mappe');
  { const wb = new MockWB(); const { ctx, pg, errs, outside } = await page({ acceptDownloads: true });
    await attach(pg, wb);
    await pg.addInitScript(() => { window.KB_TEST_TOKEN = 't'; localStorage.setItem('kb-mappe-v2', JSON.stringify({ driveId: 'D1', itemId: 'ITEM1', name: 'Kontaktbasis_Test.xlsx', parentId: 'ROOT' })); });
    const idle = async () => { for (let i = 0; i < 40; i++) { await wait(400); const s = await pg.evaluate(() => ({ p: KB_STORE.pending, b: !!KB_STORE.busy })); if (!s.p && !s.b && i > 2) return; } };
    const per = () => wb.tableObjs('tblPersonen').filter(r => r['Personen-ID']).map(r => r.Vorname + ':' + (r.Notiz || ''));
    await pg.goto(BASE); await pg.waitForTimeout(2000);
    ok(Object.keys(wb.tables).length >= 10, 'leere Mappe: alle Tabellen angelegt');
    ok(wb.batches >= 1 && wb.sessions >= 1, 'Tabellen gebündelt in einer Excel-Sitzung gelesen');
    await pg.evaluate(() => { const S = KB_STORE.S || window.KB_TEST_API.S(); S.per.push({ id: 'P-001', famId: '', vorname: 'Anna', nachname: 'Test', kreise: [], status: 'aktiv', notiz: '' }, { id: 'P-002', famId: '', vorname: 'Bert', nachname: 'Zweit', kreise: [], status: 'aktiv', notiz: '' }); KB_STORE.schedule(S); });
    await idle(); ok(per().join() === 'Anna:,Bert:', 'zwei Personen gespeichert');
    await pg.reload(); await pg.waitForTimeout(2000); await idle();
    ok(await pg.evaluate(() => window.KB_TEST_API.S().per.length) === 2, 'nach Neuladen wieder da');
    // gleichzeitige Änderung
    const tp = wb.tables.tblPersonen, ni = wb.tableValues(tp)[0].indexOf('Notiz'); wb.set(tp.sheet, tp.r0 + 1, tp.c0 + ni, 'Excel'); wb.etag++;
    await pg.evaluate(() => { const S = window.KB_TEST_API.S(); S.per[0].notiz = 'App'; KB_STORE.schedule(S); }); await idle(); await pg.waitForTimeout(300);
    ok(per()[0] === 'Anna:Excel' && await pg.locator('.modal [data-act="confPick"]').count() === 2, 'gleichzeitige Änderung erkannt, nichts überschrieben');
    await pg.click('.modal [data-act="confPick"][data-w="meine"]'); await idle(); ok(per()[0] === 'Anna:App', 'eigene Fassung nach Wahl geschrieben');
    // umsortiert beim Schreiben
    wb.keyReads = 0; wb.sortOnKeyRead = true; await pg.evaluate(() => { const S = window.KB_TEST_API.S(); S.per[1].notiz = 'B'; KB_STORE.schedule(S); }); await idle(); await wait(2500); await idle();
    ok(per().sort().join() === 'Anna:App,Bert:B', 'Mappe umsortiert: Änderung landet trotzdem in der richtigen Zeile');
    // ohne Netz
    wb.failAll = true; await pg.evaluate(() => { const S = window.KB_TEST_API.S(); S.per[0].notiz = 'offline'; KB_STORE.schedule(S); }); await wait(8000);
    ok(await pg.locator('#kbOffen:not([hidden])').count() === 1 && await pg.evaluate(() => !!localStorage.getItem('kb-offen-v1')), 'ohne Netz: Hinweis sichtbar, Änderung im Gerät gehalten');
    wb.failAll = false; await pg.reload(); await pg.waitForTimeout(2500); await idle();
    ok(per().includes('Anna:offline'), 'nach Neustart nachgeholt');
    // Nutzungsprotokoll landet im Blatt „Nutzung“
    await pg.evaluate(() => { location.hash = 'protokoll'; }); await pg.waitForTimeout(200);
    await pg.evaluate(() => { const S = window.KB_TEST_API.S(); window.KB_TEST_NUTZUNG.merge(S); KB_STORE.schedule(S); }); await idle();
    const nr = (wb.tableObjs('tblNutzung') || []).filter(r => r['Schlüssel']);
    ok(nr.some(r => r.Ablauf === 'Ansicht protokoll' && +r.Anzahl >= 1), 'Zähler im Blatt „Nutzung“ gespeichert');
    // Sicherung
    await pg.evaluate(() => { location.hash = 'start'; }); await pg.waitForTimeout(300);
    await pg.click('.panel:has(h3:text("Sicherung")) [data-act="bakNow"]'); await wait(2500);
    ok(wb.files.length === 1 && wb.monitorPolls >= 2, 'Sicherung wartet auf die fertige Kopie');
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    ok(outside.length === 0, 'keine Verbindung nach außen ' + outside.slice(0, 3).join(' '));
    await ctx.close(); }

  await b.close(); server.close();
  console.log(fails ? fails + ' Prüfungen fehlgeschlagen' : 'Alle Prüfungen bestanden');
  process.exit(fails ? 1 : 0);
})().catch(e => { console.error(e); process.exit(1); });
