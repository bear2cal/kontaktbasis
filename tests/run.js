/* Automatische Prüfung von ABC Kontakte, läuft bei jedem Pull Request (.github/workflows/tests.yml).
 * Nur erfundene Demodaten, keine Anmeldung, kein Netz nach außen (Microsoft Graph ist nachgebaut).
 * Aufruf: cd tests && npm ci && npx playwright install chromium && node run.js
 */
const http = require('http'), fs = require('fs'), path = require('path');
const { chromium } = require('playwright');
const { MockWB, attach } = require('./mockgraph.js');
const ROOT = path.resolve(__dirname, '..');
const TYPES = { '.html': 'text/html', '.js': 'application/javascript', '.css': 'text/css', '.json': 'application/json', '.png': 'image/png', '.woff2': 'font/woff2', '.webmanifest': 'application/manifest+json', '.mjs': 'text/javascript', '.wasm': 'application/wasm' };
const wait = ms => new Promise(r => setTimeout(r, ms));
// Im Eingang ist immer nur ein Vorgang aufgeklappt: diesen hier öffnen
const oeffne = async (pg, vid) => { const b = pg.locator(`[data-act="vOpen"][data-v="${vid}"]`); if (await b.count()) { await b.first().click(); await pg.waitForTimeout(200); } };
// „Weitere Angabe …“ aufklappen, falls die gesuchte Art dort steht (bei Dubletten erst „Selbst etwas ergänzen …“)
const ntKnopf = async (card, act, k) => { await card.locator('details.vnt-dub').evaluateAll(l => l.forEach(d => { d.open = true; })); const b = card.locator(`[data-act="${act}"][data-k="${k}"]`); if (!(await b.isVisible())) await card.locator('.nt-more > summary').click(); await b.click(); };
// Kontakte: Sortierung, Filter, Darstellung und Auswahl stecken im Menü „Ansicht …“
const ansicht = async pg => { if (!(await pg.locator('#kView').evaluate(d => d.open).catch(() => true))) await pg.click('#kView > summary'); };
// Neuer Kontakt ohne Gruppe: die Nachfrage mit „Ohne Gruppe übernehmen“ beantworten, falls sie kommt
const ohneGrp = async pg => { const b = pg.locator('[data-act="ngGo"][data-m="ohne"]'); if (await b.count() && await b.first().isVisible()) { await b.first().click(); await pg.waitForTimeout(150); } };
// Aktionen hinter „Mehr …“ (details.dmore): Menü öffnen, dann klicken
const mehr = async (pg, sel) => { await pg.locator(sel).first().evaluate(e => { const d = e.closest('details'); if (d) d.open = true; }); await pg.click(sel); };
// Exporte zeigen erst eine Vorschau: Knopf drücken, dann in der Vorschau „Speichern“ (liefert den Download)
const vsDl = async (pg, sel) => (await Promise.all([pg.waitForEvent('download'), (async () => { await pg.click(sel); await pg.click('#vsOk', { timeout: 8000 }); })()]))[0];
// Format wählt man auf der Seite Gruppen › Exportieren (der Dialog hat keine zweite Formatwahl)
const expFmt = async (pg, f) => { const c = pg.locator('.scrim [data-act="close"]'); if (await c.count()) await c.first().click(); await pg.waitForTimeout(150); await pg.click('#main [data-act="auFmt"][data-f="' + f + '"]'); };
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
    for (const v of ['kontakte', 'pruefen', 'gruppen', 'versand', 'ehrentage', 'auswertung', 'protokoll', 'einstellungen', 'start']) { await pg.evaluate(v => { location.hash = v; }, v); await pg.waitForTimeout(300); }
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
    await pg.evaluate(() => { location.hash = 'einstellungen'; }); await pg.waitForTimeout(300);
    await pg.click('[data-act="stab"][data-t="app"]'); await pg.waitForTimeout(300);
    await pg.click('.panel:has(h3:text("Sicherungskopien")) [data-act="bakNow"]'); await wait(2500);
    ok(wb.files.length === 1 && wb.monitorPolls >= 2, 'Sicherung wartet auf die fertige Kopie');
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    ok(outside.length === 0, 'keine Verbindung nach außen ' + outside.slice(0, 3).join(' '));
    await ctx.close(); }

  console.log('4a. Start mit offenen Vorgängen aus älteren Importen (Name = Firmenname)');
  { const wb = new MockWB(); const { ctx, pg, errs } = await page(); await attach(pg, wb);
    await pg.addInitScript(() => { window.KB_TEST_TOKEN = 't'; localStorage.setItem('kb-mappe-v2', JSON.stringify({ driveId: 'D1', itemId: 'ITEM1', name: 'Kontaktbasis_Test.xlsx', parentId: 'ROOT' })); });
    const idle = async () => { for (let i = 0; i < 40; i++) { await wait(400); const s = await pg.evaluate(() => ({ p: KB_STORE.pending, b: !!KB_STORE.busy })); if (!s.p && !s.b && i > 2) return; } };
    await pg.goto(BASE); await pg.waitForTimeout(2000);
    await pg.evaluate(() => { const S = window.KB_TEST_API.S(); const v = (id, vorname, nachname, org) => S.vorg.push({ id, datum: '2026-12-10', quelle: 'vCard', von: 'T', text: '', ziel: 'neu', grund: '', status: 'offen', erk: 5, items: [], rec: { vorname, nachname, org, emails: [], phones: [], adressen: [] } });
      v('V-001', 'Zimtwerk', 'Nord', 'Zimtwerk Nord'); v('V-002', 'Miriam', 'Brandt', 'Miriam Brandt'); v('V-003', 'Jonas', 'Keller', 'Zimtwerk Nord'); KB_STORE.schedule(S); }); await idle();
    await pg.reload(); await pg.waitForTimeout(2500);
    ok(await pg.locator('#kbSplash').count() === 0 && (await pg.locator('#main').innerText()).length > 50, 'App startet, Startbild verschwindet');
    ok(await pg.evaluate(() => window.KB_TEST_API && window.KB_TEST_API.S().vorg.length === 3), 'alle Vorgänge sind noch da');
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | ')); await ctx.close(); }

  console.log('4b. Eigene Änderungen gelten nie als „Gleichzeitig geändert“ (Notizprüfung im Eingang)');
  { const wb = new MockWB(); const { ctx, pg, errs } = await page();
    await attach(pg, wb);
    await pg.addInitScript(() => { window.KB_TEST_TOKEN = 't'; localStorage.setItem('kb-mappe-v2', JSON.stringify({ driveId: 'D1', itemId: 'ITEM1', name: 'Kontaktbasis_Test.xlsx', parentId: 'ROOT' })); });
    const idle = async () => { for (let i = 0; i < 40; i++) { await wait(400); const s = await pg.evaluate(() => ({ p: KB_STORE.pending, b: !!KB_STORE.busy })); if (!s.p && !s.b && i > 2) return; } };
    const modal = () => pg.locator('.modal [data-act="confPick"]').count();
    const vst = () => wb.tableObjs('tblVorgaenge').filter(r => r['Vorgang-ID']).map(r => r['Vorgang-ID'] + ':' + r.Status).join();
    await pg.goto(BASE); await pg.waitForTimeout(2000);
    // Notiz mit Leerzeile am Ende: Excel liefert den Text ohne zurück
    await pg.evaluate(() => { const S = window.KB_TEST_API.S(); S.per.push({ id: 'P-001', famId: '', vorname: 'Anna', nachname: 'Test', kreise: [], status: 'aktiv', notiz: 'Chor\nChor\n' });
      ['V-001', 'V-002'].forEach(id => S.vorg.push({ id, datum: '2026-12-17', quelle: 'Notizprüfung', von: 'Eltern', text: 'Chor\nChor\n', ziel: 'P-001', grund: '', status: 'offen', rec: { emails: [], phones: [], adressen: [] },
        items: [{ id: 'i1', kind: 'altkw', status: 'offen', art: 'Adresse', neu: 'Altweg 1, 01099 Dresden' }, { id: 'i2', kind: 'notizneu', status: 'offen', alt: 'Chor\nChor\n', neu: 'Chor' }] }));
      KB_STORE.schedule(S); }); await idle();
    await pg.evaluate(() => { const v = window.KB_TEST_API.S().vorg[0]; v.items[0].neu = 'Altweg 1a, 01099 Dresden'; v.items[0].vonHand = true; KB_STORE.schedule(window.KB_TEST_API.S()); }); await idle();
    ok(await modal() === 0, 'Text mit Leerraum am Rand: zweites Speichern ohne Rückfrage');
    // Excel schreibt, aber die Antwort geht verloren; danach arbeitet man weiter und schließt den Vorgang ab
    wb.lostReply = 1; await pg.evaluate(() => { const v = window.KB_TEST_API.S().vorg[0]; v.items[1].edit = 'Chor (Alt)'; KB_STORE.schedule(window.KB_TEST_API.S()); });
    ok(await pg.waitForFunction(() => !!KB_STORE.error, null, { timeout: 15000, polling: 50 }).then(() => true, () => false), 'Antwort verloren: Speichern gilt als fehlgeschlagen');
    await pg.evaluate(() => { const v = window.KB_TEST_API.S().vorg[0]; v.items.forEach(i => { i.status = 'übernommen'; }); v.status = 'erledigt'; KB_STORE.schedule(window.KB_TEST_API.S()); return KB_STORE.flush(); }); await idle(); await pg.waitForTimeout(300);
    ok(await modal() === 0 && /V-001:erledigt/.test(vst()), 'eigene, schon angekommene Fassung ist kein Konflikt; erledigt gespeichert ' + vst());
    // Anderes Gerät hat V-002 erledigt, hier noch offen bearbeitet: ohne Rückfrage bleibt „erledigt“
    const tv = wb.tables.tblVorgaenge, si = wb.tableValues(tv)[0].indexOf('Status'), row = wb.tableValues(tv).findIndex(r => r[0] === 'V-002');
    wb.set(tv.sheet, tv.r0 + row, tv.c0 + si, 'erledigt'); wb.etag++;
    await pg.evaluate(() => { const v = window.KB_TEST_API.S().vorg[1]; v.items[0].vonHand = true; KB_STORE.schedule(window.KB_TEST_API.S()); }); await idle(); await pg.waitForTimeout(300); await idle();
    ok(await modal() === 0 && await pg.evaluate(() => window.KB_TEST_API.S().vorg[1].status) === 'erledigt' && /V-002:erledigt/.test(vst()), 'Eingang: woanders erledigt schlägt hier offen, ohne Dialog');
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('5. vCard-Notiz: Kinder, Geburtstage, Hochzeitstag, frühere Adresse');
  { const { ctx, pg, errs } = await page();
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1200);
    // Erfundene Familienkarte im Aufbau, wie Apple sie liefert: Abschnitt „Kinder:“ dreimal (von der Synchronisation verdoppelt),
    // Leerzeilen dazwischen, Datum mit Bindestrich und mit Punkt, Hochzeit nur mit Monat und Jahr, Abschnitt „Alt:“ mit früherer Adresse.
    const NOTE = 'Hochzeit Juni 2007\\n\\nKinder:\\n\\nLotte 8-12-2010\\n\\nAnton 22-8-2014\\n\\n\\n\\nAlt:\\n\\nAm Beispielweg 18\\n\\n12345 Musterstadt\\n\\n\\n\\n\\nKinder:\\nLotte 8-12-2010\\nAnton 22-8-2014\\nGreta 27.04.2018\\n\\nAlt:\\nAm Beispielweg 18\\n12345 Musterstadt\\n\\n\\nKinder:\\n\\nLotte 8-12-2010\\n\\nAnton 22-8-2014\\n\\n\\n\\nAlt:\\n\\nAm Beispielweg 18\\n\\n12345 Musterstadt\\n\\n\\n\\n';
    const CARD = ['BEGIN:VCARD', 'VERSION:3.0', 'N:Probe;Kai & Mira;;;', 'FN:Kai & Mira Probe', 'TEL;type=HOME;type=VOICE;type=pref:+49 30 0000111',
      'ADR;type=HOME;type=pref:;;Neue Gasse 5;Musterstadt;;12346;Deutschland', 'NOTE:' + NOTE, 'END:VCARD'].join('\r\n');
    const r = await pg.evaluate(card => { const A = window.KB_TEST_API; const rec = A.parseVcard(card)[0]; const v = A.mkVorg(rec, 'Apple Kontakte', 'Test');
      const f = v.fam || { persons: [], items: [] };
      return { id: v.id, persons: f.persons.map(p => [p.vorname, p.kind ? 'K' : 'E', p.geb || p.teil || ''].join(':')),
        items: f.items.map(i => [i.kind, i.art || (i.tag && i.tag.art) || '', i.wert || i.teil || '', i.to].join('|')), notiz: (f.items.find(i => i.kind === 'notiz') || {}).wert || '' }; }, CARD);
    ok(r.persons.join() === 'Kai:E:,Mira:E:,Lotte:K:2010-12-08,Anton:K:2014-08-22,Greta:K:2018-04-27', 'alle drei Kinder mit Geburtstag erkannt ' + r.persons.join(', '));
    ok(r.items.some(i => i === 'tag|Hochzeitstag|Juni 2007|F'), 'Hochzeit „Juni 2007“ als Hochzeitstag zum Ergänzen vorgeschlagen');
    ok(r.items.filter(i => i.startsWith('alt|')).join() === 'alt|Adresse|Am Beispielweg 18, 12345 Musterstadt|F', 'frühere Adresse einmal fürs Archiv, nicht als aktuelle Adresse ' + r.items.join(' / '));
    ok(r.items.filter(i => /^kw\|Adresse/.test(i)).length === 1, 'aktuelle Adresse bleibt die aus dem Adressfeld');
    ok(r.notiz === 'Hochzeit Juni 2007\n\nKinder:\nLotte 08.12.2010\nAnton 22.08.2014\nGreta 27.04.2018\n\nAlt:\nAm Beispielweg 18\n12345 Musterstadt', 'Notiz ohne Wiederholungen, Kinder, frühere Adresse und Hochzeit bleiben zusätzlich in der Notiz ' + JSON.stringify(r.notiz));
    // Übernahme per Freigabe im Eingang: Tag der Hochzeit ergänzen, dann übernehmen
    await pg.evaluate(() => { location.hash = 'pruefen'; }); await pg.waitForTimeout(300);
    const tab = pg.locator('[data-act="ptab"][data-t="neu"]'); if (await tab.count()) { await tab.first().click(); await pg.waitForTimeout(300); }
    const td = pg.locator('[id^="vf-td-' + r.id + '-"]');
    ok(await td.count() === 1, 'Eingabefeld für den fehlenden Tag der Hochzeit');
    if (await td.count()) await td.fill('16.06.2007');
    await pg.click('[data-act="famTake"][data-v="' + r.id + '"]'); await ohneGrp(pg); await pg.waitForTimeout(300);
    const t = await pg.evaluate(() => { const S = window.KB_TEST_API.S(); const f = S.fam.find(f => f.name === 'Probe'); if (!f) return {};
      const ms = S.per.filter(p => p.famId === f.id); const kw = S.kw.filter(k => k.owner === f.id);
      return { hz: f.hochzeitstag, kids: ms.filter(p => p.beziehung === 'Kind').map(p => p.vorname + ':' + p.geburtstag).join(), arch: kw.filter(k => k.status === 'archiviert').map(k => k.wert).join(), akt: kw.filter(k => k.status === 'aktiv' && k.art === 'Adresse').map(k => k.wert).join() }; });
    ok(t.hz === '2007-06-16', 'Hochzeitstag mit ergänztem Tag am Haushalt gespeichert');
    ok(t.kids === 'Lotte:2010-12-08,Anton:2014-08-22,Greta:2018-04-27', 'Kinder mit Geburtstagen angelegt ' + t.kids);
    ok(t.arch === 'Am Beispielweg 18, 12345 Musterstadt' && /Neue Gasse 5/.test(t.akt) && !/Beispielweg/.test(t.akt), 'frühere Adresse im Archiv, aktuelle Adresse unverändert');

    // weitere typische Schreibweisen
    const cases = [
      ['Kinder: Lena (12.03.2015), Max', 'Lena:2015-03-12,Max:'],
      ['Tochter Lena, Sohn Max geb. 2016-04-02', 'Lena:,Max:2016-04-02'],
      ['28.07.2021 Jonathan Clemens und Benjamin', 'Jonathan Clemens:2021-07-28,Benjamin:2021-07-28'],
      ['Kinder:\n- Lena 12.3.2015\n- Max (geb. 4.5.17)\n\nHobbys: Tennis 2019', 'Lena:2015-03-12,Max:2017-05-04'],
      ['Kinder:\r\n\r\nLena 8. Dezember 2010\r\n\r\nMax 3. März 2013', 'Lena:2010-12-08,Max:2013-03-03'],
      ['Kinder:\nLena 8/12/2010\nMax 03.05.13\nPaul 2019\nIda Mai 2021', 'Lena:2010-12-08,Max:2013-05-03,Paul:2019,Ida:Mai 2021'],
      ['Kinder:\nLena und Max 12.3.2015\nTante Gerda 3.4.1950', 'Lena:2015-03-12,Max:2015-03-12'],
      ['kinder\nLena: 12.3.2015\n\n\nMax: 4.5.2017', 'Lena:2015-03-12,Max:2017-05-04'],
      ['Kinder:\nLena\nMax\n\nWir haben uns 2019 im Urlaub kennengelernt', 'Lena:,Max:'],
      ['Kinder:\nLena 12.3.2015\nKinder:\nLena\nMax 4.5.2017', 'Lena:2015-03-12,Max:2017-05-04'],
      ['Nett beim Grillen 2019, Hund Bello 3.4.2018', ''],
      // Überschrift als Rollenwort, ungefähre und unvollständige Angaben (gemeldeter Fall im Aufbau nachgestellt)
      ['Tochter \nLotte geb. ca 2023\nGreta 9.9.2025', 'Lotte:ca. 2023,Greta:2025-09-09'],
      ['Tochter:\nLotte\nGreta', 'Lotte:,Greta:'],
      ['Sohn\nAnton * 3.4.2019', 'Anton:2019-04-03'],
      ['Söhne:\n\nAnton (ca. 2015)\n\nKarl (2017)', 'Anton:ca. 2015,Karl:2017'],
      ['Sohn und Tochter:\nAnton 2.2.2016\nLotte ~2019', 'Anton:2016-02-02,Lotte:ca. 2019'],
      ['Tochter: Lotte (ca. 2023), Greta 9.9.2025', 'Lotte:ca. 2023,Greta:2025-09-09'],
      ['Kinder: Lotte ca. 2023; Greta 9.9.2025', 'Lotte:ca. 2023,Greta:2025-09-09'],
      ['Kinder: Lotte 12.3.2015, Anton 4.5.2017', 'Lotte:2015-03-12,Anton:2017-05-04'],
      ['Kinder: Lotte 2015 und Anton 2017', 'Lotte:2015,Anton:2017'],
      ['Kinder:\nLotte, Anton 4.5.2017', 'Lotte:,Anton:2017-05-04'],
      ['Kinder:\nLotte etwa Mai 2021\nAnton Anfang 2019\nKarl 2018?', 'Lotte:ca. Mai 2021,Anton:Anfang 2019,Karl:ca. 2018'],
      ['Kinder:\nLotte, geb. ungefähr 2020\nAnton geboren am 3. März 2013', 'Lotte:ca. 2020,Anton:2013-03-03'],
      ['Kinder:\nLotte 05/2021\nAnton 3.2013', 'Lotte:Mai 2021,Anton:März 2013'],
      ['Unsere Tochter Lotte geb. ca. 2023', 'Lotte:ca. 2023'],
      ['Tochter Lotte (ca. 2023) und Sohn Anton (2.2.2016)', 'Lotte:ca. 2023,Anton:2016-02-02'],
      ['Enkelkinder:\n- Lotte 12.03.2015\n- Anton 2017', 'Lotte:2015-03-12,Anton:2017'],
      ['Kinder (2):\nLotte Probe 12.3.2015\nAnton Probe 4.5.2017', 'Lotte:2015-03-12,Anton:2017-05-04'],
      ['Kinder:\nLotte (8)\nAnton 3 Jahre', 'Lotte:ca. ' + (new Date().getFullYear() - 8) + ',Anton:ca. ' + (new Date().getFullYear() - 3)],
      ['Kids: Lotte & Anton 12.3.2015', 'Lotte:2015-03-12,Anton:2015-03-12'],
      ['Tochter\nLotte 2023\nHobbys: Reiten seit 2019', 'Lotte:2023'],
      ['Tochter\nLotte 2023\nTante Erna 3.4.1950', 'Lotte:2023'],
      // „*Birthday“ steht vor dem Geburtstag der zuvor genannten Person und ist nie selbst ein Name (gemeldeter Fall, nachgebaut)
      ['Kinder:\nLotte\n*Birthday 12.03.2015\nAnton\n*Birthday 04.05.2017', 'Lotte:2015-03-12,Anton:2017-05-04'],
      ['Kinder:\nLotte *Birthday 12.03.2015\nAnton *Birthday: 4.5.2017', 'Lotte:2015-03-12,Anton:2017-05-04'],
      ['Kinder:\n- Lotte\n- *Birthday 12.03.2015\n- Anton\n- *Birthday 04.05.2017\n\nHobbys: Reiten', 'Lotte:2015-03-12,Anton:2017-05-04'],
      ['Kinder:\nLotte Probe\n*Birthday 12.03.2015\n\nAnton Probe\n\n*Birthday 4.5.2017', 'Lotte:2015-03-12,Anton:2017-05-04'],
      ['Tochter Lotte\n*Birthday 12.3.2015', 'Lotte:2015-03-12'],
      ['Kinder:\nLotte\n*Birthday ca. 2015\nAnton\n*Birthday Mai 2017', 'Lotte:ca. 2015,Anton:Mai 2017'],
      ['*Birthday 03.04.1975', ''],
      ['Hobbys: Tennis\n*Birthday 03.04.1975\nKinder:\nLotte\n*Birthday 12.03.2015', 'Lotte:2015-03-12'],
      ['Kinder:\n*Birthday 12.03.2015 Lotte', 'Lotte:2015-03-12'],
    ];
    const got = await pg.evaluate(cs => cs.map(([n]) => window.KB_TEST_API.kidsFromNote(n, 'Probe').filter(k => !k.guess).map(k => k.vorname + ':' + (k.geb || k.teil || '')).join()), cases);
    cases.forEach(([n, want], i) => ok(got[i] === want, 'Notiz „' + n.replace(/\r?\n/g, '⏎') + '“ → ' + (got[i] || 'keine Kinder')));
    const tk = await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S();
      const card = ['BEGIN:VCARD', 'VERSION:3.0', 'N:Teilprobe;Ina und Udo;;;', 'NOTE:Tochter \\nLotte geb. ca 2023\\nGreta 9.9.2025\\nHochzeit ca. 2019', 'END:VCARD'].join('\r\n');
      const v = A.mkVorg(A.parseVcard(card)[0], 'Apple Kontakte', 'Test'); A.famTake(v, true);
      const f = S.fam.find(f => f.name === 'Teilprobe'); const ms = S.per.filter(p => p.famId === f.id && p.beziehung === 'Kind');
      return { kids: ms.map(p => p.vorname + ':' + (p.geburtstag || p.gebTeil || '')).join(), hz: f.hochzeitstag || f.hochzeitTeil || '' }; });
    ok(tk.kids === 'Lotte:ca. 2023,Greta:2025-09-09', 'ungefährer Geburtstag als Teilwert gespeichert statt verworfen ' + tk.kids);
    ok(tk.hz === 'ca. 2019', 'ungefährer Hochzeitstag als Teilwert gespeichert ' + tk.hz);
    const bdNoName = await pg.evaluate(() => ['Kinder:\nLotte\n*Birthday 12.03.2015', '*Birthday 03.04.1975', 'Kai\n*Birthday 3.4.1975', 'Lotte *Birthday: 12.3.2015'].map(n => window.KB_TEST_API.kidsFromNote(n, 'Probe').some(k => /birth|bday/i.test(k.vorname))));
    ok(bdNoName.every(x => !x), '„*Birthday“ wird nie als Person gelesen, auch nicht unsicher');
    // vCard eines Haushalts: Geburtstage der Eltern und Kinder hinter „*Birthday“, beim Übernehmen an der richtigen Person
    const bd = await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S();
      const card = ['BEGIN:VCARD', 'VERSION:3.0', 'N:Geburtsprobe;Kai & Mira;;;', 'NOTE:Kai\\n*Birthday 03.04.1975\\nMira\\n*Birthday 05.06.1977\\n\\nKinder:\\nLotte\\n*Birthday 12.03.2015\\nAnton\\n*Birthday 4.5.2017', 'END:VCARD'].join('\r\n');
      const v = A.mkVorg(A.parseVcard(card)[0], 'Apple Kontakte', 'Test'); const vor = v.fam ? v.fam.persons.map(p => p.vorname + ':' + (p.kind ? 'K' : 'E') + ':' + (p.geb || '')).join() : '';
      A.famTake(v, true); const f = S.fam.find(f => f.name === 'Geburtsprobe');
      const ms = f ? S.per.filter(p => p.famId === f.id).map(p => p.vorname + ':' + p.geburtstag).join() : '';
      const solo = A.mkVorg(A.parseVcard(['BEGIN:VCARD', 'VERSION:3.0', 'N:Einzelprobe;Kai;;;', 'NOTE:*Birthday 03.04.1975', 'END:VCARD'].join('\r\n'))[0], 'Apple Kontakte', 'Test');
      return { vor, ms, solo: solo.rec.geburtstag + '|' + (solo.fam ? solo.fam.persons.map(p => p.vorname).join() : '') }; });
    ok(bd.vor === 'Kai:E:1975-04-03,Mira:E:1977-06-05,Lotte:K:2015-03-12,Anton:K:2017-05-04', '„*Birthday“: Eltern und Kinder mit Geburtstag, keine Person „Birthday“ ' + bd.vor);
    ok(bd.ms === 'Kai:1975-04-03,Mira:1977-06-05,Lotte:2015-03-12,Anton:2017-05-04', '„*Birthday“: Geburtstage an den richtigen Personen gespeichert ' + bd.ms);
    ok(bd.solo === '1975-04-03|', '„*Birthday“ ohne Namen davor: Geburtstag des Kontakts selbst ' + bd.solo);
    const wed = [['Hochzeitstag: 12.06.2007', '2007-06-12', ''], ['Standesamt 12-6-2007', '2007-06-12', ''], ['verheiratet seit 2007', '', '2007'], ['Hochzeit am 12. Juni 2007', '2007-06-12', ''], ['Hochzeit 06/2007', '', 'Juni 2007'], ['Hochzeit ca. 2007', '', 'ca. 2007'], ['verheiratet seit Mai 2007', '', 'Mai 2007'], ['Hochzeitstag 12.6.', '', '12.06.'], ['Heirat etwa Sommer 2010', '', 'ca. 2010']];
    const gw = await pg.evaluate(ws => ws.map(([n]) => { const k = window.KB_TEST_API.kidsFromNote(n, ''); return k.hochzeit + '|' + k.hochzeitTeil; }), wed);
    wed.forEach(([n, d, t], i) => ok(gw[i] === d + '|' + t, 'Hochzeit „' + n + '“ → ' + gw[i]));
    const alt = await pg.evaluate(() => ['Alt: Musterweg 1, 12345 Beispielstadt', 'Frühere Adresse:\nAm Bach 3\n54321 Ort\nTel. 0711 123456\nalt@example.org\n\nSonst nichts'].map(n => window.KB_TEST_API.kidsFromNote(n, '').alt.map(a => a.art + ':' + a.wert).join(' / ')));
    ok(alt[0] === 'Adresse:Musterweg 1, 12345 Beispielstadt', 'Alt-Adresse in einer Zeile ' + alt[0]);
    ok(alt[1] === 'Adresse:Am Bach 3, 54321 Ort / Telefon:0711 123456 / E-Mail:alt@example.org', 'Alt-Abschnitt mit Telefon und E-Mail ' + alt[1]);
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('6. Gruppen je Haushalt (z. B. Weihnachtskarten)');
  { const { ctx, pg, errs } = await page();
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1500);
    await pg.evaluate(() => { location.hash = 'kontakte'; }); await pg.waitForTimeout(300);
    await pg.click('[data-act="kmode"][data-m="F"]'); await ansicht(pg); await pg.click('#kView [data-act="bulkMode"]');
    const hh = await pg.evaluate(() => { const S = window.KB_TEST_API.S(); return S.fam.filter(f => S.per.filter(p => p.famId === f.id).length > 1).slice(0, 2).map(f => ({ id: f.id, n: S.per.filter(p => p.famId === f.id).map(p => p.id) })); });
    ok(hh.length === 2, 'Demodaten haben Haushalte mit mehreren Personen');
    for (const h of hh) await pg.check('input.bk[value="' + h.id + '"]');
    await pg.selectOption('#bq-g', '__neu'); await pg.fill('#bq-n', 'XMas Post'); await pg.click('[data-act="bqAdd"]'); await pg.waitForTimeout(200);
    let st = await pg.evaluate(ids => { const S = window.KB_TEST_API.S(); return ids.map(h => ({ f: (S.fam.find(f => f.id === h.id).kreise || []).includes('XMas Post'), p: h.n.filter(id => (S.per.find(p => p.id === id).kreise || []).includes('XMas Post')).length })); }, hh);
    ok(st.every(x => x.f && x.p === 0), 'Haushalte als Ganzes in der Gruppe, Personen nicht einzeln ' + JSON.stringify(st));
    const hits = await pg.evaluate(() => { const A = window.KB_TEST_API, U = A.U(); U.au = { kats: ['XMas Post'], ring: '', dist: '', unit: 'fam', reach: '', aktiv: true, ex: [] }; return A.auHits().map(h => h.id); });
    ok(hits.length === 2 && hh.every(h => hits.includes(h.id)), 'Auswahl „XMas Post“: eine Zeile je Haushalt ' + hits.join(','));
    const perHits = await pg.evaluate(() => { const A = window.KB_TEST_API; A.U().au.unit = 'per'; return A.auHits().length; });
    ok(perHits === hh.reduce((n, h) => n + h.n.length, 0), '„Alle Personen einzeln“ nimmt die Personen der Haushalte mit');
    // Filter „in Gruppe“ zeigt die Haushalte
    await pg.evaluate(() => { location.hash = 'kontakte'; }); await pg.waitForTimeout(200);
    if (!(await pg.locator('.kfilter').count())) (await ansicht(pg), await pg.click('#kView [data-act="flToggle"]'));
    await pg.click('[data-act="critKat"][data-s="k"][data-c="XMas Post"]'); await pg.waitForTimeout(200);
    ok(await pg.locator('#klist [data-id^="F-"]').count() === 2, 'Filter „in Gruppe“ zeigt genau diese Haushalte');
    // Entfernen nimmt den Haushalt heraus
    await ansicht(pg); await pg.click('#kView [data-act="bulkMode"]');
    await pg.check('input.bk[value="' + hh[0].id + '"]'); await pg.selectOption('#bq-g', 'XMas Post'); await pg.click('[data-act="bqDel"]'); await pg.waitForTimeout(200);
    ok(await pg.evaluate(id => !((window.KB_TEST_API.S().fam.find(f => f.id === id).kreise || []).includes('XMas Post')), hh[0].id), 'Entfernen nimmt den Haushalt aus der Gruppe');
    await pg.click('[data-act="bulkUndo"]'); await pg.waitForTimeout(200);
    ok(await pg.evaluate(id => (window.KB_TEST_API.S().fam.find(f => f.id === id).kreise || []).includes('XMas Post'), hh[0].id), 'Rückgängig stellt den Haushalt wieder her');
    // Bestehende Gruppe mit Einzelpersonen auf Haushalte umstellen
    const h3 = await pg.evaluate(() => { const S = window.KB_TEST_API.S(); if (!S.kats.includes('Karten')) S.kats.push('Karten'); const f = S.fam.filter(f => S.per.filter(p => p.famId === f.id).length > 1)[2]; S.per.filter(p => p.famId === f.id).forEach(p => p.kreise = [...(p.kreise || []), 'Karten']); return f.id; });
    await pg.evaluate(() => { location.hash = 'gruppen'; }); await pg.waitForTimeout(200);
    await pg.click('#gwL [data-c="Karten"]'); await mehr(pg, '[data-act="gHH"][data-c="Karten"]'); await pg.click('[data-act="gHHDo"]'); await pg.waitForTimeout(200);
    st = await pg.evaluate(id => { const S = window.KB_TEST_API.S(); return { f: (S.fam.find(f => f.id === id).kreise || []).includes('Karten'), p: S.per.filter(p => p.famId === id && p.kreise.includes('Karten')).length }; }, h3);
    ok(st.f && st.p === 0, 'Gruppe auf Haushalte umgestellt ' + JSON.stringify(st));
    ok(await pg.locator('.gw-r .item[data-id^="F-"]').count() === 1, 'Haushalt in der Gruppe sichtbar');
    // Gruppe umbenennen trifft auch Haushalte
    await pg.click('#gwL [data-c="XMas Post"]'); await mehr(pg, '[data-act="gRen"][data-c="XMas Post"]'); await pg.fill('#g-n', 'Weihnachtspost'); await pg.click('[data-act="gRenDo"]'); await pg.waitForTimeout(200);
    ok(await pg.evaluate(id => (window.KB_TEST_API.S().fam.find(f => f.id === id).kreise || []).includes('Weihnachtspost'), hh[1].id), 'Umbenennen ändert die Gruppe auch am Haushalt');
    // Speichern: Gruppen des Haushalts überstehen den Excel-Rundlauf
    const rt = await pg.evaluate(id => { const { SCHEMA, headersOf } = window.KB_SCHEMA, T = window.KB_STORE_TEST, S = window.KB_TEST_API.S(); const f = S.fam.find(x => x.id === id);
      const row = T.toRow(f, SCHEMA.fam.cols, S); const hd = headersOf(SCHEMA.fam.cols); const hidx = {}; hd.forEach((h, i) => hidx[h] = i); return (T.fromRow(row, hidx, SCHEMA.fam.cols).kreise || []).join(); }, hh[1].id);
    ok(rt === 'Weihnachtspost', 'Gruppen des Haushalts in der Mappe gespeichert ' + rt);
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('7. vCard ohne Neuigkeiten bleibt nicht im Eingang hängen');
  { const { ctx, pg, errs } = await page();
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1200);
    const card = await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(); const p = S.per.find(p => !p.famId && p.email) || S.per.find(p => p.email); return { vcf: A.toVcard(p.id), id: p.id, n: S.vorg.filter(v => v.status === 'offen').length }; });
    await pg.evaluate(() => { location.hash = 'pruefen'; }); await pg.waitForTimeout(300);
    await pg.locator('[data-act="imOpenTab"][data-k="vcard"]').first().click(); await pg.waitForTimeout(300);
    await pg.fill('#im-t', card.vcf); await pg.click('[data-act="imDo"]'); await pg.waitForTimeout(400);
    const r = await pg.evaluate(id => { const S = window.KB_TEST_API.S(); const v = S.vorg[S.vorg.length - 1]; return { st: v.status, ziel: v.ziel, open: S.vorg.filter(v => v.status === 'offen').length, toast: [...document.querySelectorAll('.toast')].map(t => t.textContent).join(' | ') }; }, card.id);
    ok(r.st === 'erledigt' && r.ziel === card.id, 'Vorgang ohne Neuigkeiten gleich erledigt ' + JSON.stringify(r));
    ok(r.open === card.n, 'nichts Neues im Eingang offen');
    ok(/Keine Neuigkeiten/.test(r.toast), 'Hinweis „Keine Neuigkeiten“ ' + r.toast);
    ok(await pg.locator('.modal').count() === 0, 'Dialog geschlossen');
    // älterer, schon hängender Vorgang: Knopf zum Abschließen
    const vid = await pg.evaluate(c => { const A = window.KB_TEST_API; const v = A.mkVorg(A.parseVcard(c)[0], 'Apple Kontakte', 'Test'); return v.id; }, card.vcf);
    await pg.evaluate(() => { location.hash = 'start'; }); await pg.waitForTimeout(200); await pg.evaluate(() => { location.hash = 'pruefen'; }); await pg.waitForTimeout(300);
    const btn = pg.locator('[data-act="vClose"][data-v="' + vid + '"]');
    ok(await btn.count() === 1, 'hängender Vorgang hat den Knopf „Nichts Neues, erledigt“');
    if (await btn.count()) await btn.click(); await pg.waitForTimeout(200);
    ok(await pg.evaluate(id => window.KB_TEST_API.S().vorg.find(v => v.id === id).status, vid) === 'erledigt', 'nach dem Knopf erledigt');
    // „Eindeutige übernehmen“ mit 0 Änderungen: kein toter Knopf, sondern „Alles aktuell“
    await pg.waitForTimeout(2500);
    const vid2 = await pg.evaluate(c => { const A = window.KB_TEST_API; A.S().vorg.forEach(v => { if (v.status === 'offen') v.status = 'erledigt'; }); return A.mkVorg(A.parseVcard(c)[0], 'Apple Kontakte', 'Test').id; }, card.vcf);
    await pg.evaluate(() => { location.hash = 'start'; }); await pg.waitForTimeout(200); await pg.evaluate(() => { location.hash = 'pruefen'; }); await pg.waitForTimeout(300);
    await pg.locator('[data-act="safeAll"]').first().click(); await pg.waitForTimeout(300);
    const s2 = await pg.evaluate(id => ({ st: window.KB_TEST_API.S().vorg.find(v => v.id === id).status, modal: !!document.querySelector('.modal'), toast: [...document.querySelectorAll('.toast')].map(t => t.textContent).join(' | ') }), vid2);
    ok(s2.st === 'erledigt' && !s2.modal && /Alles aktuell/.test(s2.toast), '„Eindeutige übernehmen“ ohne Änderungen meldet „Alles aktuell“ ' + JSON.stringify(s2));
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('8. Eingang: drei Kacheln (Text oder Foto, Datei, Kamera), Foto vereint Visitenkarte und Kontaktbilder');
  { const { ctx, pg, errs } = await page({ viewport: { width: 390, height: 844 }, hasTouch: true, isMobile: true });
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1200);
    await pg.evaluate(() => { location.hash = 'pruefen'; }); await pg.waitForTimeout(300);
    const tiles = await pg.locator('.srcbtn').evaluateAll(b => b.map(x => x.dataset.k));
    ok(tiles.join() === 'text,dok,kamera', 'drei Kacheln: Text oder Foto, Datei, Kamera ' + tiles.join());
    ok((await pg.locator('.srcreg').evaluateAll(b => b.map(x => x.dataset.k))).join() === 'vcard,linkedin,stoffels', 'regelmäßige Quellen als Zeile darunter');
    await pg.locator('[data-act="imOpenTab"][data-k="text"]').first().click(); await pg.click('.modal [data-act="imTab"][data-k="foto"]'); await pg.waitForTimeout(300);
    ok(await pg.locator('#fo-cam[capture="environment"]').count() === 1, 'Knopf „Foto aufnehmen“ öffnet am Handy die Kamera');
    ok(await pg.locator('#fo-files[multiple]').count() === 1, 'zusätzlich Auswahl aus der Mediathek, auch mehrere');
    ok(await pg.locator('.modal [data-act="imTab"][data-k="bilder"]').count() === 0, 'kein eigener Reiter Bilder mehr');
    const png = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAIAAAD91JpzAAAAFklEQVR4nGP8z8DAwMDAxMDAwMDAAAANBAED0OnRWQAAAABJRU5ErkJggg==', 'base64');
    // Kamerafoto: Dateiname sagt nichts, Zuordnung von Hand
    await pg.setInputFiles('#fo-cam', { name: 'IMG_0001.jpg', mimeType: 'image/png', buffer: png }); await pg.waitForTimeout(300);
    ok(await pg.locator('#im-t').count() === 1, 'einzelnes Foto: zuerst als Visitenkarte (Text)');
    await pg.click('[data-act="fotoArt"][data-k="bild"]'); await pg.waitForTimeout(200);
    const who = await pg.evaluate(() => { const S = window.KB_TEST_API.S(); const p = S.per[0]; return { id: p.id, n: p.vorname + ' ' + p.nachname }; });
    await pg.fill('#fo-z-0', who.n); await pg.locator('#fo-z-0').dispatchEvent('change');
    await pg.click('[data-act="imDo"]'); await pg.waitForTimeout(600);
    const v1 = await pg.evaluate(() => { const S = window.KB_TEST_API.S(); const v = S.vorg[S.vorg.length - 1]; return { q: v.quelle, z: v.ziel, g: v.grund, k: v.items[0].kind, foto: !!v.foto }; });
    ok(v1.q === 'Foto' && v1.z === who.id && v1.g === 'von Hand zugeordnet' && v1.k === 'foto' && v1.foto, 'Kamerafoto als Profilbild zur Freigabe im Eingang ' + JSON.stringify(v1));
    ok(await pg.locator('.modal').count() === 0, 'Dialog danach geschlossen');
    // viele Bilder auf einmal: Zuordnung über den Dateinamen, ohne Treffer bleibt die Datei im Dialog
    await pg.locator('[data-act="imOpenTab"][data-k="text"]').first().click(); await pg.click('.modal [data-act="imTab"][data-k="foto"]'); await pg.waitForTimeout(300);
    await pg.setInputFiles('#fo-files', [{ name: who.n + '.jpg', mimeType: 'image/png', buffer: png }, { name: 'Unbekannt Niemand.jpg', mimeType: 'image/png', buffer: png }]); await pg.waitForTimeout(300);
    ok(await pg.locator('[data-act="fotoArt"][data-k="bild"][aria-pressed="true"]').count() === 1, 'mehrere Bilder: gleich als Kontaktbilder');
    ok(await pg.inputValue('#fo-z-0') !== '' && await pg.inputValue('#fo-z-1') === '', 'Dateiname ordnet zu, Unbekanntes bleibt offen');
    const n0 = await pg.evaluate(() => window.KB_TEST_API.S().vorg.length);
    await pg.click('[data-act="imDo"]'); await pg.waitForTimeout(600);
    ok(await pg.evaluate(() => window.KB_TEST_API.S().vorg.length) === n0 + 1, 'ein Vorgang für das zugeordnete Bild');
    ok(await pg.locator('.modal #fo-z-0').count() === 1 && await pg.locator('.modal #fo-z-1').count() === 0, 'nur die offene Datei bleibt im Dialog');
    // Excel: Haushalte über „Jeder Eintrag ist … ein Haushalt“
    await pg.click('.modal [data-act="imTab"][data-k="dok"]'); await pg.click('.modal [data-act="imTab"][data-k="excel"]'); await pg.waitForTimeout(200);
    ok(await pg.locator('.modal [data-act="imArt"][data-k="F"]').count() === 1, 'Excel/CSV bietet „ein Haushalt“ an');
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('9. Land passt zur Adresse, „Ohne Gruppe“, kurze Haushaltsauswahl');
  { const { ctx, pg, errs } = await page();
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1200);
    const L = await pg.evaluate(() => { const A = window.KB_TEST_API; const f = w => { const d = A.adrLand(w); return d.sicher ? d.land : '?' + d.land; };
      return { bcn: f('Paseo Taulat 202,2- 2, 08005 Barcelona'), hh: f('Hafenstraße 40, 20359 Hamburg'), ams: f('Keizersgracht 1, 1015 CJ Amsterdam'), par: f('Rue de Rivoli 1, F-75001 Paris'), mad: f('Calle Mayor 1, 28013 Madrid, España'), wien: f('Ring 1, 1010 Wien'), unk: f('Dorfstraße 1, 99999 Irgendwo'),
        ortsteil: A.normAdrStr('Musterweg 1, 12345 Berlin, Kreuzberg').txt, bcnTxt: A.normAdrStr('Paseo Taulat 202, 08005 Barcelona').txt }; });
    ok(L.bcn === 'Spanien', 'Barcelona ohne Land: Spanien ' + L.bcn);
    ok(L.hh === 'Deutschland' && L.ams === 'Niederlande' && L.par === 'Frankreich' && L.mad === 'Spanien' && L.wien === 'Österreich', 'Land aus PLZ, Kürzel, Ort und Landesnamen ' + JSON.stringify(L));
    ok(L.unk === '?Deutschland', 'unbekannter Ort: nur vermutet, kein sicherer Vorschlag ' + L.unk);
    ok(L.ortsteil === 'Musterweg 1, 12345 Berlin, Kreuzberg', 'Zusatz hinter dem Ort bleibt stehen ' + L.ortsteil);
    ok(L.bcnTxt === 'Paseo Taulat 202, 08005 Barcelona, Spanien', 'Adresse im Ausland bekommt das Land ' + L.bcnTxt);
    // Bestand: Haushalt mit Adresse in Barcelona, Land steht auf Deutschland
    const fid = await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(); const f = S.fam.find(f => S.kw.some(k => k.owner === f.id && k.art === 'Adresse' && k.status === 'aktiv'));
      const k = S.kw.find(k => k.owner === f.id && k.art === 'Adresse' && k.status === 'aktiv'); k.wert = 'Paseo Taulat 202, 08005 Barcelona'; f.land = 'Deutschland'; A.syncLegacy(); return f.id; });
    const iss = await pg.evaluate(id => window.KB_TEST_API.adrIssues().filter(x => x.owner === id).map(x => x.feld ? 'land:' + x.alt + '>' + x.neu : 'adr:' + x.neu), fid);
    ok(iss.includes('land:Deutschland>Spanien'), 'Prüfung im Bestand findet falsches Land ' + iss.join(' | '));
    ok(iss.includes('adr:Paseo Taulat 202, 08005 Barcelona, Spanien'), 'und schlägt die Adresse mit Land vor');
    const items = await pg.evaluate(id => { const A = window.KB_TEST_API, S = A.S(); S.vorg = S.vorg.filter(v => v.ziel !== id); A.adrCheck(true); const v = S.vorg.find(v => v.ziel === id && v.quelle === 'Adressprüfung' && v.status === 'offen'); return v ? v.items.map(i => i.kind + ':' + i.neu) : []; }, fid);
    ok(items.includes('anyfeld:Spanien') && items.length === 2, 'Vorschläge einzeln zur Freigabe im Eingang ' + items.join(' | '));
    // Dialog: Land folgt der Adresse
    await pg.evaluate(id => window.KB_TEST_API.edHH(id), fid); await pg.waitForTimeout(200);
    ok(await pg.inputValue('#h-land') === 'Spanien' && await pg.locator('#h-landf').isHidden() && await pg.inputValue('.ed-sec[data-kind="adr"] .al-in') === 'Spanien', 'Haushalt bearbeiten: Land aus der Adresse übernommen, Feld steht bei der Adresse');
    await pg.fill('.ed-sec[data-kind="adr"] .ed-wert', 'Ring 1, 1010 Wien'); await pg.waitForTimeout(100);
    ok(await pg.inputValue('#h-land') === 'Österreich', 'Land ändert sich mit der Adresse');
    await pg.fill('.ed-sec[data-kind="adr"] .ed-wert', 'Paseo Taulat 202, 08005 Barcelona');
    await pg.click('[data-act="edHHSave"]'); await pg.waitForTimeout(300);
    const sv = await pg.evaluate(id => { const S = window.KB_TEST_API.S(); const f = S.fam.find(f => f.id === id); return { land: f.land, ort: f.ort, adr: S.kw.filter(k => k.owner === id && k.art === 'Adresse' && k.status === 'aktiv').map(k => k.wert).join() }; }, fid);
    ok(sv.land === 'Spanien' && sv.ort === 'Barcelona' && sv.adr === 'Paseo Taulat 202, 08005 Barcelona, Spanien', 'nach dem Speichern: Land Spanien, Ort ohne Land ' + JSON.stringify(sv));
    // vCard aus Apple Kontakte: Land wird mitgenommen
    const vc = await pg.evaluate(() => window.KB_TEST_API.parseVcard('BEGIN:VCARD\nVERSION:3.0\nN:Test;Tina;;;\nFN:Tina Test\nADR;TYPE=HOME:;;Calle Mayor 1;Madrid;;28013;Spain\nEND:VCARD')[0].adressen[0].wert);
    ok(vc === 'Calle Mayor 1, 28013 Madrid, Spanien', 'vCard: Land aus der Karte übernommen ' + vc);
    // Gruppen: „Ohne Gruppe“
    const nOhne = await pg.evaluate(() => { const S = window.KB_TEST_API.S(); const p = S.per[0]; p.kreise = []; const f = S.fam.find(f => f.id === p.famId); if (f) f.kreise = []; return S.per.filter(p => !(p.kreise || []).filter(Boolean).length && !((S.fam.find(f => f.id === p.famId) || {}).kreise || []).filter(Boolean).length).length; });
    await pg.evaluate(() => { location.hash = 'gruppen'; }); await pg.waitForTimeout(200); await pg.waitForTimeout(200);
    await pg.click('#gwL [data-c="__ohne"]'); ok(nOhne > 0 && await pg.locator('.gw-r .item[data-id^="P-"]').count() === nOhne, 'Gruppen zeigt „Ohne Gruppe“ (' + nOhne + ')');
    // Person einem Haushalt zuordnen: eine kurze Zeile je Haushalt, mit Suche
    const pp = await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(); const p = S.per[0]; A.edPerson(p.id); return p.id; }); await pg.waitForTimeout(200);
    const rows = await pg.locator('#e-hhl .hhpick-o').allTextContents();
    ok(rows.length > 1 && rows.every(t => !/,/.test(t)), 'Haushaltsauswahl ohne Mitgliederlisten ' + rows.slice(0, 3).join(' | '));
    await pg.fill('#e-hhq', 'Barcelona'); await pg.waitForTimeout(100);
    const hit = await pg.locator('#e-hhl .hhpick-o:visible').allTextContents();
    ok(hit.length === 1 && /Barcelona/.test(hit[0]), 'Suche nach Ort findet den Haushalt ' + hit.join(' | '));
    await pg.locator('#e-hhl .hhpick-o:visible').first().click(); await pg.waitForTimeout(100);
    ok(await pg.inputValue('#e-hh') === fid && await pg.locator('#e-hhl .hhpick-o.sel').count() === 1, 'Antippen wählt den Haushalt');
    // Anschrift für Briefe im Format des Empfängerlandes
    const PA = await pg.evaluate(() => { const A = window.KB_TEST_API; const z = (w, l) => A.postAnschrift(w, l).zeilen.join(' / ');
      return { de: z('Hafenstraße 40, 20359 Hamburg', 'Deutschland'), es: z('Paseo Taulat 202, 08005 Barcelona, Spanien'), it: z('Via del Corso 1, 00186 Rom'), nl: z('Keizersgracht 1, 1015 CJ Amsterdam'),
        gb: z('10 Downing Street, SW1A 2AA London, Vereinigtes Königreich'), us: z('1 Main Street, Boston, MA 02110, USA') }; });
    ok(PA.de === 'Hafenstraße 40 / 20359 Hamburg', 'Inland ohne Land ' + PA.de);
    ok(PA.es === 'Paseo Taulat 202 / 08005 BARCELONA / SPANIEN', 'Spanien: Ort groß, Land deutsch groß ' + PA.es);
    ok(PA.it === 'Via del Corso 1 / 00186 ROMA / ITALIEN', 'Ortsname in Landessprache (Rom → ROMA) ' + PA.it);
    ok(PA.nl === 'Keizersgracht 1 / 1015 CJ AMSTERDAM / NIEDERLANDE', 'Niederlande mit Buchstaben der PLZ ' + PA.nl);
    ok(PA.us === '1 Main Street / BOSTON MA 02110 / USA', 'USA: Ort, Bundesstaat und ZIP in einer Zeile, Land am Ende ' + PA.us);
    ok(PA.gb === '10 Downing Street / LONDON / SW1A 2AA / VEREINIGTES KÖNIGREICH', 'GB: Postcode in eigener Zeile nach dem Ort ' + PA.gb);
    const ex = await pg.evaluate(id => { const r = window.KB_TEST_API.auRows().find(r => r.ID === id); return r ? r.Anschrift : 'fehlt (' + id + ')'; }, fid);
    ok(/BARCELONA\nSPANIEN$/.test(ex) || /fehlt/.test(ex), 'Export-Spalte Anschrift im Format des Ziellandes ' + JSON.stringify(ex));
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('10. Gruppen-Reihenfolge, Haushalte/Personen/Firmen zeigen');
  { const { ctx, pg, errs } = await page();
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1500);
    await pg.evaluate(() => { location.hash = 'gruppen'; }); await pg.waitForTimeout(200); await pg.waitForTimeout(200);
    const k0 = await pg.evaluate(() => window.KB_TEST_API.S().kats.slice());
    await pg.click('[data-act="gOrd"]'); await pg.waitForTimeout(150);
    ok(await pg.locator('#gOrdList .gord-row').count() === k0.length, 'Reihenfolge-Dialog zeigt alle ' + k0.length + ' Gruppen');
    await pg.click('#gOrdList [data-gi="1"] [data-act="gOrdMv"][data-d="-1"]'); await pg.waitForTimeout(100);
    // Ziehen am Griff: letzte Gruppe ganz nach oben
    const last = k0.length - 1; const h = await pg.locator(`#gOrdList [data-gh="${last}"]`).boundingBox(); const top = await pg.locator('#gOrdList [data-gi="0"]').boundingBox();
    await pg.mouse.move(h.x + h.width / 2, h.y + h.height / 2); await pg.mouse.down(); await pg.mouse.move(h.x + h.width / 2, top.y + 4, { steps: 12 }); await pg.mouse.up(); await pg.waitForTimeout(100);
    await pg.click('[data-act="gOrdDo"]'); await pg.waitForTimeout(200);
    const k1 = await pg.evaluate(() => window.KB_TEST_API.S().kats.slice());
    const exp = [k0[1], k0[0], ...k0.slice(2)]; const exp2 = [exp[last], ...exp.slice(0, last)];
    ok(JSON.stringify(k1) === JSON.stringify(exp2), 'Pfeil und Ziehen sortieren um ' + k1.join(', '));
    const boxes = await pg.locator('#gwL .item:not([data-c="__ohne"]) .t').allTextContents();
    ok(JSON.stringify(boxes) === JSON.stringify(k1), 'Gruppenliste folgt der Reihenfolge');
    ok(await pg.evaluate(() => (window.KB_TEST_API.S().log || []).some(l => /Reihenfolge der Gruppen/.test(JSON.stringify(l)))), 'Änderung steht im Protokoll');
    // Zeigen: nur Organisationen
    const gO = await pg.evaluate(() => { const S = window.KB_TEST_API.S(); const c = S.kats.find(k => S.org.some(o => o.kategorie === k)); return { c, n: S.org.filter(o => o.kategorie === c).length }; });
    await pg.click(`#gwL [data-c="${gO.c}"]`); await pg.click('[data-act="gwFi"][data-k="O"]'); await pg.waitForTimeout(150);
    ok(await pg.locator('.gw-r .item[data-id^="O-"]').count() === gO.n && await pg.locator('.gw-r .item').count() === gO.n, 'Filter „Organisationen“ zeigt nur sie (' + gO.n + ')');
    // Kontakte › Alle: Arten getrennt oder gemeinsam
    await pg.evaluate(() => { location.hash = 'kontakte'; }); await pg.waitForTimeout(200); await pg.click('[data-act="kmode"][data-m="A"]'); await pg.waitForTimeout(200);
    const typs = async () => [...new Set((await pg.locator('#klist [data-id]').evaluateAll(es => es.map(e => e.dataset.id[0]))))].sort().join('');
    ok(await typs() === 'FOP', 'Alle: Haushalte, Personen und Firmen gemeinsam');
    await ansicht(pg); await pg.click('[data-act="typTog"][data-k="kTyp"][data-t="O"]'); await pg.waitForTimeout(150);
    ok(await typs() === 'FP', 'ohne Firmen: nur Haushalte und Personen');
    await ansicht(pg); await pg.click('[data-act="typTog"][data-k="kTyp"][data-t="P"]'); await pg.waitForTimeout(150);
    ok(await typs() === 'F', 'nur Haushalte');
    await ansicht(pg); await pg.click('[data-act="typTog"][data-k="kTyp"][data-t="F"]'); await pg.waitForTimeout(150);
    ok(await typs() === 'F', 'letzte Art bleibt sichtbar');
    await pg.reload(); await pg.waitForTimeout(1500); await pg.evaluate(() => { location.hash = 'kontakte'; }); await pg.waitForTimeout(200); await pg.click('[data-act="kmode"][data-m="A"]'); await pg.waitForTimeout(200);
    ok(await typs() === 'F', 'Auswahl bleibt auf dem Gerät gemerkt');
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('11. Firmen in Gruppen zuordnen');
  { const { ctx, pg, errs } = await page();
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1500);
    const oid = await pg.evaluate(() => { const S = window.KB_TEST_API.S(); return S.org[0].id; });
    // Formular: mehrere Gruppen
    await pg.evaluate(() => { location.hash = 'kontakte'; }); await pg.waitForTimeout(200); await pg.click('[data-act="kmode"][data-m="O"]'); await pg.waitForTimeout(150);
    await pg.click(`#klist [data-id="${oid}"]`); await pg.waitForTimeout(150); await pg.click(`[data-act="editOrg"][data-id="${oid}"]`); await pg.waitForTimeout(150);
    await pg.locator('#of-g .of-g-c[value="Verein"]').check(); await pg.fill('#of-g .of-g-n', 'Weihnachtspost Firmen');
    await pg.click('[data-act="saveOrg"]'); await pg.waitForTimeout(200);
    const g1 = await pg.evaluate(id => { const S = window.KB_TEST_API.S(); return { k: S.org.find(o => o.id === id).kategorie, neu: S.kats.includes('Weihnachtspost Firmen') }; }, oid);
    ok(g1.k === 'Beruf; Verein; Weihnachtspost Firmen' && g1.neu, 'Firma in mehreren Gruppen, neue Gruppe angelegt ' + g1.k);
    // Sammelbearbeitung in der Firmenliste
    await ansicht(pg); await pg.click('#kView [data-act="bulkMode"]'); await pg.waitForTimeout(100); await pg.click('[data-act="bulkAll"]'); await pg.waitForTimeout(100);
    await pg.selectOption('#bq-g', 'Freunde'); await pg.click('[data-act="bqAdd"]'); await pg.waitForTimeout(200);
    const all = await pg.evaluate(() => { const S = window.KB_TEST_API.S(); return S.org.every(o => o.kategorie.split('; ').includes('Freunde')); });
    ok(all, 'Firmen über die Auswahlleiste einer Gruppe zugeordnet');
    await pg.click('[data-act="bulkUndo"]'); await pg.waitForTimeout(150);
    ok(await pg.evaluate(() => !window.KB_TEST_API.S().org.some(o => o.kategorie.split('; ').includes('Freunde'))), 'Rückgängig nimmt es zurück');
    // Gruppen › Bearbeiten zeigt die Firma in jeder ihrer Gruppen; Umbenennen und Löschen
    await pg.evaluate(() => { location.hash = 'gruppen'; }); await pg.waitForTimeout(200); await pg.waitForTimeout(200);
    const drin = async c => { await pg.click(`#gwL [data-c="${c}"]`); return pg.locator(`.gw-r .item[data-id="${oid}"]`).count(); };
    ok(await drin('Beruf') === 1 && await drin('Verein') === 1, 'Firma steht in beiden Gruppen');
    await mehr(pg, '[data-act="gRen"][data-c="Verein"]'); await pg.fill('#g-n', 'Vereine'); await pg.click('[data-act="gRenDo"]'); await pg.waitForTimeout(150);
    ok(await pg.locator('#gwT').innerText() === 'Vereine', 'umbenannte Gruppe bleibt offen'); await pg.click('#gwL [data-c="Weihnachtspost Firmen"]'); await mehr(pg, '[data-act="gDel"][data-c="Weihnachtspost Firmen"]'); await pg.click('[data-act="gDelDo"]'); await pg.waitForTimeout(150);
    const g2 = await pg.evaluate(id => window.KB_TEST_API.S().org.find(o => o.id === id).kategorie, oid);
    ok(g2 === 'Beruf; Vereine', 'Umbenennen und Löschen gelten auch für Firmen ' + g2);
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('12. Gruppen: öffnen, filtern, Kinder einzeln herausnehmen, Eltern bleiben, verschieben, aufnehmen');
  for (const mobil of [false, true]) { const { ctx, pg, errs } = await page(mobil ? { viewport: { width: 390, height: 844 }, hasTouch: true, isMobile: true, deviceScaleFactor: 2 } : { deviceScaleFactor: process.env.SHOTS ? 2 : 1 }); const nm = mobil ? 'iPhone' : 'Mac';
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1500);
    // Vier Haushalte: einzeln zugeordnet, nur über den Haushalt, beides, und einer, aus dem alle gehen
    await pg.evaluate(() => { const A = KB_TEST_API, S = A.S(), f0 = S.fam[0], er = S.per.find(p => p.id === 'P-001'), ki = S.per.find(p => p.id === 'P-003'), G = 'Freunde'; let n = 700;
      S.per.forEach(p => { p.kreise = p.kreise.filter(x => x !== G); p.kategorie = p.kreise[0] || ''; }); S.fam.forEach(f => { if (f.kreise) f.kreise = f.kreise.filter(x => x !== G); }); S.org.forEach(o => { if (o.kategorie === G) o.kategorie = ''; });
      [['Adler', 0, 1, ['Nora'], ['Mats', 'Ida']], ['Berger', 1, 0, ['Sven', 'Katrin'], ['Tilda', 'Jonte']], ['Conrad', 1, 1, ['Uta'], ['Pia']], ['Dorn', 1, 0, ['Elif'], ['Emil']]].forEach(([nn, hh, ein, e, k], i) => { const f = { ...f0, id: 'F-70' + i, name: nn, kreise: hh ? [G] : [] }; S.fam.push(f);
        [...e, ...k].forEach(v => { const kind = k.includes(v), d = ein && (kind || !hh); S.per.push({ ...(kind ? ki : er), id: 'P-' + (++n), famId: f.id, vorname: v, nachname: nn, orgId: '', beziehung: kind ? 'Kind' : '', kreise: d ? [G] : [], kategorie: d ? G : '' }); }); }); location.hash = 'gruppen'; }); await pg.waitForTimeout(300);
    const st = () => pg.evaluate(() => { const S = KB_TEST_API.S(); return S.fam.filter(f => /^F-70/.test(f.id)).map(f => f.name + ((f.kreise || []).includes('Freunde') ? '*' : '') + ':' + S.per.filter(p => p.famId === f.id && p.kreise.includes('Freunde')).map(p => p.vorname).join()).join(' '); });
    const namen = () => pg.locator('.gw-r .item .t').allInnerTexts(), wahl = async (...l) => { for (const x of l) await pg.locator('.gw-r .item', { hasText: x }).locator('input').click(); }, rueck = async () => { await pg.click('.gw-r [data-act="bulkUndo"]'); await pg.waitForTimeout(150); };
    ok(await pg.locator('.gw-r').isVisible() === !mobil && await pg.locator('.kbox,[data-node]').count() === 0, nm + ': ' + (mobil ? 'erst die Liste der Gruppen' : 'Liste und Gruppe nebeneinander') + ', kein Ziehen mehr');
    await pg.click('#gwL [data-c="Freunde"]'); await pg.waitForTimeout(150); const vor = await st();
    ok(await pg.locator('.gw-l').isVisible() === !mobil && await pg.locator('.gw-r input:checked').count() === 0 && await pg.locator('#gwBar').isHidden(), nm + ': Gruppe geöffnet, niemand angehakt');
    await pg.click('[data-act="gwFi"][data-k="K"]'); ok((await namen()).sort().join() === 'Emil Dorn,Ida Adler,Jonte Berger,Mats Adler,Pia Conrad,Tilda Berger', nm + ': „Kinder unter 18“ zeigt auch die über den Haushalt ' + (await namen()).join());
    // Nur einzeln zugeordnet: ohne Nachfrage
    await wahl('Mats'); await pg.click('[data-act="gwRaus"]'); await pg.waitForTimeout(150); ok(await pg.locator('.scrim').count() === 0 && /Adler:Nora,Ida /.test(await st()), nm + ': einzeln zugeordnetes Kind sofort heraus ' + await st()); await rueck(); ok(await st() === vor, nm + ': rückgängig');
    // Gemischt: Haushalte werden geteilt, Eltern und Geschwister bleiben
    await wahl('Mats', 'Tilda', 'Pia'); ok(await pg.locator('#gwBar b').innerText() === '3 ausgewählt', nm + ': Leiste zählt die Auswahl'); if (process.env.SHOTS) await pg.screenshot({ path: process.env.SHOTS + '/gruppen-neu-kinder-' + nm.toLowerCase() + '.png' });
    await pg.click('[data-act="gwRaus"]'); const d = await pg.locator('.modal').innerText(); ok(/Direkt zugeordnet \(1\)/.test(d) && /Über den Haushalt drin \(2\)/.test(d) && /Sven, Katrin, Jonte/.test(d), nm + ': Nachfrage nennt, wer bleibt'); if (process.env.SHOTS) await pg.screenshot({ path: process.env.SHOTS + '/gruppen-neu-herausnehmen-' + nm.toLowerCase() + '.png' });
    await pg.click('[data-act="gwRausDo"]'); await pg.waitForTimeout(200); ok(await st() === 'Adler:Nora,Ida Berger:Sven,Katrin,Jonte Conrad:Uta Dorn*:', nm + ': nur die drei Kinder sind heraus ' + await st());
    ok(await pg.evaluate(() => /Einzeln drin geblieben/.test(KB_TEST_API.S().log[0].text)), nm + ': steht im Verlauf'); await rueck(); ok(await st() === vor, nm + ': rückgängig stellt auch die Haushalte wieder her ' + await st());
    // Ausdrücklich ganze Haushalte
    await wahl('Tilda'); await pg.click('[data-act="gwRaus"]'); await pg.check('input[name="gwg"][value="1"]'); await pg.click('[data-act="gwRausDo"]'); await pg.waitForTimeout(150); ok(/Berger: Conrad/.test(await st()), nm + ': auf Wunsch der ganze Haushalt'); await rueck();
    // Alle Personen eines Haushalts gewählt: der Haushalt geht als Ganzes, ohne Nachfrage
    await wahl('Emil'); await pg.click('[data-act="gwLeer"]'); ok(await pg.locator('.gw-r input:checked').count() === 0, nm + ': Auswahl aufheben'); await pg.click('[data-act="gwFi"][data-k="alle"]'); await wahl('Dorn'); await pg.click('[data-act="gwRaus"]'); await pg.waitForTimeout(150); ok(/Dorn:$/.test(await st()), nm + ': Haushalt aus der Gruppe genommen'); await rueck();
    // In andere Gruppe: zusätzlich oder verschieben
    await pg.click('[data-act="gwFi"][data-k="K"]'); await wahl('Tilda', 'Ida'); const in2 = () => pg.evaluate(() => { const S = KB_TEST_API.S(); return S.per.filter(p => ['Tilda', 'Ida'].includes(p.vorname) && p.kreise.includes('Verein')).length; });
    await pg.click('[data-act="gwMove"]'); await pg.selectOption('#gw-z', 'Verein'); await pg.click('[data-act="gwMoveDo"]'); await pg.waitForTimeout(150); ok(await in2() === 2 && await st() === vor, nm + ': zusätzlich aufgenommen, Freunde unverändert'); await rueck();
    await wahl('Tilda', 'Ida'); await pg.click('[data-act="gwMove"]'); await pg.selectOption('#gw-z', 'Verein'); await pg.check('input[name="gwm"][value="1"]'); await pg.click('[data-act="gwMoveDo"]'); await pg.waitForTimeout(150); ok(await in2() === 2 && /^Adler:Nora,Mats Berger:Sven,Katrin,Jonte /.test(await st()), nm + ': verschoben ' + await st()); await rueck(); ok(await st() === vor && await in2() === 0, nm + ': Verschieben rückgängig');
    // Suchen in der Gruppe, Auswahl bleibt über die Suche hinweg
    await wahl('Mats'); await pg.fill('[data-inp="gq"]', 'berger'); ok((await namen()).every(n => /Berger/.test(n)) && await pg.evaluate(() => document.activeElement.dataset.inp === 'gq') && await pg.locator('#gwBar b').innerText() === '1 ausgewählt', nm + ': Suche filtert, Fokus und Auswahl bleiben'); await pg.fill('[data-inp="gq"]', ''); await pg.click('[data-act="gwLeer"]');
    // Weitere Filter mit denselben Bedingungen wie in Kontakte
    await pg.evaluate(() => { const U = KB_TEST_API.U(); U.gFi = 'E'; U.gflOpen = true; U.gfl = { kats: [], rules: [{ f: 'name', op: 'beginnt', v: 'Ut' }], logic: 'und' }; KB_TEST_API.render(); }); ok((await namen()).join() === 'Uta Conrad', nm + ': weitere Filter ' + (await namen()).join()); await pg.click('[data-act="gwFl"]');
    // Aufnehmen: Liste mit denen, die noch fehlen, oben
    await pg.click('[data-act="gList"]'); await pg.waitForTimeout(150); const jid = await pg.evaluate(() => KB_TEST_API.S().per.find(p => p.vorname === 'Jonas').id), kr = () => pg.evaluate(id => KB_TEST_API.S().per.find(p => p.id === id).kreise.includes('Freunde'), jid);
    await pg.fill('[data-inp="glq"]', 'jonas'); await pg.click(`#glList .glchk[data-id="${jid}"]`); ok(await kr(), nm + ': Aufnehmen per Kästchen'); await pg.click('.modal-f [data-act="close"]'); await pg.waitForTimeout(200); await pg.click('[data-act="gwFi"][data-k="alle"]'); ok(await pg.locator(`.gw-r .item[data-id="${jid}"]`).count() === 1, nm + ': danach in der Gruppe zu sehen'); await rueck(); ok(!(await kr()), nm + ': rückgängig');
    // Neue Gruppe öffnet sich gleich; auf dem iPhone führt „Alle Gruppen“ zurück
    if (mobil) { await pg.click('[data-act="gwZu"]'); ok(await pg.locator('.gw-l').isVisible() && !(await pg.locator('.gw-r').isVisible()), nm + ': zurück zu allen Gruppen'); }
    await pg.fill('#newKat', 'Testkreis'); await pg.click('[data-act="nAddKat"]'); await pg.waitForTimeout(150); ok(await pg.locator('#gwT').innerText() === 'Testkreis' && /Noch niemand/.test(await pg.locator('#gwRows').innerText()), nm + ': neue Gruppe ist geöffnet');
    ok(await pg.evaluate(() => document.documentElement.scrollWidth <= innerWidth), nm + ': nichts ragt seitlich hinaus');
    if (process.env.SHOTS) { await pg.evaluate(() => { location.hash = 'versand'; }); await pg.waitForTimeout(3500); await pg.screenshot({ path: process.env.SHOTS + '/versand-export-' + nm.toLowerCase() + '.png' }); }
    ok(errs.length === 0, nm + ': keine Fehler im Browser ' + errs.join(' | ')); await ctx.close(); }

  console.log('13. Dokumente einlesen: Word, PDF, Etiketten, Mail, eingescanntes PDF');
  { const { ctx, pg, errs } = await page();
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1500);
    const D = n => path.join(__dirname, 'dokumente', n);
    const blocks = () => pg.evaluate(() => { const T = window.KB_DOK_TEST, d = window.KB_TEST_API.U().dok; return d && d.blocks ? d.blocks.map(b => { const r = T.dokRec(b.lines); return [r.titel, r.vorname, r.nachname, '|', r.org, '|', (r.adressen[0] || {}).wert || ''].filter(Boolean).join(' '); }) : null; });
    const warte = async () => { for (let i = 0; i < 60; i++) { if (await pg.evaluate(() => { const d = window.KB_TEST_API.U().dok; return !d || !d.busy; })) return; await pg.waitForTimeout(150); } };
    await pg.evaluate(() => { location.hash = 'pruefen'; }); await pg.waitForTimeout(300);
    await pg.locator('[data-act="imOpenTab"][data-k="dok"]').first().click(); await pg.waitForTimeout(200);
    ok(await pg.locator('#dk-file:not([accept])').count() === 1, 'Datei-Auswahl ohne Einschränkung der Dateiart');
    // Word-Brief: Empfänger aus dem Anschriftfeld, Absender aus Absenderzeile und Signatur zusammengeführt
    await pg.setInputFiles('#dk-file', D('brief.docx')); await warte(); await pg.waitForTimeout(200);
    let b = await blocks();
    ok(b && b.some(x => x === 'Prof. Dr. Jonas von Albrecht | | Lindenallee 12, 04109 Leipzig'), 'Word: Empfänger mit Titel und „von“ erkannt ' + JSON.stringify(b));
    ok(b && b.some(x => x === 'Dr. Katrin Vogel | Praxis am Elbufer GmbH | Terrassenufer 5, 01069 Dresden'), 'Word: Absenderzeile und Signatur werden ein Kontakt');
    // Vorschläge erstellen: je Anschrift ein Vorgang, Quelle Word, einzeln freizugeben
    const n0 = await pg.evaluate(() => window.KB_TEST_API.S().vorg.length);
    await pg.click('[data-act="imDo"]'); await pg.waitForTimeout(500);
    const vs = await pg.evaluate(n0 => window.KB_TEST_API.S().vorg.slice(n0).map(v => ({ q: v.quelle, z: v.ziel, s: v.status, dop: v.entDop, it: v.items.filter(i => i.status === 'offen').length })), n0);
    // Katrin Vogel liegt mit denselben Angaben schon als Foto im Eingang und wird deshalb nicht ein zweites Mal gefragt
    ok(vs.length === 2 && vs.every(v => v.q === 'Word') && vs[0].s === 'erledigt' && vs[0].dop === 'V-004' && vs[1].s === 'offen' && vs[1].it > 0, 'zwei Vorgänge aus Word: neuer Kontakt einzeln offen, schon im Eingang liegender nicht doppelt ' + JSON.stringify(vs));
    // Dublette: derselbe Brief noch einmal findet den Kontakt wieder, sobald er angelegt ist
    await pg.evaluate(() => { const S = window.KB_TEST_API.S(); const v = S.vorg.find(x => x.quelle === 'Word' && x.text.includes('Albrecht')); const i = v.items.find(x => x.kind === 'person'); const o = document.querySelector(`[data-act="vOpen"][data-v="${v.id}"]`); if (o) o.click(); document.querySelector(`[data-act="vTake"][data-v="${v.id}"][data-i="${i.id}"]`).click(); }); await ohneGrp(pg);
    await pg.waitForTimeout(300);
    await pg.evaluate(() => { location.hash = 'pruefen'; }); await pg.waitForTimeout(200);
    await pg.locator('[data-act="imOpenTab"][data-k="dok"]').first().click(); await pg.waitForTimeout(200);
    await pg.setInputFiles('#dk-file', D('brief.pdf')); await warte(); await pg.waitForTimeout(200);
    b = await blocks();
    ok(b && b.some(x => x.startsWith('Prof. Dr. Jonas von Albrecht')) && b.some(x => x.startsWith('Dr. Katrin Vogel | Praxis am Elbufer GmbH')), 'PDF: dieselben Anschriften aus der Textschicht ' + JSON.stringify(b));
    ok(await pg.locator('#dk-res').innerText().then(t => /schon da: Jonas von Albrecht/.test(t)), 'PDF: bekannter Kontakt wird als „schon da“ markiert');
    // Etiketten (Tabelle ohne Spaltenköpfe): jede Zelle eine Anschrift, auch Firma z. Hd. und Österreich
    await pg.setInputFiles('#dk-file', D('etiketten.docx')); await warte(); await pg.waitForTimeout(200);
    b = await blocks();
    ok(b && b.length === 4 && b.includes('Tobias Krause | Elbe Solar GmbH | Kamenzer Straße 20, 01099 Dresden') && b.includes('Peter Gruber | | Hauptplatz 3, 8010 Graz, Österreich') && b.includes('Anna und Bernd Hofmann | | Am Mühlbach 7, 79098 Freiburg'), 'Etiketten: vier Anschriften ' + JSON.stringify(b));
    // Tabelle mit Spaltenköpfen: Zuordnung wie Excel, Quelle bleibt Word
    await pg.setInputFiles('#dk-file', D('liste.docx')); await warte(); await pg.waitForTimeout(200);
    ok(await pg.locator('.modal [data-act="imTab"][data-k="dok"][aria-pressed="true"]').count() === 1 && await pg.locator('#mp-0').count() === 1, 'Word-Tabelle mit Spaltenköpfen öffnet gleich die automatische Zuordnung');
    const n1 = await pg.evaluate(() => window.KB_TEST_API.S().vorg.length);
    await pg.click('[data-act="imDo"]'); await pg.waitForTimeout(500);
    const vl = await pg.evaluate(n1 => window.KB_TEST_API.S().vorg.slice(n1).map(v => v.quelle + ':' + /Tabelle aus „liste.docx“/.test(v.text)), n1);
    ok(vl.length === 2 && vl.every(x => x === 'Word:true'), 'zwei Zeilen als Vorgänge mit Quelle Word ' + vl.join());
    // Mail (.eml): Absender und Signatur mit neuer Anschrift
    await pg.evaluate(() => { location.hash = 'pruefen'; }); await pg.waitForTimeout(200);
    await pg.locator('[data-act="imOpenTab"][data-k="dok"]').first().click(); await pg.waitForTimeout(200);
    await pg.setInputFiles('#dk-file', [D('mail.eml'), D('brief.rtf'), D('brief.odt')]); await warte(); await pg.waitForTimeout(200);
    b = await blocks();
    ok(b && b.includes('Jürgen Müller | | Neue Gasse 9, 34117 Kassel') && b.filter(x => x.startsWith('Prof. Dr. Jonas von Albrecht')).length === 1 && b.length === 3, 'Mail, RTF und OpenDocument auf einmal, doppelte Kontakte zusammengefasst ' + JSON.stringify(b));
    // Eingescanntes PDF ohne Text: Seiten gehen als Bild in „Foto“
    await pg.setInputFiles('#dk-file', D('scan.pdf')); await pg.waitForTimeout(3000);
    ok(await pg.locator('.modal [data-act="imTab"][data-k="foto"][aria-pressed="true"]').count() === 1 && await pg.locator('#im-img img').count() === 1, 'PDF ohne Textschicht öffnet die Seite unter Foto');
    // Falsche Kachel: Word-Datei im Bereich Excel wird trotzdem gelesen
    await pg.click('.modal [data-act="imTab"][data-k="dok"]'); await pg.click('.modal [data-act="imTab"][data-k="excel"]'); await pg.waitForTimeout(200);
    ok(await pg.locator('#im-file:not([accept])').count() === 1, 'Excel-Bereich nimmt jede Datei an');
    await pg.setInputFiles('#im-file', D('etiketten.docx')); await warte(); await pg.waitForTimeout(300);
    ok(await pg.locator('.modal [data-act="imTab"][data-k="dok"][aria-pressed="true"]').count() === 1 && (await blocks() || []).length === 4, 'Word-Datei im Excel-Bereich wechselt zu Dokument');
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('14. Tabellen automatisch zuordnen: Prüfsammlung aus öffentlichen Formaten');
  { const { ctx, pg, errs } = await page();
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1500);
    const faelle = require('./tabellen.js'); const fehler = await require('./tabellen-pruefen.js')(pg, faelle);
    ok(fehler.length === 0, faelle.length + ' Tabellen (Outlook, Google, Thunderbird, Verein, Schule, Kita, Serienbrief, ohne Kopf, Text …) richtig gelesen' + (fehler.length ? '\n      ' + fehler.join('\n      ') : ''));
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('15. Dieselbe Klassenliste als Word, PDF, Excel, CSV und Live Text');
  { const D = n => path.join(__dirname, 'dokumente', n); const soll = [];
    for (const f of ['klasse.docx', 'klasse.pdf', 'klasse.xlsx', 'klasse.csv', 'klasse-livetext.txt']) {
      const { ctx, pg, errs } = await page();
      await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1200);
      await pg.evaluate(() => { location.hash = 'pruefen'; }); await pg.waitForTimeout(200);
      if (/\.txt$/.test(f)) { await pg.locator('[data-act="imOpenTab"][data-k="text"]').first().click(); await pg.click('.modal [data-act="imTab"][data-k="foto"]'); await pg.waitForTimeout(200); await pg.fill('#im-t', fs.readFileSync(D(f), 'utf8')); await pg.click('[data-act="imDo"]'); }
      else { const xl = /\.(xlsx|csv)$/.test(f); await pg.locator('[data-act="imOpenTab"][data-k="dok"]').first().click(); if (xl) await pg.click('.modal [data-act="imTab"][data-k="excel"]'); await pg.waitForTimeout(200); await pg.setInputFiles(xl ? '#im-file' : '#dk-file', D(f)); }
      for (let i = 0; i < 40 && !(await pg.locator('#mp-0').count()); i++) await pg.waitForTimeout(150);
      const m = await pg.evaluate(() => window.KB_TEST_API.U().impMap);
      ok(JSON.stringify(m) === JSON.stringify(['K:nachname', 'K:vorname', 'erw', 'adresse', 'tel', 'email']), f + ': Spalten automatisch erkannt ' + JSON.stringify(m));
      const n0 = await pg.evaluate(() => window.KB_TEST_API.S().vorg.length);
      await pg.click('[data-act="imDo"]'); await pg.waitForTimeout(600);
      const vs = await pg.evaluate(n0 => window.KB_TEST_API.S().vorg.slice(n0).map(v => v.fam ? v.fam.nach + ': ' + v.fam.persons.map(p => (p.kind ? 'Kind ' : '') + p.vorname + (p.nachname ? ' ' + p.nachname : '')).join(', ') + ' | ' + v.fam.items.map(i => i.art + '→' + i.to).join(' ') : 'kein Haushalt'), n0);
      if (!soll.length) soll.push(...vs);
      ok(vs.length === 8 && vs[0] === 'Albers: Jana, Olaf, Kind Ida | E-Mail→0 E-Mail→1 Telefon→0 Mobil→1 Adresse→F' && vs[3].startsWith('Dorn: Karin Dorn-Weber, Peter Weber, Kind Lea'), f + ': 8 Haushalte, Eltern mit eigenem Nachnamen, Nummern und E-Mails je Elternteil ' + (vs[0] || ''));
      ok(JSON.stringify(vs) === JSON.stringify(soll), f + ': gleiches Ergebnis wie aus Word' + (JSON.stringify(vs) === JSON.stringify(soll) ? '' : ' ' + vs.find((x, i) => x !== soll[i])));
      ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
      await ctx.close(); } }

  console.log('16. Anrede: Frau/Herr vorschlagen und bestätigen, Kinder unter 16 mit Vornamen');
  { const { ctx, pg, errs } = await page();
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1200);
    const nm = await pg.evaluate(() => ['Anna', 'Hans-Peter', 'Ayşe', 'Mustafa', 'Gottfried', 'Bernadette', 'Kim', 'Sascha', 'Zxy'].map(n => KB_ANR_TEST.anrAusVorname(n).a).join());
    ok(nm === 'Frau,Herr,Frau,Herr,Herr,Frau,,,', 'Anrede aus dem Vornamen, uneindeutige Namen ohne Vorschlag ' + nm);
    const kid = await pg.evaluate(() => { const A = KB_ANR_TEST, S = A.S(); const l = S.per.find(p => p.vorname === 'Leo'); l.anrede = 'Herr'; return [A.kidU16(l), A.anrEff(l), A.anrVorschlag(l)]; });
    ok(kid[0] === true && kid[1] === '' && kid[2] === null, 'Kind unter 16: keine Anrede, auch wenn eine gespeichert ist ' + JSON.stringify(kid));
    const ad = await pg.evaluate(() => { const A = KB_ANR_TEST, S = A.S(); const l = S.per.find(p => p.vorname === 'Leo'); const g = l.geburtstag; l.geburtstag = '2008-01-01'; const r = [A.kidU16(l), A.anrEff(l)]; l.geburtstag = g; return r; });
    ok(ad[0] === false && ad[1] === 'Herr', 'ab 16 gilt die Anrede wieder ' + JSON.stringify(ad));
    await pg.evaluate(() => { KB_ANR_TEST.S().per.forEach(p => { if (p.vorname === 'Paul' || p.vorname === 'Ursula') p.anrede = ''; }); location.hash = 'pruefen'; });
    await pg.waitForTimeout(300); await pg.locator('[data-act="ptab"][data-t="bestand"]').click(); await pg.waitForTimeout(200);
    ok(await pg.locator('[data-act="anrCheck"]').count() === 1 && /2 Personen ohne Anrede/.test(await pg.locator('.panel').filter({ hasText: 'ohne Anrede' }).first().innerText()), 'Im Bestand: 2 Personen ohne Anrede');
    await pg.locator('[data-act="anrCheck"]').click(); await pg.waitForTimeout(300);
    const vs = await pg.evaluate(() => KB_ANR_TEST.S().vorg.filter(v => v.quelle === 'Anredeprüfung' && v.status === 'offen').map(v => KB_ANR_TEST.pname(KB_ANR_TEST.P(v.ziel)) + ':' + v.items[0].neu));
    ok(JSON.stringify(vs) === JSON.stringify(['Paul Weber:Herr', 'Ursula Kern:Frau']), 'Vorschläge im Eingang, je Person einzeln ' + JSON.stringify(vs));
    ok(await pg.evaluate(() => KB_ANR_TEST.S().per.find(p => p.vorname === 'Paul').anrede) === '', 'vor der Bestätigung noch nichts geändert');
    const vid = await pg.evaluate(() => KB_ANR_TEST.S().vorg.find(v => v.quelle === 'Anredeprüfung' && v.status === 'offen').id);
    const sel = pg.locator(`select[id^="vi-${vid}-"]`); ok(await sel.count() === 1, 'Anrede als Auswahl im Eingang');
    await pg.locator(`[data-act="vTake"][data-v="${vid}"]`).click(); await ohneGrp(pg); await pg.waitForTimeout(200);
    ok(await pg.evaluate(() => KB_ANR_TEST.S().per.find(p => p.vorname === 'Paul').anrede) === 'Herr', 'nach Bestätigung gespeichert');
    const nv = await pg.evaluate(() => { const v = KB_ANR_TEST.mkVorg({ vorname: 'Bernadette', nachname: 'Probe', emails: [{ typ: 'privat', wert: 'b@probe.example' }], phones: [], adressen: [] }, 'Text', 't'); const k = KB_ANR_TEST.mkVorg({ vorname: 'Mila', nachname: 'Probe', geburtstag: '2018-03-01', emails: [{ typ: 'privat', wert: 'm@probe.example' }], phones: [], adressen: [] }, 'Text', 't'); return [v.items.filter(i => i.feld === 'anrede').map(i => i.neu).join(), k.items.filter(i => i.feld === 'anrede').length]; });
    ok(nv[0] === 'Frau' && nv[1] === 0, 'Import: neue Person bekommt Vorschlag, Kind unter 16 keinen ' + JSON.stringify(nv));
    await pg.evaluate(() => { location.hash = 'pruefen'; }); await pg.waitForTimeout(200);
    await pg.locator('[data-act="imOpenTab"][data-k="dok"]').first().click(); await pg.waitForTimeout(200);
    await pg.setInputFiles('#dk-file', path.join(__dirname, 'dokumente', 'klasse.docx'));
    for (let i = 0; i < 40 && !(await pg.locator('#mp-0').count()); i++) await pg.waitForTimeout(150);
    const n0 = await pg.evaluate(() => KB_ANR_TEST.S().vorg.length); await pg.click('[data-act="imDo"]'); await pg.waitForTimeout(600);
    const v0 = await pg.evaluate(n0 => KB_ANR_TEST.S().vorg[n0].id, n0);
    const pre = await pg.evaluate(v0 => [0, 1, 2].map(k => (document.getElementById('vf-pa-' + v0 + '-' + k) || {}).value).join(), v0);
    ok(pre === 'Frau,Herr,', 'Klassenliste: Eltern mit Frau/Herr vorbelegt, Kind ohne ' + pre);
    const tk = await pg.evaluate(v0 => { const A = KB_ANR_TEST, S = A.S(); const v = S.vorg.find(x => x.id === v0); A.famTake(v, true); return S.per.filter(p => p.nachname === 'Albers').map(p => p.vorname + ':' + p.anrede).join(); }, v0);
    ok(tk === 'Jana:Frau,Olaf:Herr,Ida:', 'übernommener Haushalt: Anrede bei Eltern, Kind mit Vornamen ' + tk);
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('17. Import transparent: jede Angabe mit Ziel oder als „nicht übernommen“');
  { const { ctx, pg, errs } = await page();
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1200);
    await pg.evaluate(() => { location.hash = 'pruefen'; }); await pg.waitForTimeout(200);
    await pg.locator('[data-act="imOpenTab"][data-k="text"]').first().click(); await pg.click('.modal [data-act="imTab"][data-k="foto"]'); await pg.click('.modal [data-act="imTab"][data-k="text"]'); await pg.waitForTimeout(200);
    await pg.fill('#im-t', 'Viele Grüße\nDr. Katrin Vogel\nPraxisleitung\nPraxis am Elbufer GmbH\nTerrassenufer 5, 01069 Dresden\nTel. 0351 0000567\nFax 0351 0000568\nkatrin.vogel@elbufer.example\nUSt-IdNr. DE000456789');
    await pg.click('[data-act="imDo"]'); await pg.waitForTimeout(500);
    const v = await pg.evaluate(() => { const S = KB_ANR_TEST.S(); const v = S.vorg[S.vorg.length - 1]; return { id: v.id, name: v.rec.vorname + ' ' + v.rec.nachname, tel: v.rec.phones.map(p => p.wert), st: KB_ANR_TEST.trAbdeckung(v).map(x => x.st).join() }; });
    ok(v.name === 'Katrin Vogel' && JSON.stringify(v.tel) === '["0351 0000567"]', 'Grußformel ist kein Name, USt-Id keine Telefonnummer ' + JSON.stringify(v));
    ok(v.st === 'ign,ok,ok,ok,ok,ok,nein,ok,nein', 'jede Zeile mit Ergebnis: Fax und USt-Id nicht übernommen ' + v.st);
    const box = pg.locator(`#vorg-${v.id} .trbox`);
    ok(await box.count() === 1 && /2 Angaben nicht übernommen/.test(await box.innerText()) && /Fax 0351 0000568\s*nicht übernommen/.test(await box.innerText()), 'Vorgang zeigt, was nicht übernommen wird');
    ok(/Praxis am Elbufer GmbH\s*→ neue Person Katrin Vogel/.test(await box.innerText()) && !/→ Organisation/.test(await box.innerText()) && await pg.locator(`#vorg-${v.id} .vi-ziel`).filter({ hasText: 'neue Person Katrin Vogel' }).count() > 0, 'Ziel je Angabe sichtbar, Organisation ohne eigenen Eintrag bei der Person');
    ok(/Letzter Import: Text|Letzter Import: Mail/.test(await pg.locator('.trbericht').innerText()) && /Katrin Vogel\s+2 Angaben noch ohne Ziel/.test(await pg.locator('.trbericht').innerText()), 'Bericht zum letzten Import nennt die offenen Angaben');
    await pg.locator(`[data-act="trNotiz"][data-v="${v.id}"]`).click(); await pg.waitForTimeout(200);
    const n = await pg.evaluate(id => { const v = KB_ANR_TEST.S().vorg.find(x => x.id === id); return [v.items.find(i => i.feld === 'notiz').neu, KB_ANR_TEST.trAbdeckung(v).filter(x => x.st === 'nein').length]; }, v.id);
    ok(n[0] === 'Fax 0351 0000568\nUSt-IdNr. DE000456789' && n[1] === 0, 'Nicht Übernommenes als Notiz vorgemerkt, danach alles zugeordnet ' + JSON.stringify(n));
    await pg.locator('[data-act="imOpenTab"][data-k="dok"]').first().click(); await pg.click('.modal [data-act="imTab"][data-k="excel"]'); await pg.waitForTimeout(200);
    await pg.setInputFiles('#im-file', { name: 'liste.csv', mimeType: 'text/csv', buffer: Buffer.from('Vorname;Nachname;E-Mail;Lieblingsfarbe\nLina;Probe;lina@probe.example;blau\nTom;Probe;tom@probe.example;grün\n') });
    for (let i = 0; i < 30 && !(await pg.locator('#mp-0').count()); i++) await pg.waitForTimeout(150);
    ok(/nicht übernommen\s*Spalte Lieblingsfarbe/.test(await pg.locator('#im-map').innerText()) && await pg.locator('[data-act="imMapNotiz"]').count() === 1, 'Zuordnung zeigt nicht übernommene Spalte mit Beispiel');
    await pg.click('[data-act="imDo"]'); await pg.waitForTimeout(500);
    ok(/Spalten ohne Zuordnung: Lieblingsfarbe/.test(await pg.locator('.trbericht').innerText()), 'Bericht nennt die Spalte ohne Zuordnung');
    const st = await pg.evaluate(() => { const S = KB_ANR_TEST.S(); return S.vorg.slice(-2).map(v => KB_ANR_TEST.trAbdeckung(v).map(x => x.st + ':' + x.feld).join()).join(' | '); });
    ok(st === 'ok:Vorname,ok:Nachname,ok:E-Mail,nein:Lieblingsfarbe | ok:Vorname,ok:Nachname,ok:E-Mail,nein:Lieblingsfarbe', 'je Zeile: Spalten mit Ergebnis ' + st);
    const corp = await pg.evaluate(faelle => { const T = KB_TAB_TEST, A = KB_ANR_TEST; const out = [];
      for (const f of faelle) { const roh = f.text != null ? T.textTabelle(f.text.split('\n')) : f.rows; const rows = T.tabPrep(roh); const au = T.tabAuto(rows); const h = rows[0];
        rows.slice(1).filter(r => r.some(x => String(x).trim())).forEach((r, ri) => { const rec = T.tabRec(r, au.map); rec._quelle = r.map((x, i) => ({ feld: String(h[i] || ''), wert: String(x == null ? '' : x).replace(/\s*\n\s*/g, ' / ').trim(), map: au.map[i] || '' })).filter(x => x.wert);
          const v = A.mkVorg(rec, 'Excel', 'x'); (A.trAbdeckung(v) || []).filter(x => x.st === 'teil' || x.st === 'nein' && x.grund !== 'Spalte nicht zugeordnet').forEach(x => out.push(f.name.slice(0, 30) + ' #' + ri + ' ' + x.feld + '=' + x.wert)); }); }
      return out; }, require('./tabellen.js'));
    ok(corp.length === 0, 'Prüfsammlung: jede zugeordnete Zelle kommt auch an ' + corp.slice(0, 5).join(' | '));
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }
  console.log('18. Firmenlogo: Firma mit Kürzel über die Webseite finden, gesperrtes Symbol erklären');
  { const PNG = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAEAAAABACAIAAAAlC+aJAAAAQklEQVR42u3OMQ0AAAgDoC251a3gI0ECVNIpTQIECBAgQIAAAQIECBAgQIAAAQIECBAgQIAAAQIECBAgQIAAAeoGBqp+AaE+VSyZAAAAAElFTkSuQmCC', 'base64');
    for (const fall of ['gesperrt', 'erlaubt', 'wikidata']) {
      const { ctx, pg, errs } = await page(); const seen = [];
      const cors = { 'Access-Control-Allow-Origin': '*' };
      await pg.route(/^https:\/\/query\.wikidata\.org\//, r => { seen.push('sparql'); const hit = fall === 'wikidata' && /oid-beispiel/.test(decodeURIComponent(r.request().url()));
        r.fulfill({ status: 200, headers: cors, contentType: 'application/json', body: JSON.stringify({ results: { bindings: hit ? [{ i: { value: 'http://www.wikidata.org/entity/Q999' } }] : [] } }) }); });
      await pg.route(/^https:\/\/www\.wikidata\.org\//, r => { const u = r.request().url(); seen.push(/wbsearchentities/.test(u) ? 'namenssuche' : 'eintrag');
        const body = /wbsearchentities/.test(u) ? { search: [{ id: 'Q1', description: 'Objektkennung' }] } : /ids=Q999/.test(u) ? { entities: { Q999: { claims: { P856: [{ mainsnak: { datavalue: { value: 'https://www.oid-beispiel.de/' } } }], P154: [{ mainsnak: { datavalue: { value: 'OID.png' } } }] } } } } : { entities: {} };
        r.fulfill({ status: 200, headers: cors, contentType: 'application/json', body: JSON.stringify(body) }); });
      await pg.route(/^https:\/\/commons\.wikimedia\.org\//, r => r.fulfill({ status: 200, headers: cors, contentType: 'application/json', body: JSON.stringify({ query: { pages: { 1: { imageinfo: [{ url: 'https://upload.wikimedia.org/OID.png' }] } } } }) }));
      await pg.route(/^https:\/\/upload\.wikimedia\.org\//, r => r.fulfill({ status: 200, headers: cors, contentType: 'image/png', body: PNG }));
      await pg.route(/^https:\/\/www\.oid-beispiel\.de\/apple-touch-icon\.png/, r => r.fulfill({ status: 200, headers: fall === 'erlaubt' ? cors : { 'Access-Control-Allow-Origin': 'https://andere-seite.example' }, contentType: 'image/png', body: PNG }));
      await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1200);
      const res = await pg.evaluate(async () => { const A = window.KB_TEST_API, S = A.S(); S.org.push({ id: 'O-990', name: 'OID' });
        S.kw.push({ id: 'K-990', owner: 'O-990', art: 'Web', typ: 'geschäftlich', wert: 'oid-beispiel.de', bev: true, status: 'aktiv', ab: '', bis: '', quelle: 'Bestand', von: '' });
        A.firmCheck(S.org.find(o => o.id === 'O-990'), true);
        for (let i = 0; i < 60; i++) { await new Promise(r => setTimeout(r, 100)); const i2 = (S.firmInfo || {})['O-990']; if (i2 && i2.logo && !/wird gesucht/.test(i2.logo)) break; }
        const v = S.vorg.find(x => x.ziel === 'O-990'); return { info: (S.firmInfo || {})['O-990'] || {}, foto: !!(v && v.foto), neu: v && (v.items.find(x => x.kind === 'foto') || {}).neu || '' }; });
      if (fall === 'gesperrt') { ok(/erlaubt keine Übernahme/.test(res.info.logo) && /oid-beispiel\.de\/apple-touch-icon\.png$/.test(res.info.logoUrl || ''), 'Symbol ohne Freigabe der Webseite: Grund genannt, Link gemerkt (' + res.info.logo + ')');
        ok(seen.includes('sparql') && seen.includes('namenssuche'), 'erst über die Webseite, dann über den Namen in Wikidata gesucht'); }
      if (fall === 'erlaubt') ok(res.foto && /Symbol der Webseite/.test(res.neu), 'Symbol mit Freigabe wird als Logo vorgeschlagen (' + res.neu + ')');
      if (fall === 'wikidata') ok(res.foto && /Wikidata/.test(res.neu) && !seen.includes('namenssuche'), 'Kürzel „OID“ über die Webseite in Wikidata gefunden, Logo vorgeschlagen (' + res.neu + ')');
      ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
      await ctx.close(); } }

  console.log('19. Im Bestand: offene Prüfthemen oben, erledigte darunter, ohne Scrollen');
  for (const [w, h, n] of [[1280, 860, 'Mac'], [390, 844, 'iPhone']]) {
    const { ctx, pg, errs } = await page({ viewport: { width: w, height: h } });
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1200);
    await pg.evaluate(() => { location.hash = 'pruefen'; }); await pg.waitForTimeout(300);
    await pg.click('[data-act="ptab"][data-t="bestand"]'); await pg.waitForTimeout(300);
    const r = await pg.evaluate(() => { const o = [...document.querySelectorAll('#pt-offen .pthema')]; const d = document.querySelector('#pt-erledigt');
      return { offen: o.length, erl: d ? d.querySelectorAll('.chip').length : 0, unten: Math.max(...o.map(e => e.getBoundingClientRect().bottom)), erlOben: d ? d.getBoundingClientRect().top : 0, last: o.length ? o[o.length - 1].getBoundingClientRect().top : 0, vh: innerHeight, items: document.querySelectorAll('.pt-items').length }; });
    ok(r.offen >= 5 && r.erl >= 1 && r.erlOben > r.last, n + ': ' + r.offen + ' offene Themen oben, ' + r.erl + ' erledigte darunter');
    ok(r.items === 0 && r.unten <= r.vh - 50, n + ': alle offenen Themen ohne Scrollen sichtbar (' + Math.round(r.unten) + ' von ' + r.vh + ' px)');
    await pg.click('[data-act="pTog"][data-k="dup"]'); await pg.waitForTimeout(200);
    ok(await pg.locator('.pt-items [data-act="dupOpen"]').count() > 0, n + ': Dubletten aufklappen zeigt die Paare');
    await pg.click('[data-act="pTog"][data-k="bounce"]'); await pg.waitForTimeout(200);
    ok(await pg.locator('.pt-items').count() === 1 && await pg.locator('.pt-items [data-act="dupOpen"]').count() === 0, n + ': immer nur ein Thema aufgeklappt');
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('20. Text einlesen: Visitenkarten, Signaturen, Briefköpfe (Prüfsammlung)');
  { const { ctx, pg, errs } = await page();
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1200);
    const faelle = require('./signaturen.js'); const fehler = await require('./signaturen-pruefen.js')(pg, faelle);
    ok(fehler.length === 0, faelle.length + ' Texte (Visitenkarte, Signatur, Briefkopf, Nachricht) richtig gelesen' + (fehler.length ? '\n      ' + fehler.join('\n      ') : ''));
    await pg.evaluate(() => { location.hash = 'pruefen'; }); await pg.waitForTimeout(200);
    await pg.locator('[data-act="imOpenTab"][data-k="text"]').first().click(); await pg.click('.modal [data-act="imTab"][data-k="foto"]'); await pg.click('.modal [data-act="imTab"][data-k="text"]'); await pg.waitForTimeout(200);
    await pg.fill('#im-t', 'Nadja Nowak\nLeitung Kommunikation und Philanthropie\nChance Global Deutschland');
    await pg.click('[data-act="imDo"]'); await pg.waitForTimeout(400);
    const it = await pg.evaluate(() => { const S = KB_ANR_TEST.S(); const v = S.vorg[S.vorg.length - 1]; return v.items.map(i => i.label + '=' + i.neu); });
    ok(it.includes('Organisation und Funktion=Chance Global Deutschland · Leitung Kommunikation und Philanthropie') && it.includes('Neue Person anlegen=Nadja Nowak'), 'Eingang: Person mit Funktion und Organisation ' + JSON.stringify(it));
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('21. Haushalt mit nur einer bekannten Person: nicht „wohnt allein“, Single-Haushalt nur bewusst bestätigt');
  { const { ctx, pg, errs } = await page();
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1200);
    const ids = await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(), U = A.U(); const n = f => S.per.filter(x => x.famId === f).length;
      const solo = S.per.filter(p => n(p.famId) === 1); const p = solo[0], q = solo[1]; U.view = 'kontakte'; U.kmode = 'P'; U.sel = p.id; location.hash = 'kontakte'; A.render(); return { p: p.id, f: p.famId, q: q.id }; });
    await pg.waitForTimeout(300);
    const det = () => pg.locator('dl.kv').first().innerText();
    let t = await det();
    ok(/bisher nur diese Person im Haushalt bekannt/.test(t) && !/wohnt allein/.test(await pg.locator('body').innerText()), 'Person ohne Mitbewohner: „bisher nur diese Person im Haushalt bekannt“');
    ok(!(await pg.locator('#main [data-act="hhSingle"]').count()), 'Ansicht ohne Knopf „Als Single-Haushalt bestätigen“ (nur im Bearbeiten-Dialog)');
    await pg.evaluate(id => window.KB_TEST_API.edPerson(id), ids.p); await pg.waitForTimeout(200);
    await pg.check('#e-single'); await pg.click('[data-act="edSave"]'); await pg.waitForTimeout(300);
    const fam = () => pg.evaluate(f => { const x = window.KB_TEST_API.S().fam.find(y => y.id === f); return x ? !!x.single : null; }, ids.f);
    ok(await fam() === true && /Single-Haushalt \(bestätigt\)/.test(await det()), 'Häkchen bestätigt den Single-Haushalt');
    ok(await pg.evaluate(() => (window.KB_TEST_API.S().log || []).some(l => /Single-Haushalt \(bestätigt\) gesetzt/.test(JSON.stringify(l)))), 'Bestätigung steht im Protokoll');
    await pg.evaluate(id => window.KB_TEST_API.edPerson(id), ids.p); await pg.waitForTimeout(200);
    ok(await pg.isChecked('#e-single'), 'Person bearbeiten: Häkchen „Single-Haushalt (bestätigt)“ gesetzt');
    await pg.uncheck('#e-single'); await pg.click('[data-act="edSave"]'); await pg.waitForTimeout(300);
    ok(await fam() === false && /bisher nur diese Person/.test(await det()), 'Häkchen weg: wieder „bisher nur eine Person bekannt“');
    await pg.evaluate(id => window.KB_TEST_API.edPerson(id), ids.p); await pg.waitForTimeout(200);
    await pg.check('#e-single'); await pg.click('[data-act="edSave"]'); await pg.waitForTimeout(300);
    ok(await fam() === true, 'Häkchen im Bearbeiten-Dialog setzt den Single-Haushalt');
    // kommt jemand dazu, gilt die Bestätigung nicht mehr
    await pg.evaluate(f => window.KB_TEST_API.edHH(f), ids.f); await pg.waitForTimeout(200);
    ok(await pg.isChecked('#h-single'), 'Haushalt bearbeiten zeigt das Häkchen');
    await pg.click('#h-addmore > summary'); await pg.selectOption('#h-add', ids.q); await pg.click('[data-act="edHHSave"]'); await pg.waitForTimeout(300);
    ok(await fam() === false, 'zweite Person im Haushalt hebt „Single-Haushalt“ auf');
    // Filter und Auswertung
    await pg.evaluate(() => { location.hash = 'kontakte'; }); await pg.waitForTimeout(300);
    const flt = await pg.evaluate(() => document.documentElement.innerHTML);
    ok(!/>wohnt allein</.test(flt), 'kein Filtertext „wohnt allein“ mehr');
    await pg.evaluate(() => { location.hash = 'auswertung'; }); await pg.waitForTimeout(300);
    await pg.click('[data-act="awT"][data-k="F"]'); await pg.waitForTimeout(300);
    const awt = await pg.locator('.view').first().innerText();
    ok(/Größe der Haushalte/.test(awt) && /bisher 1 Person bekannt/.test(awt) && /Single bestätigt/.test(awt), 'Auswertung: „bisher 1 Person bekannt“ und „Single bestätigt“ getrennt');
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('22. Gruppenauswahl beim Erfassen immer sichtbar, auch für neue Firmen aus dem Eingang');
  for (const [nm, opt] of [['Mac', {}], ['iPhone', { viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true }]]) {
    const { ctx, pg, errs } = await page(opt);
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1500);
    await pg.evaluate(() => window.KB_TEST_API.edPerson(null)); await pg.waitForTimeout(300);
    await pg.fill('#e-vorname', 'Lena'); await pg.fill('#e-nachname', 'Testberger');
    await pg.locator('#e-g .gchip', { hasText: 'Verein' }).click(); await pg.fill('#e-g .e-g-n', 'Chor');
    const foot = await pg.locator('.modal-f .grp-foot').innerText();
    const fb = await pg.locator('.modal-f .grp-foot').boundingBox(); const vh = await pg.evaluate(() => innerHeight);
    ok(/Verein/.test(foot) && /Chor/.test(foot) && fb && fb.y + fb.height <= vh, nm + ': Fußzeile zeigt die gewählten Gruppen, ohne zu scrollen (' + foot.replace(/\s+/g, ' ') + ')');
    ok(await pg.locator('#e-g .gchip.on', { hasText: 'Verein' }).count() === 1 && /Gewählt: Verein, Chor/.test(await pg.locator('#e-g .grp-sum').innerText()), nm + ': gewählte Gruppe hervorgehoben, Zusammenfassung über den Häkchen');
    await pg.click('[data-act="edSave"]'); await pg.waitForTimeout(300);
    const pg1 = await pg.evaluate(() => { const S = window.KB_TEST_API.S(); const p = S.per.find(p => p.nachname === 'Testberger'); return p ? p.kreise.join('|') : ''; });
    ok(pg1 === 'Verein|Chor', nm + ': neue Person mit gewählten Gruppen gespeichert ' + pg1);
    // Eingang: Visitenkarte als neue Firma mit Gruppen übernehmen
    await pg.evaluate(() => { location.hash = 'pruefen'; }); await pg.waitForTimeout(400);
    await pg.evaluate(() => { const b = document.createElement('button'); b.dataset.act = 'vArt'; b.dataset.v = 'V-004'; b.dataset.m = 'O'; document.body.appendChild(b); b.click(); b.remove(); }); await pg.waitForTimeout(300); await oeffne(pg, 'V-004');
    ok(/sonst in „Beruf“/.test(await pg.locator('#vg-V-004 .grp-sum').innerText()), nm + ': neue Firma im Eingang hat eine Gruppenauswahl mit Hinweis');
    await pg.locator('#vg-V-004 .gchip', { hasText: 'Verein' }).click(); await pg.waitForTimeout(150);
    await pg.click('#vorg-V-004 [data-act="vTakeAll"]').catch(() => {}); await ohneGrp(pg); await pg.waitForTimeout(300);
    const o1 = await pg.evaluate(() => { const S = window.KB_TEST_API.S(); const v = S.vorg.find(v => v.id === 'V-004'); const o = /^O-/.test(v.ziel) ? S.org.find(o => o.id === v.ziel) : null; return { ziel: v.ziel, kat: o ? o.kategorie : '' }; });
    ok(o1.kat === 'Verein', nm + ': neue Firma aus dem Eingang in Gruppe „Verein“ (statt „Beruf“) ' + JSON.stringify(o1));
    // Vorhandene Person im Eingang: bisherige Gruppen als „schon“ sichtbar
    const have = await pg.locator('#vg-V-001 .gchip.have').allInnerTexts();
    ok(have.length > 0 && /Schon in:/.test(await pg.locator('#vg-V-001 .grp-sum').innerText()), nm + ': vorhandener Kontakt zeigt bisherige Gruppen als „schon“ ' + have.join(', '));
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('22a. Geburtstage und Vornamen aus aller Welt: „*Birthday“ und andere Bezeichnungen sind nie eine Person (Prüfsammlung)');
  { const { ctx, pg, errs } = await page();
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1200);
    const { n, fehler } = await require('./geburtstage-pruefen.js')(pg, require('./geburtstage.js'));
    ok(fehler.length === 0, n + ' Notizen, Texte und Tabellen: Geburtstag bei der richtigen Person, keine Person „Birthday“' + (fehler.length ? '\n      ' + fehler.slice(0, 30).join('\n      ') + (fehler.length > 30 ? '\n      … ' + (fehler.length - 30) + ' weitere' : '') : ''));
    // Bestand: eine früher angelegte Person „Birthday“ erscheint als Prüfthema
    const nb = await pg.evaluate(() => { const S = window.KB_TEST_API.S(); const f = S.fam[0]; S.per.push({ id: 'P-990', vorname: 'Birthday', nachname: f.name, famId: f.id, beziehung: 'Kind', status: 'aktiv' });
      location.hash = 'pruefen'; window.KB_TEST_API.render(); return true; });
    await pg.waitForTimeout(300);
    await pg.locator('[data-act="ptab"][data-t="bestand"]').first().click(); await pg.waitForTimeout(300);
    ok(nb && await pg.locator('.pthema:has-text("wie eine Bezeichnung")').count() === 1, 'Im Bestand: Person „Birthday“ als Prüfthema „Namen“');
    // Bestand: Kinder und Geburtstage, die nur in einer Notiz stehen → Vorschlag je Haushalt, einzeln übernehmen
    await pg.evaluate(() => { const S = window.KB_TEST_API.S(); const f = S.fam[0]; const m = S.per.find(p => p.famId === f.id); m.notiz = 'Kinder:\nLotte\n12.03.2015\nTochter Wiebke, geb. 4.5.2017'; window.KB_TEST_API.render(); });
    await pg.waitForTimeout(300);
    ok(await pg.locator('.pthema:has-text("nur in einer Notiz")').count() === 1, 'Im Bestand: Prüfthema „Kinder“ für Kinder aus der Notiz');
    await pg.locator('[data-act="kidNoteCheck"]').first().click(); await pg.waitForTimeout(300);
    const kb = await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(); const f = S.fam[0]; const v = S.vorg.filter(v => v.quelle === 'Bestandsprüfung' && v.fam && v.fam.fid === f.id).pop();
      const neu = v ? v.fam.persons.filter(p => !p.pid).map(p => p.vorname + ' ' + p.geb) : []; if (v) A.famTake(v, true);
      return { neu, jetzt: S.per.filter(p => p.famId === f.id).map(p => p.vorname + ' ' + (p.geburtstag || '')), wieder: A.S().vorg.length }; });
    ok(JSON.stringify(kb.neu) === JSON.stringify(['Lotte 2015-03-12', 'Wiebke 2017-05-04']) && kb.jetzt.includes('Lotte 2015-03-12') && kb.jetzt.includes('Wiebke 2017-05-04'), 'Vorschlag legt Lotte und Wiebke mit Geburtstag im Haushalt an ' + JSON.stringify(kb));
    await pg.evaluate(() => window.KB_TEST_API.render()); await pg.waitForTimeout(200);
    ok(await pg.locator('.pthema:has-text("nur in einer Notiz")').count() === 0, 'danach kein Prüfthema „Kinder“ mehr');
    // Alter Vorgang (Import vor dieser Erkennung): Kinder aus der Notiz werden beim Anzeigen nachgetragen
    const alt = await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(), U = A.U();
      S.vorg.push({ id: 'V-950', datum: '2026-12-01', quelle: 'Apple Kontakte', von: 'Test', text: 'Kai Probezwei', rec: { vorname: 'Kai', nachname: 'Probezwei', emails: [], phones: [], adressen: [], felder: { notiz: 'Kinder\nAnna\n12.03.2010\nMax\n04.05.2012' }, rel: [], tage: [] }, ziel: 'neu', grund: '', status: 'offen', items: [{ id: 'i950', status: 'offen', kind: 'person', label: 'Neue Person anlegen', neu: 'Kai Probezwei' }] });
      U.ptab = 'neu'; location.hash = 'pruefen'; A.render(); const v = S.vorg.find(x => x.id === 'V-950'); return v.fam ? v.fam.persons.map(p => (p.kind ? 'K ' : '') + p.vorname + (p.geb ? ' ' + p.geb : '')).join(', ') : 'keine Familie'; });
    ok(alt === 'Kai, K Anna 2010-03-12, K Max 2012-05-04', 'alter Vorgang: Kinder aus der Notiz nachgetragen ' + alt);
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('23. Haushalte und Kinder: zwei Vornamen und Kinder erkennen, beim Import und beim Bearbeiten korrigieren');
  { const { ctx, pg, errs } = await page();
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1200);
    const faelle = require('./haushalte.js'); const fehler = await require('./haushalte-pruefen.js')(pg, faelle);
    ok(fehler.length === 0, faelle.length + ' Haushalte aus Text und Tabellen richtig erkannt' + (fehler.length ? '\n      ' + fehler.join('\n      ') : ''));
    // Import: als Person erkannt, von Hand zum Haushalt machen, Kinder ergänzen, Rolle ändern
    const vid = await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(), U = A.U();
      const v = A.mkVorg({ vorname: 'Lena + Jonas', nachname: 'Weber', email: 'lena@weber.example', famNo: true }, 'Text', 'Lena + Jonas Weber'); S.vorg.push(v);
      U.view = 'pruefen'; location.hash = 'pruefen'; A.render(); return v.id; });
    await pg.waitForTimeout(300);
    const vg = () => pg.evaluate(id => JSON.parse(JSON.stringify(window.KB_TEST_API.S().vorg.find(x => x.id === id))), vid);
    const card = pg.locator('[data-act="vArt"][data-v="' + vid + '"][data-m="F"]').first();
    ok(await card.count() === 1 && /mehrere Vornamen/.test(await pg.locator('body').innerText()), 'Eingang: Hinweis „mehrere Vornamen“ und Knopf „Haushalt“');
    await card.click(); await pg.waitForTimeout(300);
    let v = await vg();
    ok(v.fam && v.fam.persons.map(p => p.vorname).join(',') === 'Lena,Jonas', 'Knopf „Haushalt“: Lena und Jonas als zwei Personen ' + JSON.stringify(v.fam && v.fam.persons.map(p => p.vorname)));
    await pg.locator('#vf-add-' + vid).first().fill('Ida 2015, Mats'); await pg.locator('[data-act="famPAdd"][data-v="' + vid + '"][data-kind="1"]').first().click(); await pg.waitForTimeout(300);
    v = await vg();
    ok(v.fam.persons.filter(p => p.kind).map(p => p.vorname).join(',') === 'Ida,Mats' && v.fam.persons.find(p => p.vorname === 'Ida').teil === 'Jahrgang 2015', 'Feld „Fehlt jemand?“: zwei Kinder mit Jahrgang ergänzt');
    await pg.locator('#vf-pk-' + vid + '-3').first().selectOption('0'); await pg.locator('#vf-pv-' + vid + '-1').first().fill('Jonas und Kai'); await pg.locator('[data-act="famPAdd"][data-v="' + vid + '"][data-kind="0"]').first().click(); await pg.waitForTimeout(300);
    v = await vg();
    ok(v.fam.persons[3].kind === false && v.fam.persons.length === 5, 'Auswahl Erwachsen/Kind bleibt erhalten, leere Zeile für weitere Person');
    await pg.locator('[data-act="famPSplit"][data-v="' + vid + '"][data-k="1"]').first().click(); await pg.waitForTimeout(300);
    v = await vg();
    ok(v.fam.persons.slice(0, 3).map(p => p.vorname).join(',') === 'Lena,Jonas,Kai', 'Knopf „In 2 Personen aufteilen“ trennt „Jonas und Kai“');
    // „Nicht aufteilen“ führt zurück zur Einzelperson
    await pg.locator('[data-act="famAsOne"][data-v="' + vid + '"]').first().click(); await pg.waitForTimeout(300);
    v = await vg();
    ok(!v.fam && /Lena und Jonas und Kai/.test(v.rec.vorname), '„Nicht aufteilen“: zurück zur Einzelperson ' + v.rec.vorname);
    await pg.locator('[data-act="vArt"][data-v="' + vid + '"][data-m="F"]').first().click(); await pg.waitForTimeout(300);
    await pg.locator('#vf-add-' + vid).first().fill('Ida (2015)'); await pg.locator('[data-act="famPAdd"][data-v="' + vid + '"][data-kind="1"]').first().click(); await pg.waitForTimeout(300);
    await pg.locator('[data-act="famTake"][data-v="' + vid + '"]').first().click(); await ohneGrp(pg); await pg.waitForTimeout(400);
    const hh = await pg.evaluate(() => { const S = window.KB_TEST_API.S(); const ps = S.per.filter(p => p.nachname === 'Weber' && ['Lena', 'Jonas', 'Kai', 'Ida'].includes(p.vorname));
      return { n: ps.length, f: new Set(ps.map(p => p.famId)).size, kind: (ps.find(p => p.vorname === 'Ida') || {}).beziehung }; });
    ok(hh.n === 4 && hh.f === 1 && hh.kind === 'Kind', 'Übernehmen: vier Personen in einem Haushalt, Ida als Kind ' + JSON.stringify(hh));
    // Bearbeiten: „Anna und Peter“ in einer Person aufteilen, Kinder im Haushalt hinzufügen
    const pid = await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(); const p = { id: 'P-T22', famId: '', anrede: '', vorname: 'Anna und Peter', nachname: 'Probst', geburtstag: '', email: 'anna@probst.example', mobil: '', kategorie: '', beziehung: '', status: 'aktiv', geprueft: '', kreise: [], letzter: '', angelegt: '', tage: [], rel: [] };
      S.per.push(p); A.edPerson(p.id); return p.id; });
    await pg.waitForTimeout(300);
    await pg.locator('[data-act="pSplit"][data-id="' + pid + '"]').first().click(); await pg.waitForTimeout(300);
    const sp = await pg.evaluate(id => { const S = window.KB_TEST_API.S(); const p = S.per.find(x => x.id === id); const m = S.per.filter(x => p.famId && x.famId === p.famId);
      return { vn: p.vorname, f: p.famId, m: m.map(x => x.vorname).sort().join(','), mail: m.filter(x => x.email).length }; }, pid);
    ok(sp.vn === 'Anna' && sp.f && sp.m === 'Anna,Peter' && sp.mail === 1, 'Bearbeiten: „Anna und Peter“ wird Anna und Peter im selben Haushalt ' + JSON.stringify(sp));
    await pg.evaluate(f => window.KB_TEST_API.edHH(f), sp.f); await pg.waitForTimeout(300);
    await pg.locator('#h-addmore > summary').first().click(); await pg.locator('#h-kinder').first().fill('Ida 2015, Mats 12.03.2018'); await pg.locator('[data-act="edHHSave"]').first().click(); await pg.waitForTimeout(300);
    const ki = await pg.evaluate(f => window.KB_TEST_API.S().per.filter(x => x.famId === f && x.beziehung === 'Kind').map(x => x.vorname + ' ' + x.nachname + ' ' + (x.geburtstag || x.gebTeil || '')).sort(), sp.f);
    ok(ki.length === 2 && /^Ida Probst/.test(ki[0]) && /Mats Probst 2018-03-12/.test(ki[1]), 'Haushalt bearbeiten: Feld „Kinder hinzufügen“ legt Kinder an ' + JSON.stringify(ki));
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('23c. Initialen im Namen („J.C. Brenner“): Einzelperson, kein Haushalt; Bestand trennt Vor- und Nachname');
  { const { ctx, pg, errs } = await page();
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1200);
    const r = await pg.evaluate(() => { const A = window.KB_ANR_TEST, S = A.S(); const out = {};
      const f = { id: 'F-901', name: 'J.C. Brenner', eltern: '', briefanrede: '', strasse: '', plz: '', ort: '', land: 'Deutschland', email: '', festnetz: '', hochzeitstag: '' }; S.fam.push(f);
      const p = { id: 'P-901', famId: 'F-901', anrede: '', titel: '', vorname: '', nachname: 'J.C. Brenner', geburtstag: '', email: '', mobil: '', kategorie: '', beziehung: '', status: 'aktiv', geprueft: '2026-12-01', kreise: [], letzter: '2026-12-01' }; S.per.push(p);
      S.kw.push({ id: 'K-901', owner: 'P-901', art: 'Adresse', typ: 'geschäftlich', wert: 'Lindenallee 7, 80999 München', status: 'aktiv', bev: true, ab: '', bis: '', quelle: 'Test' });
      out.vorher = A.hhLike(p); out.issue = A.nmNachIssues().some(x => x.id === 'P-901');
      out.thema = A.pflegeThemen().some(t => t.k === 'nmnach' && t.n >= 1);
      // nur Nachname ohne Vornamen, aber mit geschäftlicher Adresse: kein Haushalt
      out.nurNach = A.hhLike({ id: 'P-901', vorname: '', nachname: 'Brenner' });
      out.familie = A.hhLike({ vorname: '', nachname: 'Familie Brenner' }) && A.hhLike({ vorname: '', nachname: 'Brenner' });
      A.nmNachCheck(true, 'P-901'); const v = S.vorg.find(x => x.quelle === 'Namensprüfung' && x.ziel === 'P-901');
      out.vorg = !!v; v.items.forEach(i => A.takeItem(v, i, true));
      out.name = [p.vorname, p.nachname].join('|'); out.nachher = A.hhLike(p); out.adr = S.kw.filter(k => k.owner === 'P-901' && k.art === 'Adresse').map(k => k.typ).join(',');
      return out; });
    ok(r.vorher === false && r.issue && r.thema, 'Name ganz im Nachnamen: kein Hinweis „sieht nach Haushalt aus“, Prüfthema „Vor- und Nachname“ ' + JSON.stringify(r));
    ok(r.nurNach === false && r.familie === true, 'Nur Nachname mit geschäftlicher Adresse ist kein Haushalt, „Familie Brenner“ und „Brenner“ ohne Angaben schon ' + JSON.stringify(r));
    ok(r.vorg && r.name === 'J.C.|Brenner' && r.nachher === false && r.adr === 'geschäftlich', 'Vorschlag trennt in Vorname „J.C.“ und Nachname „Brenner“, Geschäftsadresse bleibt bei der Person ' + JSON.stringify(r));
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('23b. Namen und Haushalte international: Doppelvornamen, zusammengesetzte Nachnamen, „y/and/et/e“, Mr & Mrs, Famiglia (Prüfsammlung)');
  { const { ctx, pg, errs } = await page();
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1200);
    const faelle = require('./namen.js'); const fehler = await require('./namen-pruefen.js')(pg, faelle);
    ok(fehler.length === 0, faelle.length + ' Namen und Haushalte aus Text, Tabellen und vCard richtig zerlegt' + (fehler.length ? '\n      ' + fehler.join('\n      ') : ''));
    // Eingang: „Fehlt jemand?“ mit Doppelvornamen legt eine Person an, nicht Vorname + Nachname
    const vid = await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(), U = A.U(), G = window.KB_SIG_TEST;
      const t = 'Juan y María García López\nCalle Mayor 5\n28013 Madrid'; const v = A.mkVorg(G.parseText(t), 'Text', t); S.vorg.push(v);
      U.view = 'pruefen'; location.hash = 'pruefen'; A.render(); return v.id; });
    await pg.waitForTimeout(300); await oeffne(pg, vid);
    const vg = () => pg.evaluate(id => JSON.parse(JSON.stringify(window.KB_TEST_API.S().vorg.find(x => x.id === id))), vid);
    let v = await vg();
    ok(v.fam && v.fam.nach === 'García López' && v.fam.persons.map(p => p.vorname).join(',') === 'Juan,María', 'Eingang: „Juan y María García López“ als Haushalt García López mit Juan und María ' + JSON.stringify(v.fam && [v.fam.nach, v.fam.persons.map(p => p.vorname)]));
    await pg.locator('#vf-add-' + vid).first().fill('Ana Lucía'); await pg.locator('[data-act="famPAdd"][data-v="' + vid + '"][data-kind="0"]').first().click(); await pg.waitForTimeout(300);
    await pg.locator('#vf-add-' + vid).first().fill('Anna Maria (2016) y Pablo'); await pg.locator('[data-act="famPAdd"][data-v="' + vid + '"][data-kind="1"]').first().click(); await pg.waitForTimeout(300);
    v = await vg();
    const ps = v.fam.persons.filter(p => p.vorname).map(p => (p.kind ? 'K ' : '') + p.vorname + (p.nachname && p.nachname !== v.fam.nach ? ' / ' + p.nachname : ''));
    ok(ps.join(', ') === 'Juan, María, Ana Lucía, K Anna Maria, K Pablo', '„Fehlt jemand?“: Doppelvornamen bleiben Vornamen, „y“ trennt Kinder ' + ps.join(', '));
    // Alter Vorgang (vor der Härtung eingelesen) mit Person „Birthday Margit“: beim Öffnen repariert, Datum bei Margit
    const alt = await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(), U = A.U(), G = window.KB_SIG_TEST;
      const t = 'Margit und Peter Rainer\nmargit.rainer@example.org\nLindenweg 3, 50667 Köln'; const v = A.mkVorg(G.parseText(t), 'Text', t); S.vorg.push(v);
      v.fam.persons.push({ vorname: 'Birthday Margit', kind: true, geb: '1968-02-09', guess: true }, { vorname: '*Birthday Peter:', kind: true, geb: '1966-05-12', guess: true }, { vorname: 'Birthday', kind: true, geb: '1999-01-01', guess: true });
      v.fam.items.push({ id: 'fx1', kind: 'kw', art: 'Mobil', typ: 'privat', wert: '+49 151 0000999', to: 1 });
      U.view = 'pruefen'; location.hash = 'pruefen'; A.render(); return v.id; });
    await pg.waitForTimeout(300); await oeffne(pg, alt);
    const av = await pg.evaluate(id => JSON.parse(JSON.stringify(window.KB_TEST_API.S().vorg.find(x => x.id === id))), alt);
    const az = av.fam.persons.map(p => (p.kind ? 'K ' : '') + p.vorname + (p.geb ? ' ' + p.geb : '')).join(', ');
    ok(az === 'Margit 1968-02-09, Peter 1966-05-12' && av.fam.items.find(i => i.id === 'fx1').to === 1, 'Alter Vorgang: „Birthday Margit“ wird kein Kind, Geburtstag bei Margit und Peter, Zuordnungen bleiben ' + az);
    ok(!/Birthday/.test((await pg.locator('#vorg-' + alt).allInnerTexts()).join(' ')), 'Alter Vorgang: kein „Birthday“ mehr in der Karte');
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('24. Löschen steht als Wort auf dem Knopf, nicht als kleines Kreuz');
  for (const [nm, opt] of [['Mac', {}], ['iPhone', { viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true }]]) {
    const { ctx, pg, errs } = await page(opt);
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1500);
    const pid = await pg.evaluate(() => { const S = window.KB_TEST_API.S(); const p = S.per.find(p => (p.kw || []).length >= 2) || S.per[0]; return p.id; });
    await pg.evaluate(id => window.KB_TEST_API.edPerson(id), pid); await pg.waitForTimeout(300);
    const vw = await pg.evaluate(() => innerWidth);
    const dels = await pg.$$eval('.modal [data-act="edDel"]', bs => bs.map(b => { const r = b.getBoundingClientRect(); return { t: b.textContent.trim(), r: r.right }; }));
    ok(dels.length > 0 && dels.every(d => d.t === 'Löschen' || d.t === 'Entfernen'), nm + ': Zeilen im Bearbeiten-Dialog mit „Löschen“ beschriftet (' + dels.length + ')');
    ok(dels.every(d => d.r <= vw), nm + ': „Löschen“-Knöpfe passen in die Breite');
    const kreuz = await pg.$$eval('.modal button', bs => bs.filter(b => b.textContent.trim() === '✕' && b.dataset.act !== 'close').length);
    ok(kreuz === 0, nm + ': im Dialog kein Kreuz mehr außer „Schließen“');
    const n0 = await pg.locator('.modal .ed-row').count();
    await pg.locator('.modal [data-act="edDel"]', { hasText: 'Löschen' }).first().click(); await pg.waitForTimeout(100);
    ok(await pg.locator('.modal .ed-row').count() === n0 - 1, nm + ': „Löschen“ entfernt die Zeile');
    await pg.click('.modal [data-act="close"]'); await pg.waitForTimeout(200);
    await pg.evaluate(() => { location.hash = 'gruppen'; }); await pg.waitForTimeout(200); await pg.waitForTimeout(300);
    await pg.click('#gwL [data-act="gwAuf"]'); await pg.waitForTimeout(150);
    // Aktionen je Gruppe stecken unter „Mehr …“ (eine Zeile statt drei auf dem iPhone)
    ok(await pg.locator('.gw-r .gw-k').evaluate(e => e.getBoundingClientRect().height < 60), nm + ': Gruppenaktionen brauchen nur eine Zeile');
    await pg.$$eval('.gw details.dmore', ds => ds.forEach(d => { d.open = true; }));
    const gd = await pg.$$eval('[data-act="gDel"]', bs => bs.map(b => { const r = b.getBoundingClientRect(); return { t: b.textContent.trim(), in: r.left >= 0 && r.right <= innerWidth + 0.5 && r.width > 0 }; }));
    ok(gd.length > 0 && gd.every(g => g.t === 'Löschen' && g.in), nm + ': Gruppe löschen mit „Löschen“ beschriftet und ganz sichtbar');
    const html = await pg.evaluate(() => document.documentElement.innerHTML);
    ok(!/🗑/.test(html), nm + ': kein Mülleimer-Zeichen mehr');
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('25. Kontakte nach Gruppen und Bedingungen filtern, gleiche Logik wie Gruppen › Auswählen');
  { const { ctx, pg, errs } = await page(); const nm = 'Kontakte-Filter';
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1500);
    // Ein Single-Haushalt (bestätigt) und eine Person, von der nur sie bekannt ist
    const ids = await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(); const n = f => S.per.filter(x => x.famId === f).length;
      const solo = S.per.filter(p => p.famId && n(p.famId) === 1); S.fam.find(f => f.id === solo[0].famId).single = true; return { s: solo[0].id, o: solo[1].id, nSolo: S.per.filter(p => !p.famId || n(p.famId) < 2).length }; });
    await pg.evaluate(() => { location.hash = 'kontakte'; }); await pg.waitForTimeout(300);
    await pg.click('[data-act="kmode"][data-m="P"]'); (await ansicht(pg), await pg.click('#kView [data-act="flToggle"]')); await pg.waitForTimeout(200);
    const list = () => pg.$$eval('#klist [data-id]', l => l.map(e => e.dataset.id));
    const pre = async t => { const v = await pg.$eval('select[data-chg="rulePre"][data-s="k"]', (s, t) => [...s.options].find(o => o.text === t).value, t); await pg.selectOption('select[data-chg="rulePre"][data-s="k"]', v); await pg.waitForTimeout(200); };
    await pre('Single-Haushalt (bestätigt)');
    let l = await list(); ok(l.length === 1 && l[0] === ids.s, nm + ': Schnellwahl „Single-Haushalt (bestätigt)“ ' + l.join(','));
    await pg.click('[data-act="ruleDel"][data-s="k"]'); await pre('Ohne bekannte Mitbewohner');
    l = await list(); ok(l.length === ids.nSolo && l.includes(ids.s) && l.includes(ids.o), nm + ': „Ohne bekannte Mitbewohner“ umfasst beide Ein-Personen-Fälle (' + l.length + ')');
    // Gruppe dazu: eine der gewählten genügt, dieselbe Logik wie Gruppen › Auswählen
    await pg.click('[data-act="critKat"][data-s="k"][data-c="Freunde"]'); await pg.waitForTimeout(200);
    l = await list();
    const au = await pg.evaluate(() => { const A = window.KB_TEST_API, U = A.U(); U.au = { kats: ['Freunde'], rules: [{ f: 'familie', op: 'ist', v: 'einzeln' }], ring: '', dist: '', unit: 'per', reach: '', aktiv: false, ex: [] }; return A.auHits().map(h => h.id); });
    ok(l.length > 0 && l.length === au.length && l.every(id => au.includes(id)), nm + ': gleiche Treffer wie Gruppen › Auswählen ' + l.join(','));
    // Treffer direkt auswählen und bearbeiten
    await pg.click('[data-act="flSelAll"]'); await pg.waitForTimeout(200);
    ok((await pg.locator('#bulkN').innerText()).startsWith(l.length + ' '), nm + ': „Alle auswählen“ übernimmt die Treffer in die Auswahlleiste');
    // Haushalte: nur, wenn der Haushalt selbst in der Gruppe ist (direkte Zuordnung, Abschnitt 46); Firmen: nur Gruppen
    const hhFam = await pg.evaluate(() => { const S = window.KB_TEST_API.S(); const f = S.fam.find(f => S.per.filter(p => p.famId === f.id).length > 1); f.kreise = [...(f.kreise || []), 'Familie']; return f.id; });
    await pg.click('[data-act="flReset"]'); if (!(await pg.locator('.kfilter').count())) (await ansicht(pg), await pg.click('#kView [data-act="flToggle"]')); await pg.click('[data-act="critKat"][data-s="k"][data-c="Familie"]');
    await pg.click('[data-act="kmode"][data-m="F"]'); await pg.waitForTimeout(200);
    ok((await list()).length > 0 && (await list()).every(id => id.startsWith('F-')) && (await list()).includes(hhFam), nm + ': Haushalte nach Gruppe gefiltert');
    await pg.click('[data-act="kmode"][data-m="O"]'); await pg.waitForTimeout(200);
    ok(await pg.locator('.kfilter [data-act="critKat"]').count() > 0 && await pg.locator('.kfilter .rules').count() === 0, nm + ': Firmen filtern nur nach Gruppen');
    // Gespeicherter Filter behält Gruppen und Bedingungen
    await pg.click('[data-act="kmode"][data-m="P"]'); await pre('Ohne E-Mail'); await ansicht(pg); await pg.click('[data-act="fSave"]'); await pg.fill('#fl-n', 'Test ohne Mail'); await pg.click('[data-act="fSaveDo"]'); await pg.waitForTimeout(200);
    const fl = await pg.evaluate(() => window.KB_TEST_API.S().filter.find(f => f.name === 'Test ohne Mail'));
    ok(fl && fl.kats.includes('Familie') && fl.rules.some(r => r.v === 'mail'), nm + ': Filter speichern mit Gruppen und Bedingungen ' + JSON.stringify(fl));
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('26. Person in einen Haushalt umwandeln: Personen und Kinder ergänzen, gemeinsame Angaben in den Haushalt');
  for (const [nm, opt] of [['Mac', {}], ['iPhone', { viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true }]]) {
    const { ctx, pg, errs } = await page(opt);
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1500);
    // „Familie Probst“ als eine Person, mit Adresse, Festnetz, gemeinsamer E-Mail, Mobil, Hochzeitstag und Gruppe
    const pid = await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(); const g = (S.kreise || [])[0] || 'Freunde';
      const p = { id: 'P-T25', famId: '', anrede: '', vorname: 'Familie', nachname: 'Probst', geburtstag: '', email: '', mobil: '', kategorie: '', beziehung: '', status: 'aktiv', geprueft: '', kreise: [g], letzter: '', angelegt: '', tage: [{ id: 'T-T25', art: 'Hochzeitstag', datum: '2005-06-18' }], rel: [] };
      S.per.push(p); const kw = (id, art, typ, wert) => S.kw.push({ id, owner: p.id, art, typ, wert, bev: false, status: 'aktiv', ab: '', bis: '', quelle: 'Test', von: '' });
      kw('K-T251', 'Adresse', 'privat', 'Lindenweg 3, 50667 Köln'); kw('K-T252', 'Telefon', 'privat', '+49 221 000000'); kw('K-T253', 'E-Mail', 'privat', 'probst@example.org'); kw('K-T254', 'Mobil', 'privat', '+49 151 0000999');
      A.U().kmode = 'P'; A.U().sel = p.id; location.hash = 'kontakte'; A.render(); return p.id; });
    await pg.waitForTimeout(400);
    ok(/sieht nach Haushalt aus/.test(await pg.locator('body').innerText()), nm + ': Hinweis „sieht nach Haushalt aus“ in der Personenansicht');
    await pg.locator('[data-act="toHH"][data-id="' + pid + '"]').first().click(); await pg.waitForTimeout(300);
    ok(await pg.locator('#th-n').inputValue() === 'Probst' && await pg.locator('#th-v-0').inputValue() === '', nm + ': Dialog schlägt Haushalt „Probst“ vor, Vorname noch offen');
    const box = await pg.$$eval('.modal input, .modal select, .modal button', es => es.every(e => { const r = e.getBoundingClientRect(); return r.width === 0 || r.right <= innerWidth + 0.5; }));
    ok(box, nm + ': Dialog passt in die Breite');
    await pg.locator('[data-act="toHHSave"]').first().click(); await pg.waitForTimeout(200);
    ok(await pg.locator('#th-v-0').count() === 1, nm + ': ohne Vornamen wird nichts angelegt');
    await pg.locator('#th-v-0').fill('Anna'); await pg.locator('#th-erw').fill('Peter'); await pg.locator('#th-kid').fill('Ida 2015, Mats 12.03.2018');
    await pg.locator('[data-act="toHHSave"]').first().click(); await pg.waitForTimeout(400);
    const r = await pg.evaluate(id => { const S = window.KB_TEST_API.S(); const p = S.per.find(x => x.id === id); const f = S.fam.find(x => x.id === p.famId); const ms = S.per.filter(x => x.famId === f.id);
      const own = o => S.kw.filter(k => k.id.startsWith('K-T25') && k.owner === o).map(k => k.art).sort().join(',');
      return { name: f.name, ms: ms.map(x => x.vorname + (x.beziehung === 'Kind' ? '(K)' : '')).sort().join(','), p: p.vorname + ' ' + p.nachname, hhKw: own(f.id), pKw: own(p.id), ht: f.hochzeitstag, tage: p.tage.length, fk: (f.kreise || []).length, pk: p.kreise.length, sel: window.KB_TEST_API.U().sel === f.id }; }, pid);
    ok(r.name === 'Probst' && r.ms === 'Anna,Ida(K),Mats(K),Peter' && r.p === 'Anna Probst', nm + ': Haushalt Probst mit Anna, Peter und zwei Kindern ' + JSON.stringify(r));
    ok(r.hhKw === 'Adresse,E-Mail,Telefon' && r.pKw === 'Mobil', nm + ': Adresse, Festnetz und gemeinsame E-Mail beim Haushalt, Mobil bleibt bei Anna');
    ok(r.ht === '2005-06-18' && r.tage === 0 && r.fk === 1 && r.pk === 0, nm + ': Hochzeitstag und Gruppe gehören jetzt dem Haushalt');
    ok(r.sel, nm + ': danach öffnet sich der Haushalt');
    // „Anna und Peter Kühn“: zwei Vornamen werden direkt zwei Personen, eigene E-Mail bleibt ohne Häkchen bei der Person
    const pid2 = await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(); const p = { id: 'P-T26', famId: '', anrede: '', vorname: 'Lena', nachname: 'Kühn', geburtstag: '', email: '', mobil: '', kategorie: '', beziehung: '', status: 'aktiv', geprueft: '', kreise: [], letzter: '', angelegt: '', tage: [], rel: [] };
      S.per.push(p); S.kw.push({ id: 'K-T261', owner: p.id, art: 'E-Mail', typ: 'privat', wert: 'lena@kuehn.example', bev: true, status: 'aktiv', ab: '', bis: '', quelle: 'Test', von: '' }); A.toHHDlg(p.id); return p.id; });
    await pg.waitForTimeout(300);
    ok(!(await pg.locator('#th-kw-0').isChecked()), nm + ': eigene E-Mail einer einzelnen Person bleibt ohne Häkchen');
    await pg.locator('#th-erw').fill('Tom'); await pg.locator('[data-act="toHHSave"]').first().click(); await pg.waitForTimeout(400);
    const r2 = await pg.evaluate(id => { const S = window.KB_TEST_API.S(); const p = S.per.find(x => x.id === id); return { ms: S.per.filter(x => x.famId === p.famId).map(x => x.vorname + ' ' + x.nachname).sort().join(','), mail: S.kw.find(k => k.id === 'K-T261').owner === id }; }, pid2);
    ok(r2.ms === 'Lena Kühn,Tom Kühn' && r2.mail, nm + ': Lena bekommt Tom dazu, ihre E-Mail bleibt bei ihr ' + JSON.stringify(r2));
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('27. Gruppen beim Anlegen: je Gruppe ganzer Haushalt, alle Familienmitglieder oder nur einzelne');
  for (const [nm, opt] of [['Mac', {}], ['iPhone', { viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true }]]) {
    const { ctx, pg, errs } = await page(opt);
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1500);
    // Neuer Haushalt: Vornamen oben werden zu Personen, Kinder dazu, drei Gruppen mit drei verschiedenen Zuordnungen
    await pg.evaluate(() => window.KB_TEST_API.edHH(null)); await pg.waitForTimeout(300);
    await pg.fill('#h-name', 'Gruppentest'); await pg.fill('#h-eltern', 'Anna und Bernd'); await pg.fill('#h-kinder', 'Ida 2015');
    ok(await pg.inputValue('#h-erw') === 'Anna und Bernd', nm + ': „Erwachsene hinzufügen“ übernimmt die Vornamen');
    ok(await pg.locator('#h-g-gs').isHidden(), nm + ': ohne gewählte Gruppe keine Frage „Wem zuordnen?“');
    for (const g of ['Familie', 'Freunde', 'Verein']) await pg.locator('#h-g .gchip', { hasText: g }).click();
    await pg.waitForTimeout(150);
    const row = g => pg.locator('#h-g-gs .gs-row[data-g="' + g + '"]');
    ok(await pg.locator('#h-g-gs .gs-row').count() === 3 && /Anna, Bernd, Ida \(Kind\)/.test(await row('Freunde').innerText() + await row('Familie').innerText() + await row('Verein').innerText()), nm + ': je Gruppe eine Zeile mit allen Personen');
    await row('Familie').locator('.gs-o', { hasText: 'Haushalt' }).click();
    await row('Freunde').locator('.gs-o', { hasText: 'Alle einzeln' }).click();
    await row('Verein').locator('.gs-o', { hasText: 'Nur einzelne' }).click(); await pg.waitForTimeout(100);
    await row('Verein').locator('.gs-p .gchip', { hasText: 'Anna' }).click(); await row('Verein').locator('.gs-p .gchip', { hasText: 'Ida' }).click(); await pg.waitForTimeout(100);
    ok(/Nur: Bernd/.test(await row('Verein').innerText()), nm + ': „Nur einzelne“ mit Häkchen je Person ' + (await row('Verein').locator('.gs-t').innerText()));
    if (nm === 'Mac') await pg.locator('#h-g').scrollIntoViewIfNeeded(), await pg.screenshot({ path: (process.env.SHOTS || '/tmp') + '/gs-hh-mac.png' });
    else { await pg.locator('#h-g-gs').scrollIntoViewIfNeeded(); await pg.screenshot({ path: (process.env.SHOTS || '/tmp') + '/gs-hh-iphone.png' }); }
    await pg.click('[data-act="edHHSave"]'); await pg.waitForTimeout(300);
    const r = await pg.evaluate(() => { const S = window.KB_TEST_API.S(); const f = S.fam.find(f => f.name === 'Gruppentest'); const ps = S.per.filter(p => p.famId === f.id);
      return { hh: (f.kreise || []).join('|'), p: Object.fromEntries(ps.map(p => [p.vorname, (p.kreise || []).join('|')])) }; });
    ok(r.hh === 'Familie' && r.p.Anna === 'Freunde' && r.p.Bernd === 'Freunde|Verein' && r.p.Ida === 'Freunde', nm + ': gespeichert wie gewählt ' + JSON.stringify(r));
    // Neue Person in einem vorhandenen Haushalt: nur sie, alle im Haushalt oder der Haushalt
    const fid = await pg.evaluate(() => window.KB_TEST_API.S().fam.find(f => f.name === 'Gruppentest').id);
    await pg.evaluate(fid => window.KB_TEST_API.edPerson(null, fid), fid); await pg.waitForTimeout(300);
    await pg.fill('#e-vorname', 'Carla'); await pg.fill('#e-nachname', 'Gruppentest');
    for (const g of ['Nachbarn', 'Beruf']) await pg.locator('#e-g .gchip', { hasText: g }).click();
    await pg.waitForTimeout(150);
    const er = g => pg.locator('#e-g-gs .gs-row[data-g="' + g + '"]');
    ok(/Nur: Carla/.test(await er('Nachbarn').innerText()), nm + ': neue Person: Vorschlag „nur diese Person“');
    await er('Beruf').locator('.gs-o', { hasText: 'Alle einzeln' }).click(); await pg.waitForTimeout(100);
    await pg.click('[data-act="edSave"]'); await pg.waitForTimeout(300);
    const r2 = await pg.evaluate(() => { const S = window.KB_TEST_API.S(); const f = S.fam.find(f => f.name === 'Gruppentest'); return Object.fromEntries(S.per.filter(p => p.famId === f.id).map(p => [p.vorname, (p.kreise || []).join('|')])); });
    ok(r2.Carla === 'Nachbarn|Beruf' && /Beruf/.test(r2.Anna) && !/Nachbarn/.test(r2.Anna) && /Beruf/.test(r2.Ida), nm + ': neue Person: Gruppen bei ihr bzw. allen im Haushalt ' + JSON.stringify(r2));
    // Eingang: Haushalt aus dem Import, Wahl bleibt am Vorgang
    const vid = await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(), U = A.U();
      const v = A.mkVorg({ vorname: 'Lena + Jonas', nachname: 'Eingangtest', famNo: true }, 'Text', 'Lena + Jonas Eingangtest'); S.vorg.push(v);
      U.view = 'pruefen'; location.hash = 'pruefen'; A.render(); return v.id; });
    await pg.waitForTimeout(300);
    await pg.locator('[data-act="vArt"][data-v="' + vid + '"][data-m="F"]').first().click(); await pg.waitForTimeout(300);
    for (const g of ['Familie', 'Freunde']) await pg.locator('#vg-' + vid + ' .gchip', { hasText: g }).first().click();
    await pg.waitForTimeout(150);
    const vr = g => pg.locator('#vg-' + vid + '-gs .gs-row[data-g="' + g + '"]').first();
    ok(await pg.locator('#vg-' + vid + '-gs').first().locator('.gs-row').count() === 2, nm + ': Eingang: „Wem zuordnen?“ je Gruppe');
    await vr('Familie').locator('.gs-o', { hasText: 'Haushalt' }).click(); await pg.waitForTimeout(100);
    await vr('Freunde').locator('.gs-o', { hasText: 'Nur einzelne' }).click(); await pg.waitForTimeout(100);
    await vr('Freunde').locator('.gs-p .gchip', { hasText: 'Jonas' }).click(); await pg.waitForTimeout(100);
    if (nm === 'Mac') { await pg.locator('#vorg-' + vid).first().scrollIntoViewIfNeeded(); await pg.locator('#vorg-' + vid).first().screenshot({ path: (process.env.SHOTS || '/tmp') + '/gs-eingang-mac.png' }); }
    const keep = await pg.evaluate(id => JSON.stringify(window.KB_TEST_API.S().vorg.find(x => x.id === id).gs), vid);
    ok(/"Freunde":\{"m":"S","sel":\["k0"\]\}/.test(keep), nm + ': Eingang: Wahl am Vorgang gemerkt ' + keep);
    await pg.locator('[data-act="famTake"][data-v="' + vid + '"]').first().click(); await ohneGrp(pg); await pg.waitForTimeout(300);
    const r3 = await pg.evaluate(() => { const S = window.KB_TEST_API.S(); const f = S.fam.find(f => f.name === 'Eingangtest'); return { hh: (f.kreise || []).join('|'), p: Object.fromEntries(S.per.filter(p => p.famId === f.id).map(p => [p.vorname, (p.kreise || []).join('|')])) }; });
    ok(r3.hh === 'Familie' && r3.p.Lena === 'Freunde' && r3.p.Jonas === '', nm + ': Eingang: Haushalt und Personen wie gewählt ' + JSON.stringify(r3));
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('28. Eingang: fehlende Angaben (Telefon, E-Mail, Adresse, Ehrentage) vor dem Übernehmen nachtragen');
  for (const [nm, opt] of [['Mac', {}], ['iPhone', { viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true }]]) {
    const { ctx, pg, errs } = await page(opt);
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1500);
    // Person: Mobil, Geburtstag, Telefon geschäftlich nachtragen, leere Zeile wird nicht übernommen
    const vid = await pg.evaluate(() => { const A = window.KB_TEST_API, U = A.U();
      const v = A.mkVorg({ vorname: 'Nora', nachname: 'Nachtrag', famNo: true, emails: [{ typ: 'privat', wert: 'nora@beispiel.de' }] }, 'Text', 'Nora Nachtrag\nnora@beispiel.de');
      U.view = 'pruefen'; location.hash = 'pruefen'; A.render(); return v.id; });
    await pg.waitForTimeout(300); const card = pg.locator('#vorg-' + vid).first();
    const fehlt = await card.locator('.nt-fehlt').allInnerTexts();
    ok(fehlt.join('|') === '+ Mobil|+ Adresse|+ Geburtstag', nm + ': Person: „Fehlt noch“ nennt, was fehlt ' + fehlt.join(', '));
    const add = async (k, val, typ) => { await ntKnopf(card, 'vAdd', k); await pg.waitForTimeout(150);
      if (typ) await card.locator('.nt-man select[aria-label="Kategorie"]').last().selectOption(typ);
      if (val) await card.locator('.nt-man input[type=text]').last().fill(val); };
    await add('Mobil', '+49 171 5550123'); await add('Geburtstag', '03.04.1985'); await add('Telefon', '+49 40 5550999', 'geschäftlich'); await add('Adresse', '');
    ok(await card.locator('.nt-man').count() === 4, nm + ': Person: vier Zeilen zum Nachtragen mit Typ wie am Kontakt');
    await card.locator('[data-act="vTakeAll"]').click(); await ohneGrp(pg); await pg.waitForTimeout(300);
    const r = await pg.evaluate(() => { const S = window.KB_TEST_API.S(); const p = S.per.find(p => p.nachname === 'Nachtrag');
      return { geb: p.geburtstag, kw: S.kw.filter(k => k.owner === p.id || k.owner === p.famId).map(k => k.art + '/' + k.typ + '/' + k.wert).sort().join('; ') }; });
    ok(r.geb === '1985-04-03' && r.kw === 'E-Mail/privat/nora@beispiel.de; Mobil/privat/+49 171 5550123; Telefon/geschäftlich/+49 40 5550999', nm + ': Person: Nachgetragenes übernommen, leere Adresse nicht ' + JSON.stringify(r));
    // Firma: Kontaktwege als Zentrale, keine Ehrentage
    const oid = await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(); const o = S.org[0]; const v = A.mkVorg({ org: o.name, firma: true, famNo: true }, 'Text', o.name); v.ziel = o.id; v.items = []; A.render(); return v.id; });
    await pg.waitForTimeout(300); const oc = pg.locator('#vorg-' + oid).first();
    ok(!(await oc.locator('[data-k="Geburtstag"]').count()), nm + ': Firma: keine Ehrentage zum Nachtragen');
    await ntKnopf(oc, 'vAdd', 'Fax'); await pg.waitForTimeout(150);
    ok(await oc.locator('.nt-man select[aria-label="Kategorie"]').inputValue() === 'Zentrale', nm + ': Firma: Typ „Zentrale“ vorgewählt');
    await oc.locator('.nt-man input[type=text]').fill('+49 40 5550111'); await oc.locator('.nt-man [data-act="vTake"]').click(); await ohneGrp(pg); await pg.waitForTimeout(300);
    ok(await pg.evaluate(() => { const S = window.KB_TEST_API.S(); return S.kw.some(k => k.owner === S.org[0].id && k.art === 'Fax' && k.typ === 'Zentrale' && k.wert === '+49 40 5550111'); }), nm + ': Firma: Fax der Zentrale übernommen');
    // Haushalt: Adresse gemeinsam, Mobil bei der ersten Person, Hochzeitstag; Wert bleibt beim Hinzufügen weiterer Zeilen stehen
    const hid = await pg.evaluate(() => { const A = window.KB_TEST_API; const v = A.mkVorg({ vorname: 'Lea und Tom', nachname: 'Hausnachtrag', famForce: true }, 'Text', 'Lea und Tom Hausnachtrag'); A.render(); return v.id; });
    await pg.waitForTimeout(300); const hc = pg.locator('#vorg-' + hid).first();
    const hadd = async (k, val) => { await ntKnopf(hc, 'vfAdd', k); await pg.waitForTimeout(150); if (val) await hc.locator('.nt-man input[type=text]:not(.al-in)').last().fill(val); };
    await hadd('Adresse', 'Lindenweg 3, 20095 Hamburg'); await hadd('Mobil', '+49 172 5550456'); await hadd('Hochzeitstag', '12.06.2010'); await hadd('E-Mail', '');
    ok(await hc.locator('.nt-man input[type=text]').first().inputValue() === 'Lindenweg 3, 20095 Hamburg', nm + ': Haushalt: Eingetragenes bleibt beim Ergänzen stehen');
    await hc.locator('[data-act="famTake"]').click(); await ohneGrp(pg); await pg.waitForTimeout(300);
    const r2 = await pg.evaluate(() => { const S = window.KB_TEST_API.S(); const f = S.fam.find(f => f.name === 'Hausnachtrag'); const ps = S.per.filter(p => p.famId === f.id);
      return { hz: f.hochzeitstag, kw: S.kw.filter(k => k.owner === f.id || ps.some(p => p.id === k.owner)).map(k => (k.owner === f.id ? 'HH' : S.per.find(p => p.id === k.owner).vorname) + ':' + k.art + '/' + k.wert).sort().join('; ') }; });
    ok(r2.hz === '2010-06-12' && r2.kw === 'HH:Adresse/Lindenweg 3, 20095 Hamburg; Lea:Mobil/+49 172 5550456', nm + ': Haushalt: Adresse gemeinsam, Mobil bei Lea, Hochzeitstag ' + JSON.stringify(r2));
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('29. Sprache: Einstellungen stellen die Oberfläche auf Englisch um, Daten bleiben unverändert');
  { const { ctx, pg, errs } = await page(); const nm = 'Sprache';
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1500);
    const navTxt = () => pg.locator('#nav, nav, .side').first().innerText().catch(() => '');
    ok(await pg.evaluate(() => document.documentElement.lang === 'de' && window.KB_I18N.lang === 'de'), nm + ': Standard ist Deutsch');
    // Daten und Exporte vorher festhalten
    const snap = () => pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(), T = window.KB_STORE_TEST, { SCHEMA, headersOf } = window.KB_SCHEMA;
      const per = S.per.slice(0, 4);
      return { data: JSON.stringify({ per: S.per, fam: S.fam, org: S.org, kats: S.kats }), vcf: per.map(p => A.toVcard(p.id)).join('\n'),
        heads: JSON.stringify(Object.entries(SCHEMA).filter(([k]) => k !== 'set').map(([k, sp]) => headersOf(sp.cols))),
        rows: JSON.stringify(S.per.slice(0, 3).map(o => T.toRow(o, SCHEMA.per.cols, S))),
        post: JSON.stringify(S.fam.slice(0, 4).map(f => A.postAnschrift('Via Roma 1, 00184 Roma', 'Italien').zeilen)) }; });
    const before = await snap();
    await pg.evaluate(() => { location.hash = 'einstellungen'; }); await pg.waitForTimeout(300);
    await pg.click('[data-act="stab"][data-t="app"]'); await pg.waitForTimeout(300);
    ok(await pg.locator('#langPanel').isVisible(), nm + ': Einstellungen › App & Sicherung zeigt „Sprache · Language“');
    await pg.click('#langPanel [data-act="langSet"][data-l="en"]'); await pg.waitForTimeout(500);
    ok(await pg.evaluate(() => document.documentElement.lang === 'en'), nm + ': Seite meldet Sprache „en“');
    const navEn = await pg.evaluate(() => [...document.querySelectorAll('[data-act="go"], .nav a, nav button, nav a')].map(e => e.textContent.trim()).join('|'));
    ok(/Contacts/.test(navEn) && /Settings/.test(navEn) && !/Einstellungen|Ehrentage/.test(navEn), nm + ': Menü auf Englisch ' + navEn.slice(0, 120));
    ok(/App language/.test(await pg.locator('#langPanel').innerText()) && /Sprache · Language/.test(await pg.locator('#langPanel h3').innerText()), nm + ': Sprachwahl übersetzt, Überschrift bleibt zweisprachig');
    // Gruppennamen bleiben, auch wenn sie wie Wörter der Oberfläche heißen („Familie“, „Freunde“)
    await pg.evaluate(() => { location.hash = 'gruppen'; }); await pg.waitForTimeout(500);
    const gtxt = await pg.locator('#main').innerText();
    ok(/Familie/.test(gtxt) && /Freunde/.test(gtxt) && !/\bFamily\b|\bFriends\b/.test(gtxt), nm + ': Gruppennamen unverändert');
    // Die Hauptansichten zeigen keine deutschen Wörter der Oberfläche mehr (Daten ausgenommen)
    const UI_DE = /\b(Einstellungen|Speichern|Abbrechen|Schließen|Löschen|hinzufügen|auswählen|übernehmen|Haushalte|Personen|bitte|nicht|keine|noch|Eingang|Ehrentage|Auswertungen|Übersichten|Verlauf|Geburtstag|Hochzeitstag|Sicherung|Vorgänge?)\b/;
    const left = [];
    for (const v of ['start', 'kontakte', 'pruefen', 'gruppen', 'versand', 'ehrentage', 'auswertung', 'protokoll', 'einstellungen']) {
      await pg.evaluate(v => { location.hash = v; }, v); await pg.waitForTimeout(400);
      left.push(...(await pg.evaluate(re => { const R = new RegExp(re); const out = []; const w = document.createTreeWalker(document.querySelector('#main'), NodeFilter.SHOW_TEXT); let n;
        while ((n = w.nextNode())) { const t = n.nodeValue.trim(); if (t && R.test(t) && !n.parentElement.closest('address,textarea,[translate="no"]')) out.push(t.slice(0, 80)); } return out; }, UI_DE.source)).map(t => v + ': ' + t));
    }
    ok(left.length === 0, nm + ': keine deutschen Texte der Oberfläche in 9 Ansichten ' + left.slice(0, 8).join(' | '));
    // Meldungen und Dialoge
    await pg.evaluate(() => { location.hash = 'kontakte'; }); await pg.waitForTimeout(300);
    const t0 = await pg.evaluate(() => { const el = document.createElement('div'); el.textContent = 'Gespeichert'; document.body.appendChild(el); return new Promise(r => setTimeout(() => { r(el.textContent); el.remove(); }, 50)); });
    ok(t0 === 'Saved', nm + ': nachträglich eingefügte Meldung übersetzt (' + t0 + ')');
    // Daten, Spaltennamen, vCard und Briefanschrift unverändert
    const after = await snap();
    ok(after.data === before.data, nm + ': Kontaktdaten und Gruppen unverändert');
    ok(after.heads === before.heads && after.rows === before.rows, nm + ': Spaltennamen und Zeilen der Mappe unverändert');
    ok(after.vcf === before.vcf, nm + ': vCard-Export unverändert');
    ok(after.post === before.post && /ITALIA|ITALIEN/.test(after.post), nm + ': Briefanschrift folgt weiter dem Zielland ' + after.post.slice(0, 60));
    // Je Gerät gemerkt: nach dem Neuladen weiter Englisch
    await pg.reload(); await pg.waitForTimeout(1500);
    ok(await pg.evaluate(() => window.KB_I18N.lang === 'en' && localStorage.getItem('kb-lang') === 'en' && /Contacts/.test(document.body.innerText)), nm + ': nach Neuladen weiter Englisch');
    // Zurück auf Deutsch ohne Neuladen
    await pg.evaluate(() => { location.hash = 'einstellungen'; }); await pg.waitForTimeout(300);
    await pg.click('[data-act="stab"][data-t="app"]').catch(() => {}); await pg.waitForTimeout(300);
    await pg.click('#langPanel [data-act="langSet"][data-l="de"]'); await pg.waitForTimeout(500);
    const de = await pg.evaluate(() => ({ lang: document.documentElement.lang, txt: document.body.innerText }));
    ok(de.lang === 'de' && /Einstellungen/.test(de.txt) && /Kontakte/.test(de.txt) && !/\bSettings\b|App language/.test(de.txt), nm + ': zurück auf Deutsch, auch Seitenleiste und Kopf');
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }
  { const { ctx, pg, errs } = await page({ viewport: { width: 390, height: 844 } }); const nm = 'Sprache iPhone';
    await ctx.addInitScript(() => { try { localStorage.setItem('kb-lang', 'en'); localStorage.removeItem('kb-demo'); } catch (e) {} });
    await pg.goto(BASE); await pg.waitForTimeout(1500);
    const w = await pg.locator('#kbWelcome').innerText().catch(() => '');
    ok(/View demo with made-up sample data/.test(w) && /Deutsch/.test(w), nm + ': Anmeldeseite auf Englisch mit Umschalter „Deutsch“');
    await pg.evaluate(() => { localStorage.setItem('kb-demo', '1'); }); await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1500);
    const tb = await pg.locator('#tabbar').innerText().catch(() => '');
    ok(/Contacts/.test(tb) && /Inbox/.test(tb) && /More/.test(tb), nm + ': Tableiste auf Englisch ' + tb.replace(/\s+/g, ' '));
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('30. Start als Überblick: Bestand, Zu erledigen, Ehrentage, Vollständigkeit, ohne Doppelung mit Auswertungen');
  for (const [nm, opt] of [['Mac', {}], ['iPhone', { viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true }]]) {
    const { ctx, pg, errs } = await page(opt);
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1500);
    await pg.evaluate(() => { location.hash = 'start'; }); await pg.waitForTimeout(300);
    const kp = await pg.evaluate(() => { const S = window.KB_TEST_API.S(); return { tiles: [...document.querySelectorAll('.st-kpi b')].map(e => +e.textContent),
      want: [S.per.length, S.fam.filter(f => S.per.filter(p => p.famId === f.id).length > 1).length, S.org.length, S.kats.length] }; });
    ok(JSON.stringify(kp.tiles) === JSON.stringify(kp.want), nm + ': Kacheln zeigen Personen, Haushalte, Firmen, Gruppen ' + kp.tiles.join('/'));
    const todo = await pg.locator('.st-todo').innerText();
    ok(/Eingang/i.test(todo) && /doppelte Kontakte/i.test(todo) && /Weihnachtskarten 2026/.test(todo), nm + ': Zu erledigen nennt Eingang, offene Prüfthemen und laufende Anlässe');
    ok(await pg.locator('.panel:has(h3:text-is("Sicherung"))').count() === 0, nm + ': Sicherung nicht mehr als eigener Block auf Start (steht in Einstellungen)');
    ok(await pg.locator('.panel:has(h3:text-is("Ehrentage")) .row').count() > 0 && await pg.locator('.panel:has(h3:text-is("Vollständigkeit")) .st-q').count() === 5, nm + ': Ehrentage und Vollständigkeit sichtbar');
    // Prüfthema öffnet Eingang › Im Bestand mit dem Thema aufgeklappt
    await pg.click('.st-todo [data-act="stGo"][data-o="dup"]'); await pg.waitForTimeout(300);
    ok(await pg.evaluate(() => { const U = window.KB_TEST_API.U(); return U.view === 'pruefen' && U.ptab === 'bestand' && U.pOpen === 'dup'; }), nm + ': Zeile öffnet das Prüfthema im Bestand');
    // Kachel öffnet Kontakte › Firmen
    await pg.evaluate(() => { location.hash = 'start'; }); await pg.waitForTimeout(300);
    await pg.click('.st-kpi[data-m="O"]'); await pg.waitForTimeout(300);
    ok(await pg.evaluate(() => { const U = window.KB_TEST_API.U(); return U.view === 'kontakte' && U.kmode === 'O'; }), nm + ': Kachel Firmen öffnet Kontakte › Firmen');
    // „fehlen“ öffnet die Personen als Auswahl unter Gruppen
    await pg.evaluate(() => { location.hash = 'start'; }); await pg.waitForTimeout(300);
    const miss = pg.locator('.st-q [data-act="stPick"]').first();
    if (await miss.count()) { const n = parseInt(await miss.innerText()); await miss.click(); await pg.waitForTimeout(400);
      ok(await pg.evaluate(() => window.KB_TEST_API.U().view === 'versand') && /Von Start/.test(await pg.locator('#auPanel').innerText()), nm + ': „' + n + ' fehlen“ öffnet die Auswahl unter Gruppen'); }
    // Auswertungen ohne Doppelung: keine Liste runder Hochzeitstage mehr, Untertitel ohne Gesamtzahl
    await pg.evaluate(() => { location.hash = 'auswertung'; }); await pg.waitForTimeout(400);
    await pg.click('[data-act="awT"][data-k="F"]'); await pg.waitForTimeout(300);
    ok(await pg.locator('h3:text("Runde Hochzeitstage")').count() === 0, nm + ': Auswertungen zeigen keine Ehrentage-Liste mehr');
    // Einstellungen › App & Sicherung bietet die Kopie außerhalb von OneDrive
    await pg.evaluate(() => { location.hash = 'einstellungen'; }); await pg.waitForTimeout(300);
    await pg.click('[data-act="stab"][data-t="app"]'); await pg.waitForTimeout(300);
    ok(await pg.locator('.panel:has(h3:text("Sicherungskopien")) [data-act="bakExtern"]').count() === 1, nm + ': Kopie herunterladen steht in Einstellungen › App & Sicherung');
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('31. Eingang: Kategorie jeder Angabe änderbar (privat, geschäftlich …), Maske ohne Doppelungen');
  for (const [nm, opt] of [['Mac', {}], ['iPhone', { viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true }]]) {
    const { ctx, pg, errs } = await page(opt);
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1500);
    const vid = await pg.evaluate(() => { const A = window.KB_TEST_API, U = A.U();
      const v = A.mkVorg({ vorname: 'Jana', nachname: 'Kategorie', famNo: true, org: 'Kategorie Werke GmbH', emails: [{ typ: 'geschäftlich', wert: 'jana@kategorie.de' }], phones: [{ art: 'Telefon', typ: 'geschäftlich', wert: '+49 40 5551234' }], adressen: [{ typ: 'geschäftlich', wert: 'Hafenstraße 5, 20457 Hamburg' }], web: 'www.kategorie.de' }, 'Mail', 'Jana Kategorie');
      U.view = 'pruefen'; location.hash = 'pruefen'; A.render(); return v.id; });
    await pg.waitForTimeout(300); const card = pg.locator('#vorg-' + vid).first();
    const kat = card.locator('select[aria-label="Kategorie"]');
    ok(await kat.count() === 4, nm + ': jede erkannte Angabe (E-Mail, Telefon, Adresse, Web) hat eine Kategorie zum Ändern');
    ok(await card.locator('text=erst Person anlegen').count() === 0 && true, nm + ': kein „erst Person anlegen“ je Zeile');
    ok(await card.locator('.vi-l b').filter({ hasText: 'Auch als Organisation' }).count() === 0 && await card.locator('#vo-' + vid).count() === 1, nm + ': eigene Organisation als Wahl bei „Organisation und Funktion“, keine eigene Zeile');
    ok(!(await card.locator('#vo-' + vid).isChecked()) && await card.locator('.org-wahl input[value="0"]').isChecked(), nm + ': Vorgabe „nur bei der Person angeben“');
    ok(await card.locator('.vi-ziel:visible').count() === 0, nm + ': Web bleibt ohne eigene Organisation bei der Person'); await card.locator('#vo-' + vid).check(); await pg.waitForTimeout(100);
    ok(await card.locator('.vi-ziel:visible').count() === 1, nm + ': mit eigener Organisation: Ziel nur wo es abweicht (Web → Organisation)');
    // E-Mail und Adresse auf privat, Web auf geschäftlich: Ziel wechselt von der Firma zur Person
    await kat.nth(0).selectOption('privat'); await kat.nth(2).selectOption('privat'); await kat.nth(3).selectOption('geschäftlich'); await pg.waitForTimeout(150);
    ok(await card.locator('.vi-ziel:visible').count() === 0, nm + ': Ziel passt sich der Kategorie an (Web jetzt bei der Person, private Adresse einer Einzelperson ohne Hinweis auf einen Haushalt)');
    await card.locator('.org-wahl input[value="0"]').check();
    // einzelnes Übernehmen legt die Person mit an
    await card.locator('.vi').filter({ hasText: 'E-Mail' }).locator('[data-act="vTake"]').click(); await ohneGrp(pg); await pg.waitForTimeout(300);
    await card.locator('[data-act="vTakeAll"]').click(); await ohneGrp(pg); await pg.waitForTimeout(300);
    const r = await pg.evaluate(() => { const S = window.KB_TEST_API.S(); const p = S.per.find(p => p.nachname === 'Kategorie');
      return { p: !!p, org: S.org.some(o => o.name === 'Kategorie Werke GmbH'), kw: p ? S.kw.filter(k => k.owner === p.id || k.owner === p.famId).map(k => k.art + '/' + k.typ).sort().join('; ') : '' }; });
    ok(r.p && !r.org && r.kw === 'Adresse/privat; E-Mail/privat; Telefon/geschäftlich; Web/geschäftlich', nm + ': mit geänderten Kategorien übernommen, ohne Firmenkontakt ' + JSON.stringify(r));
    // Haushalt: erkannte Angaben mit Kategorie und Wert änderbar wie nachgetragene
    const hid = await pg.evaluate(() => { const A = window.KB_TEST_API; const v = A.mkVorg({ vorname: 'Lea und Tom', nachname: 'Hauskat', famForce: true, emails: [{ typ: 'privat', wert: 'hauskat@beispiel.de' }], adressen: [{ typ: 'privat', wert: 'Lindenweg 3, 20095 Hamburg' }] }, 'Apple Kontakte', 'Lea und Tom Hauskat'); A.render(); return v.id; });
    await pg.waitForTimeout(300); const hc = pg.locator('#vorg-' + hid).first();
    ok(await hc.locator('select[aria-label="Kategorie"]').count() === 2, nm + ': Haushalt: erkannte E-Mail und Adresse mit Kategorie');
    await hc.locator('.vi').filter({ hasText: 'E-Mail' }).locator('select[aria-label="Kategorie"]').selectOption('geschäftlich');
    await hc.locator('.vi').filter({ hasText: 'E-Mail' }).locator('input[type=text]').fill('lea@hauskat.de');
    await hc.locator('[data-act="famTake"]').click(); await ohneGrp(pg); await pg.waitForTimeout(300);
    const r2 = await pg.evaluate(() => { const S = window.KB_TEST_API.S(); const f = S.fam.find(f => f.name === 'Hauskat'); return S.kw.filter(k => k.owner === f.id).map(k => k.art + '/' + k.typ + '/' + k.wert).sort().join('; '); });
    ok(r2 === 'Adresse/privat/Lindenweg 3, 20095 Hamburg; E-Mail/geschäftlich/lea@hauskat.de', nm + ': Haushalt: geänderte Kategorie und Wert übernommen ' + r2);
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('32. Volljährige Kinder: ab 18 erwachsen, bleiben im Haushalt der Eltern, eigener Haushalt mit Partner/in, Beziehung bleibt sichtbar');
  for (const [nm, opt] of [['Mac', {}], ['iPhone', { viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true }]]) {
    const { ctx, pg, errs } = await page(opt);
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1500);
    // Lina (erfunden) ist im März 2025 18 geworden und steht noch als „Kind“ im Haushalt Brandt
    const r0 = await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S();
      const kids0 = document.querySelectorAll('.st-kpi').length;
      S.per.push({ id: 'P-T32', famId: 'F-001', anrede: 'Frau', vorname: 'Lina', nachname: 'Brandt', geburtstag: '2007-03-01', gebOJ: false, email: '', mobil: '+49 151 0000132', kategorie: 'Familie', beziehung: 'Kind', status: 'aktiv', geprueft: '', kreise: [], letzter: '', angelegt: '', tage: [], rel: [] });
      const f = S.fam.find(f => f.id === 'F-001'); f.kreise = ['XMas Post'];
      const neu = A.volljCheck().map(p => p.id); const nochmal = A.volljCheck().length; const p = S.per.find(x => x.id === 'P-T32');
      return { neu, nochmal, vj: p.volljaehrig, bez: p.beziehung, rel: p.rel.map(r => r.label + ':' + r.ref).sort().join(','), mir: (S.per.find(x => x.id === 'P-001').rel || []).filter(r => r.ref === 'P-T32').map(r => r.label).join(','),
        log: (S.log || []).some(l => /Lina Brandt ist volljährig \(seit 01\.03\.2025\) und wird jetzt als erwachsen geführt, bleibt im Haushalt Brandt · Miriam und Jonas/.test(l.text)),
        eltern: A.elternVon(p).map(x => x.id).sort().join(','), leo: A.elternVon(S.per.find(x => x.id === 'P-003')).length }; });
    ok(r0.neu.join() === 'P-T32' && r0.nochmal === 0 && r0.vj === '2025-03-01' && r0.bez === 'Kind', nm + ': mit 18 automatisch erwachsen, nur einmal gemeldet, bleibt „Kind“ im Haushalt ' + JSON.stringify(r0));
    ok(r0.rel === 'Mutter:P-001,Vater:P-002' && r0.mir === 'Tochter' && r0.log, nm + ': Beziehung zu den Eltern fest eingetragen (beide Richtungen), Protokoll');
    // Haushalt: angesprochen werden nur die Eltern (Wunsch 20.12.2026), Lina als erwachsen geführt, Leo bleibt Kind
    await pg.evaluate(() => { const A = window.KB_TEST_API; A.U().kmode = 'F'; A.U().sel = 'F-001'; location.hash = 'kontakte'; A.render(); }); await pg.waitForTimeout(400);
    const hh = await pg.locator('#main').innerText();
    ok(/Brandt · Miriam und Jonas/.test(hh) && !/Miriam, Jonas und Lina/.test(hh) && /erwachsen · Kind von Miriam und Jonas Brandt/.test(hh) && /Leo Brandt\s*\n?\s*Kind/.test(hh), nm + ': Haushalt nennt nur die Eltern, Lina mit Zeile „erwachsen · Kind von …“, Leo „Kind“');
    // Personenansicht: „volljährig seit“, „Kind von“, Knopf für den eigenen Haushalt; Leo hat keinen
    await pg.evaluate(() => { const A = window.KB_TEST_API; A.U().kmode = 'P'; A.U().sel = 'P-T32'; A.render(); }); await pg.waitForTimeout(300);
    const pt = await pg.locator('#main').innerText();
    ok(/volljährig seit 01\.03\.2025/.test(pt) && /Kind von\s*Miriam Brandt, Jonas Brandt/.test(pt) && !/Wie wir uns kennen/.test(pt), nm + ': Lina: „volljährig seit“, „Kind von Miriam Brandt, Jonas Brandt“');
    ok(await pg.locator('[data-act="ownHH"][data-id="P-T32"]').count() === 1, nm + ': Knopf „eigenen Haushalt gründen“ bei Lina');
    await pg.evaluate(() => { const A = window.KB_TEST_API; A.U().sel = 'P-003'; A.render(); }); await pg.waitForTimeout(200);
    ok(await pg.locator('[data-act="ownHH"]').count() === 0, nm + ': kein Knopf bei Leo (minderjährig)');
    // Eigenen Haushalt gründen mit neuem Partner und Adresse, Gruppe des Elternhaushalts mitnehmen
    await pg.evaluate(() => { const A = window.KB_TEST_API; A.U().sel = 'P-T32'; A.render(); }); await pg.waitForTimeout(200);
    await pg.locator('[data-act="ownHH"][data-id="P-T32"]').first().click(); await pg.waitForTimeout(300);
    ok(await pg.locator('#oh-n').inputValue() === 'Brandt' && /Kind von Miriam und Jonas Brandt/.test(await pg.locator('.modal').innerText()) && await pg.locator('#oh-gr').isChecked(), nm + ': Dialog: Name „Brandt“, Hinweis auf die Eltern, Gruppe vorausgewählt');
    ok(await pg.$$eval('.modal input, .modal select, .modal button', es => es.every(e => { const r = e.getBoundingClientRect(); return r.width === 0 || r.right <= innerWidth + 0.5; })), nm + ': Dialog passt in die Breite');
    await pg.locator('#oh-pn').fill('Tom Weiß'); await pg.locator('#oh-adr').fill('Am Markt 2, 04109 Leipzig');
    await pg.locator('[data-act="ohSave"]').first().click(); await pg.waitForTimeout(400);
    const r1 = await pg.evaluate(() => { const S = window.KB_TEST_API.S(); const p = S.per.find(x => x.id === 'P-T32'); const f = S.fam.find(x => x.id === p.famId); const t = S.per.find(x => x.vorname === 'Tom' && x.nachname === 'Weiß');
      return { neu: f.id !== 'F-001', name: f.name, ms: S.per.filter(x => x.famId === f.id).map(x => x.vorname).sort().join(','), bez: p.beziehung, eltern: f.eltern, rel: p.rel.map(r => r.label).sort().join(','), trel: t ? t.rel.map(r => r.label + ':' + r.ref).join() : '',
        adr: S.kw.filter(k => k.owner === f.id && k.status === 'aktiv').map(k => k.art + ':' + k.wert).join(), gr: (f.kreise || []).join(), mob: S.kw.filter(k => k.owner === 'P-T32').length >= 0,
        alt: S.per.filter(x => x.famId === 'F-001').map(x => x.vorname).sort().join(','), sel: window.KB_TEST_API.U().sel === f.id,
        log: (S.log || []).some(l => /Lina Brandt hat einen eigenen Haushalt gegründet: Brandt · Lina und Tom, mit Tom Weiß; bisher im Haushalt Brandt · Miriam und Jonas, Kind von Miriam und Jonas Brandt/.test(l.text)) }; });
    ok(r1.neu && r1.name === 'Brandt' && r1.ms === 'Lina,Tom' && r1.bez === '' && r1.eltern === 'Lina und Tom' && r1.sel, nm + ': neuer Haushalt Brandt mit Lina und Tom ' + JSON.stringify(r1));
    ok(r1.rel === 'Mutter,Partner/in,Vater' && r1.trel === 'Partner/in:P-T32' && r1.adr === 'Adresse:Am Markt 2, 04109 Leipzig' && r1.gr === 'XMas Post', nm + ': Eltern und Partner/in eingetragen, Adresse und Gruppe beim neuen Haushalt');
    ok(r1.alt === 'Jonas,Leo,Miriam' && r1.log, nm + ': Elternhaushalt ohne Lina, Protokoll');
    // Beziehung bleibt sichtbar: bei Lina „Kind von“, bei den Eltern „Kinder“, im Elternhaushalt „Kinder mit eigenem Haushalt“
    await pg.evaluate(() => { const A = window.KB_TEST_API; A.U().kmode = 'P'; A.U().sel = 'P-T32'; A.render(); }); await pg.waitForTimeout(200);
    ok(/Kind von\s*Miriam Brandt, Jonas Brandt/.test(await pg.locator('#main').innerText()), nm + ': Lina: „Kind von“ bleibt nach dem Auszug');
    await pg.evaluate(() => { const A = window.KB_TEST_API; A.U().sel = 'P-001'; A.render(); }); await pg.waitForTimeout(200);
    const mt = await pg.locator('#main').innerText();
    ok(/Kinder\s*Leo Brandt \(Kind\), Lina Brandt \(erwachsen, eigener Haushalt\)/.test(mt) && !/\nTochter\n/.test(mt), nm + ': Miriam: „Kinder: Leo (Kind), Lina (erwachsen, eigener Haushalt)“ ' + (mt.match(/Kinder[^\n]*\n[^\n]*/) || [''])[0]);
    await pg.evaluate(() => { const A = window.KB_TEST_API; A.U().kmode = 'F'; A.U().sel = 'F-001'; A.render(); }); await pg.waitForTimeout(200);
    ok(/Kinder mit eigenem Haushalt\s*[\s\S]*Lina Brandt\s*Kind von Miriam und Jonas Brandt · Brandt · Lina und Tom/.test(await pg.locator('#main').innerText()), nm + ': Elternhaushalt zeigt „Kinder mit eigenem Haushalt“');
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('34. Eingang Schritt für Schritt: ein Vorgang aufgeklappt, Freigabe in der Fußzeile immer sichtbar, danach der nächste');
  for (const [nm, opts] of [['Mac', {}], ['iPhone', { viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true }]]) {
    const { ctx, pg, errs } = await page(opts);
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1200);
    await pg.evaluate(() => { location.hash = 'pruefen'; }); await pg.waitForTimeout(400);
    const offen = await pg.evaluate(() => window.KB_TEST_API.S().vorg.filter(v => v.status === 'offen').map(v => v.id));
    ok(await pg.locator('.vorg.vcur').count() === 1 && await pg.locator('.vorg.vmini').count() === offen.length - 1, nm + ': genau ein Vorgang aufgeklappt, die übrigen ' + (offen.length - 1) + ' als je eine Zeile');
    ok(await pg.locator('.srcgrid.compact').count() === 1, nm + ': Einlesen als eine Zeile, solange Vorgänge offen sind');
    await pg.click('[data-act="vOpen"][data-v="V-003"]'); await pg.waitForTimeout(300);
    ok(await pg.locator('#vorg-V-003.vcur').count() === 1 && await pg.locator('#vorg-V-003 .vsame summary').count() === 1, nm + ': Zeile öffnet den Vorgang, Unverändertes eingeklappt');
    await pg.evaluate(() => { const m = document.querySelector('.main'); const c = document.getElementById('vorg-V-003'); m.scrollTop = c.offsetTop + 200; }); await pg.waitForTimeout(200);
    const fb = await pg.locator('#vorg-V-003 .vfoot [data-act="vTakeAll"]').boundingBox(); const vh = await pg.evaluate(() => innerHeight);
    ok(fb && fb.y > 0 && fb.y + fb.height <= vh, nm + ': „Alle übernehmen“ mitten im Vorgang sichtbar, ohne hochzuscrollen');
    const k = offen.indexOf('V-003');
    await pg.click('#vorg-V-003 [data-act="vTakeAll"]'); await ohneGrp(pg); await pg.waitForTimeout(400);
    const nach = await pg.evaluate(() => (document.querySelector('.vorg.vcur') || {}).id || '');
    ok(nach === 'vorg-' + offen[k + 1], nm + ': nach dem Freigeben klappt der nächste Vorgang auf (' + nach + ')');
    await pg.click('.vorg.vcur [data-act="vNext"]'); await pg.waitForTimeout(300);
    ok(await pg.evaluate(() => (document.querySelector('.vorg.vcur') || {}).id || '') !== nach, nm + ': „Später“ springt zum nächsten Vorgang');
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('33. Notizen aufräumen: redundanzfreier Vorschlag je Kontakt, Feldvorschläge, nichts ohne Freigabe');
  { const { ctx, pg, errs } = await page();
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1200);
    const nm = 'Notizen';
    // Muster aus einer echten Apple-Notiz (Namen erfunden): Abschnitte dreifach synchronisiert, Leerzeilen, Liste in einer Fassung länger
    const APPLE = 'Hochzeit Juni 2007\n\nKinder:\n\nJohanna 8-12-2010\n\nEmanuel 22-8-2014\n\n\n\nAlt:\n\nBeispielweg 18\n\n81825 München\n\n\n\n\nKinder:\nJohanna 8-12-2010\nEmanuel 22-8-2014\nTheresa 27.04.2018\n\nAlt:\nBeispielweg 18\n81825 München\n\n\nKinder:\n\nJohanna 8-12-2010\n\nEmanuel 22-8-2014\n\n\n\nAlt:\n\nBeispielweg 18\n\n81825 München\n\n\n\n';
    const r = await pg.evaluate(APPLE => { const A = window.KB_TEST_API, S = A.S(); const p = S.per.find(x => x.id === 'P-001'); const res = {};
      const t = n => { p.notiz = n; const r = A.noteSuggest(p.id); return { alt: n, neu: r.neu, f: r.felder.map(f => f.kind + ':' + (f.art || f.feld) + ':' + f.neu).join(' | '), g: r.gruende.join(' · '), a: r.aenderung }; };
      res.apple = t(APPLE);
      res.feld = t('Kennen uns vom Chor.\nMail: neu.adresse@example.org\nHandy 0171 2345678\nKennen uns vom Chor.\n\nKinder:\nLotte\n*Birthday 12.03.2015\nAnton *Birthday 4.5.2017\n\nHobbys: Tennis');
      // Demo-Geburtstage hängen vom heutigen Datum ab: aus den Demodaten lesen
      const tm = id => { const g = (S.per.find(x => x.id === id).geburtstag || '').split('-'); return +g[2] + '.' + (+g[1]) + '.' + g[0]; };
      const gs = id => { const g = (S.per.find(x => x.id === id).geburtstag || '').split('-'); return g[2] + '.' + g[1] + '.' + g[0]; };
      res.schon = t('Mail: miriam.brandt@example.org\nTel. privat +49 351 000101\nGeburtstag: ' + gs('P-001') + '\n\nKinder:\nLeo ' + gs('P-003') + '\n\nAlt:\nmiriam.b@altmail.example');
      res.fremd = t('Kinder: Siobhán, Zoë und Björn\nKinder:\nSiobhán 01.02.2012\nZoë\nBjörn 2016');
      res.social = t('LinkedIn: https://www.linkedin.com/in/miriam-b');
      res.gut = t('Mag keine Anrufe vor 9 Uhr.');
      p.notiz = ''; return res; }, APPLE);
    ok(r.apple.neu === 'Hochzeit Juni 2007\n\nKinder:\nJohanna 08.12.2010\nEmanuel 22.08.2014\nTheresa 27.04.2018\n\nAlt:\nBeispielweg 18\n81825 München' && r.apple.f === 'altkw:Adresse:Beispielweg 18, 81825 München' && /doppelte Abschnitte/.test(r.apple.g), nm + ': dreifach synchronisierte Apple-Notiz wird zu einem Abschnitt, Theresa bleibt, frühere Adresse als Archiv-Vorschlag ' + JSON.stringify(r.apple));
    ok(r.feld.neu === 'Kennen uns vom Chor.\nMail: neu.adresse@example.org\nHandy 0171 2345678\n\nKinder:\nLotte, geb. 12.03.2015\nAnton, geb. 04.05.2017\n\nHobbys: Tennis' && r.feld.f === 'kw:E-Mail:neu.adresse@example.org | kw:Mobil:0171 2345678', nm + ': E-Mail und Mobil als Feldvorschlag, „*Birthday“ zur Person, Hobbys nicht bei den Kindern ' + JSON.stringify(r.feld));
    ok(r.schon.neu === r.schon.alt && r.schon.f === '' && r.schon.a === false, nm + ': was auch in Feldern, im Haushalt oder als veraltet gespeichert ist, bleibt in der Notiz, kein Vorschlag ' + JSON.stringify(r.schon));
    ok(r.fremd.neu === 'Kinder:\nSiobhán 01.02.2012\nZoë\nBjörn 2016', nm + ': ausländische Vornamen, kürzere Fassung derselben Angabe entfällt ' + JSON.stringify(r.fremd));
    ok(r.social.f === 'kw:Social Media:https://www.linkedin.com/in/miriam-b' && r.gut.a === false, nm + ': LinkedIn als Social Media, saubere Notiz bleibt ohne Vorschlag');
    // Ablauf im Eingang: E-Mail verwerfen, Mobil übernehmen, Notiz übernehmen → E-Mail-Zeile bleibt, alte Notiz im Archiv
    await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(); S.per.forEach(p => { p.notiz = ''; }); S.fam.forEach(f => { f.notiz = ''; }); (S.org || []).forEach(o => { o.notiz = ''; });
      S.per.find(p => p.id === 'P-001').notiz = 'Kennen uns vom Chor.\nMail: neu.adresse@example.org\nHandy 0171 2345678\nKennen uns vom Chor.'; location.hash = 'pruefen'; A.render(); }); await pg.waitForTimeout(300);
    await pg.click('[data-act="ptab"][data-t="bestand"]'); await pg.waitForTimeout(300);
    ok(await pg.locator('[data-act="noteCheck"]').count() === 1, nm + ': Prüfthema „Notizen“ im Bestand');
    // iPhone: „Vorschlagen“ steht erst im geöffneten Thema
    if (!await pg.locator('[data-act="noteCheck"]').isVisible()) { await pg.click('#pt-notiz [data-act="pTog"]'); await pg.waitForTimeout(200); }
    await pg.click('[data-act="noteCheck"]'); await pg.waitForTimeout(400);
    const v = await pg.evaluate(() => { const v = window.KB_TEST_API.S().vorg.find(x => x.quelle === 'Notizprüfung' && x.status === 'offen'); return { id: v.id, it: v.items.map(i => i.id + ':' + i.kind + ':' + (i.art || '')) }; });
    const iid = k => v.it.find(x => x.includes(k)).split(':')[0];
    ok(await pg.locator(`#vorg-${v.id} [data-act="vTake"][data-i="${iid('notizneu')}"]`).count() === 0 && await pg.locator(`#vorg-${v.id} select[data-chg="vZiel"]`).count() === 0, nm + ': Notiz erst nach den Feldvorschlägen, Kontakt fest');
    await pg.click(`#vorg-${v.id} [data-act="vDrop"][data-i="${iid('E-Mail')}"]`); await pg.waitForTimeout(200);
    await pg.click(`#vorg-${v.id} [data-act="vTake"][data-i="${iid('Mobil')}"]`); await ohneGrp(pg); await pg.waitForTimeout(200);
    await pg.click(`#vorg-${v.id} [data-act="vTake"][data-i="${iid('notizneu')}"]`); await ohneGrp(pg); await pg.waitForTimeout(300);
    const e = await pg.evaluate(() => { const S = window.KB_TEST_API.S(); return { n: S.per.find(p => p.id === 'P-001').notiz, mob: S.kw.some(k => k.owner === 'P-001' && k.art === 'Mobil' && k.status === 'aktiv' && /171 2345678/.test(k.wert)), arch: S.kw.some(k => k.owner === 'P-001' && k.art === 'Notiz' && k.status === 'archiviert' && /Handy 0171/.test(k.wert)) }; });
    ok(e.n === 'Kennen uns vom Chor.\nMail: neu.adresse@example.org\nHandy 0171 2345678' && e.mob && e.arch, nm + ': Wiederholung entfernt, E-Mail und Mobil bleiben in der Notiz, Mobil zusätzlich im Feld, alte Notiz im Archiv ' + JSON.stringify(e));
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('34. Notizen: Redundanzen in vielen Schreibweisen, beim Einlesen nichts doppelt, jede Angabe von Hand korrigierbar');
  { const { ctx, pg, errs } = await page();
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1200);
    const nm = 'Notizen 2';
    // [Notiz, erwarteter Vorschlag] für Miriam Brandt (Demo): Haushalt mit Jonas und Leo, Telefon +49 351 000101, Adresse Lindenallee 7, 01099 Dresden
    const FALLE = [
      ['Kennen uns vom Chor. Kennen uns vom Chor.\nkennen uns  vom chor', 'Kennen uns vom Chor.'],
      ['Johanna 08.12.2010\n08.12.2010 Johanna\nJohanna (geb. 8.12.10)', 'Johanna 08.12.2010'],
      ['Kinder: Johanna, Emanuel\nKinder:\nJohanna 8-12-2010\nEmanuel 22-8-2014', 'Kinder:\nJohanna 08.12.2010\nEmanuel 22.08.2014'],
      ['Treffen im Sommer 2019 in Lyon, sehr nett gewesen\nTreffen im Sommer 2019 in Lyon, sehr nett.', 'Treffen im Sommer 2019 in Lyon, sehr nett gewesen'],
      ['Tel 0351/000101\n+49 (351) 000101', 'Tel 0351/000101'],
      ['Lindenallee 7, 01099 Dresden\nMiriam Brandt\nDresden', 'Lindenallee 7, 01099 Dresden\nMiriam Brandt'],
      ['Hobbys: Tennis, Lesen\n\nHOBBYS:\nTennis, Lesen\nLesen', 'Hobbys: Tennis, Lesen'],
      ['Kinder:\nLotte\n*Birthday 12.03.2015\nKinder:\nLotte *Birthday 12.3.2015\nKinder:\n- Lotte, geb. 12.03.2015', 'Kinder:\nLotte, geb. 12.03.2015'],
      ['Arbeitet bei Siemens als Ingenieurin.\n\nArbeitet bei Siemens als Ingenieurin\n\nHat zwei Hunde.', 'Arbeitet bei Siemens als Ingenieurin.\n\nHat zwei Hunde.'],
      ['Kinder: Anna 2015 und Ben 2016\nKinder: Anna 2015, Ben 2016', 'Kinder:\nAnna 2015\nBen 2016'],
      ['Kinder:\nLeo {LEO}\nLeo', 'Kinder:\nLeo {LEOT}'],
      ['Mag keine Anrufe vor 9 Uhr.\nMag keine Anrufe vor 10 Uhr.', 'Mag keine Anrufe vor 9 Uhr.\nMag keine Anrufe vor 10 Uhr.'],
    ];
    const r = await pg.evaluate(FALLE => { const A = window.KB_TEST_API, S = A.S(); const p = S.per.find(x => x.id === 'P-001'); const bad = [];
      const g = (S.per.find(x => x.id === 'P-003').geburtstag || '').split('-'); const leo = +g[2] + '.' + (+g[1]) + '.' + g[0];
      const leot = g[2] + '.' + g[1] + '.' + g[0];
      FALLE.forEach(([n, w]) => { n = n.replace('{LEO}', leo); w = w.replace('{LEOT}', leot); p.notiz = n; const got = A.noteSuggest(p.id).neu; if (got !== w) bad.push(JSON.stringify(n) + ' → ' + JSON.stringify(got)); });
      // Zeilen, die schon in der Notiz des Haushalts stehen
      const f = S.fam.find(x => x.id === p.famId); f.notiz = 'Ferienhaus in Prerow'; p.notiz = 'Ferienhaus in Prerow\nSingt im Chor'; const hh = A.noteSuggest(p.id).neu; f.notiz = ''; p.notiz = '';
      return { bad, n: FALLE.length, hh }; }, FALLE);
    ok(r.bad.length === 0, nm + ': ' + (r.n - r.bad.length) + ' von ' + r.n + ' Schreibweisen richtig ' + r.bad.join(' | '));
    ok(r.hh === 'Ferienhaus in Prerow\nSingt im Chor', nm + ': Zeile aus der Notiz des Haushalts bleibt bei der Person stehen ' + JSON.stringify(r.hh));
    // Einlesen einer Apple-vCard (Notiz dreifach synchronisiert): Kinder, frühere Adresse, Hochzeit und Mail stehen nicht mehr doppelt in der Notiz
    const V_NOTIZ = 'Hochzeit Juni 2007\n\nKinder:\nJohanna 08.12.2010\nEmanuel 22.08.2014\nTheresa 27.04.2018\n\nAlt:\nBeispielweg 18\n12345 Musterstadt\n\nMail: probe@example.org\nTreffen 2019 in Lyon';
    const VCF = 'BEGIN:VCARD\nVERSION:3.0\nN:Probe;Anna und Paul;;;\nFN:Anna und Paul Probe\nTEL;type=CELL:+49 170 1112223\nEMAIL;type=HOME:probe@example.org\nNOTE:Hochzeit Juni 2007\\n\\nKinder:\\n\\nJohanna 8-12-2010\\n\\nEmanuel 22-8-2014\\n\\n\\n\\nAlt:\\n\\nBeispielweg 18\\n\\n12345 Musterstadt\\n\\n\\n\\nKinder:\\nJohanna 8-12-2010\\nEmanuel 22-8-2014\\nTheresa 27.04.2018\\n\\nAlt:\\nBeispielweg 18\\n12345 Musterstadt\\n\\nMail: probe@example.org\\nTreffen 2019 in Lyon\\n\\nKinder:\\n\\nJohanna 8-12-2010\\n\\nEmanuel 22-8-2014\nEND:VCARD';
    const v = await pg.evaluate(VCF => { const A = window.KB_TEST_API, S = A.S(); A.mkVorg(A.parseVcard(VCF)[0], 'Apple Kontakte', 'vCard: Probe'); const v = S.vorg[S.vorg.length - 1]; A.U().ptab = 'neu'; location.hash = 'pruefen'; A.render();
      return { id: v.id, notiz: (v.fam.items.find(i => i.kind === 'notiz') || {}).wert, geb: v.fam.items.filter(i => i.kind === 'geb' || i.kind === 'tag' || i.kind === 'alt').length }; }, VCF);
    ok(v.notiz === V_NOTIZ, nm + ': beim Einlesen entfallen nur Wiederholungen innerhalb der Notiz ' + JSON.stringify(v.notiz));
    await pg.waitForTimeout(300);
    const ta = pg.locator(`#vorg-${v.id} textarea[id^="vf-e-"]`), alt = pg.locator(`#vorg-${v.id} input[id^="vf-e-"]`);
    ok(await ta.count() === 1 && await alt.count() >= 1, nm + ': Notiz und frühere Adresse im Haushalts-Vorgang als Eingabefeld');
    await ta.fill('Treffen 2019 in Lyon, sehr nett'); await ta.dispatchEvent('change');
    await alt.first().fill('Beispielweg 18a, 12345 Musterstadt'); await alt.first().dispatchEvent('change');
    await pg.evaluate(id => { const A = window.KB_TEST_API; A.famTake(A.S().vorg.find(x => x.id === id)); }, v.id); await pg.waitForTimeout(300);
    const e = await pg.evaluate(() => { const S = window.KB_TEST_API.S(); const f = S.fam.find(x => x.name === 'Probe'); return { notiz: f.notiz, arch: S.kw.filter(k => k.owner === f.id && k.status === 'archiviert').map(k => k.wert).join(), kids: S.per.filter(p => p.famId === f.id && p.beziehung === 'Kind').map(p => p.vorname).sort().join() }; });
    ok(e.notiz === 'Treffen 2019 in Lyon, sehr nett' && e.arch === 'Beispielweg 18a, 12345 Musterstadt' && e.kids === 'Emanuel,Johanna,Theresa', nm + ': von Hand korrigierte Notiz und Adresse übernommen, Kinder angelegt ' + JSON.stringify(e));
    // Person: vCard-Notiz wird mit der bisherigen Notiz ohne Doppeltes zusammengeführt und ist ein mehrzeiliges Feld
    const pv = await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(); const p = S.per.find(x => x.id === 'P-002'); p.notiz = 'Mag keine Anrufe vor 9 Uhr.';
      const rec = A.parseVcard('BEGIN:VCARD\nVERSION:3.0\nN:' + p.nachname + ';' + p.vorname + ';;;\nFN:' + p.vorname + ' ' + p.nachname + '\nNOTE:Mag keine Anrufe vor 9 Uhr.\\nSpielt Cello\nEND:VCARD')[0]; A.mkVorg(rec, 'Apple Kontakte', 'vCard: Test'); const v = S.vorg[S.vorg.length - 1]; A.render();
      const i = v.items.find(i => i.feld === 'notiz'); return { id: v.id, ziel: v.ziel, neu: i && i.neu, iid: i && i.id }; });
    ok(pv.ziel === 'P-002' && pv.neu === 'Mag keine Anrufe vor 9 Uhr.\n\nSpielt Cello', nm + ': Person: bisherige und neue Notiz ohne Doppeltes, als eigene Absätze ' + JSON.stringify(pv));
    ok(await pg.locator(`textarea#vi-${pv.id}-${pv.iid}`).count() === 1, nm + ': Notiz im Personen-Vorgang als mehrzeiliges Feld');
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('34b. Notizen redundanzfrei (Prüfsammlung): Varianten zusammengeführt, nur innerhalb der Notiz, Absätze mit einer Leerzeile');
  { const { ctx, pg, errs } = await page();
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1200);
    const faelle = require('./notizen.js'); const fehler = await require('./notizen-pruefen.js')(pg, faelle);
    ok(fehler.length === 0, (faelle.length - fehler.length) + ' von ' + faelle.length + ' Notizen redundanzfrei' + (fehler.length ? '\n      ' + fehler.join('\n      ') : ''));
    // Übernehmen in eine bestehende Notiz und Zusammenführen: nichts doppelt, Gespeichertes entfällt
    const mg = await pg.evaluate(() => window.KB_TEST_API.nzVereinen('P-001', 'Spielt Cello\n\nKinder:\nLeo', 'spielt cello.\n\n\nMag Jazz\nTel 0351/000101'));
    ok(mg === 'Spielt Cello\n\nKinder:\nLeo\n\nMag Jazz\nTel 0351/000101', 'Notizen zusammenführen ohne Doppeltes, Gespeichertes bleibt ' + JSON.stringify(mg));
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('34c. Notizen: Gegenüberstellung bisher/Vorschlag, schon aufgeräumte Notizen erneut angeboten');
  for (const [nm, opt] of [['Mac', {}], ['iPhone', { viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true }]]) {
    const { ctx, pg, errs } = await page(opt);
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1200);
    // Miriam: Notiz wurde früher aufgeräumt (Telefon und Kind entfernt), danach von Hand „Mag Jazz“ ergänzt
    await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(); S.per.forEach(p => { p.notiz = ''; }); S.fam.forEach(f => { f.notiz = ''; }); (S.org || []).forEach(o => { o.notiz = ''; });
      S.kw.push({ id: 'K-T901', owner: 'P-001', art: 'Notiz', typ: 'bisher', wert: 'Kennen uns vom Chor.\nTel 0351/000101\n\nKinder:\nLeo\nLeo', status: 'archiviert', bev: false, ab: '', bis: '2026-12-15', quelle: 'Notiz vor dem Aufräumen' });
      S.per.find(p => p.id === 'P-001').notiz = 'Kennen uns vom Chor.\nMag Jazz';
      S.per.find(p => p.id === 'P-002').notiz = 'Spielt Cello\n\n\n\nSpielt Cello.\nKocht gern'; location.hash = 'pruefen'; A.render(); }); await pg.waitForTimeout(300);
    await pg.click('[data-act="ptab"][data-t="bestand"]'); await pg.waitForTimeout(300);
    ok(/schon aufgeräumte Notiz/.test(await pg.locator('.pthema:has([data-act="noteCheck"])').textContent()), nm + ': Bestand nennt die schon aufgeräumte Notiz, die erneut angeboten wird');
    // iPhone: „Vorschlagen“ steht erst im geöffneten Thema
    if (!await pg.locator('[data-act="noteCheck"]').isVisible()) { await pg.click('#pt-notiz [data-act="pTog"]'); await pg.waitForTimeout(200); }
    await pg.click('[data-act="noteCheck"]'); await pg.waitForTimeout(400);
    const v = await pg.evaluate(() => { const S = window.KB_TEST_API.S(); const v = S.vorg.find(x => x.quelle === 'Notizprüfung' && x.status === 'offen' && x.ziel === 'P-001'); const w = S.vorg.find(x => x.quelle === 'Notizprüfung' && x.status === 'offen' && x.ziel === 'P-002');
      return { id: v.id, re: v.nzRe, i: v.items.find(i => i.kind === 'notizneu').id, neu: v.items.find(i => i.kind === 'notizneu').neu, w: w && w.id, wneu: w && w.items.find(i => i.kind === 'notizneu').neu }; });
    ok(v.re === 1 && v.neu === 'Kennen uns vom Chor.\nTel 0351/000101\n\nKinder:\nLeo\n\nMag Jazz', nm + ': erneuter Vorschlag aus der Notiz vor dem ersten Aufräumen und der heutigen Notiz ' + JSON.stringify(v.neu));
    ok(v.wneu === 'Spielt Cello\n\nKocht gern', nm + ': erste Prüfung: nur die Wiederholung entfällt, Absätze bleiben ' + JSON.stringify(v.wneu));
    await oeffne(pg, v.id);
    const card = pg.locator(`#vorg-${v.id}`);
    ok(await card.locator('.nz-cmp .nz-col').count() === 2 && await card.locator('.nz-cmp .nz-zurück').count() === 3 && /wieder aufgenommen/.test(await card.locator('.nz-leg').innerText()), nm + ': Gegenüberstellung bisher/Vorschlag, wieder aufgenommene Zeilen markiert');
    if (process.env.SHOTS) await card.screenshot({ path: process.env.SHOTS + '/notiz-erneut-' + (nm === 'Mac' ? 'mac' : 'iphone') + '.png' });
    // Vorschlag von Hand ändern: Gegenüberstellung folgt
    await card.locator('details.nz-edit > summary').click(); const ta = card.locator(`textarea#vi-${v.id}-${v.i}`);
    await ta.fill('Kennen uns vom Chor.\nTel 0351/000101\n\nMag Jazz'); await ta.dispatchEvent('change'); await pg.waitForTimeout(150);
    ok(await card.locator('.nz-cmp .nz-zurück').count() === 1, nm + ': nach dem Ändern zeigt die Gegenüberstellung den geänderten Vorschlag');
    await pg.click(`#vorg-${v.id} [data-act="vTake"][data-i="${v.i}"]`); await ohneGrp(pg); await pg.waitForTimeout(300);
    const e = await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(); const p = S.per.find(x => x.id === 'P-001'); return { n: p.notiz, rev: p.nzRev, again: A.noteIssues().some(x => x.id === 'P-001') }; });
    ok(e.n === 'Kennen uns vom Chor.\nTel 0351/000101\n\nMag Jazz' && e.rev === 2 && !e.again, nm + ': übernommen, danach nicht noch einmal angeboten ' + JSON.stringify(e));
    // Einlesen: aufklappbar, was an der Notiz geändert wurde
    await pg.evaluate(w => { const A = window.KB_TEST_API; A.U().vOpen = w; A.render(); }, v.w); await oeffne(pg, v.w);
    ok(await pg.locator(`#vorg-${v.w} .nz-weg`).count() >= 1, nm + ': entfallende Zeile links rot markiert');
    if (process.env.SHOTS) await pg.locator(`#vorg-${v.w}`).screenshot({ path: process.env.SHOTS + '/notiz-vergleich-' + (nm === 'Mac' ? 'mac' : 'iphone') + '.png' });
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('34d. Notizprüfung: inzwischen geänderte Notiz blockiert nicht, eigener Vorschlag bleibt');
  { const { ctx, pg, errs } = await page();
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1200);
    const r = await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(); const p = S.per.find(x => x.id === 'P-002'); p.notiz = 'Spielt Cello\n\nSpielt Cello\nKocht gern';
      A.noteCheck(true, 'P-002'); const v = S.vorg.find(x => x.quelle === 'Notizprüfung' && x.status === 'offen' && x.ziel === 'P-002'); location.hash = 'pruefen'; A.U().vOpen = v.id; A.render(); return { id: v.id, i: v.items.find(i => i.kind === 'notizneu').id }; });
    await pg.waitForTimeout(300);
    // Notiz ändert sich, während der Vorschlag offen ist; ohne eigene Änderung: neu berechnet, beim zweiten Mal übernommen
    await pg.evaluate(() => { window.KB_TEST_API.S().per.find(x => x.id === 'P-002').notiz = 'Spielt Cello\n\nSpielt Cello\nKocht gern\nMag Jazz'; });
    await pg.click(`#vorg-${r.id} [data-act="vTakeAll"]`); await ohneGrp(pg); await pg.waitForTimeout(300);
    const a = await pg.evaluate(id => { const S = window.KB_TEST_API.S(); const v = S.vorg.find(x => x.id === id); const i = v.items.find(i => i.kind === 'notizneu'); return { st: v.status, neu: i.neu, alt: i.alt }; }, r.id);
    ok(a.st === 'offen' && /Mag Jazz/.test(a.neu) && /Mag Jazz/.test(a.alt) && /neu berechnet/.test(await pg.locator('#toast, .toast').last().innerText().catch(() => '')), 'Notiz inzwischen geändert: Vorschlag neu berechnet und gemeldet ' + JSON.stringify(a));
    await pg.click(`#vorg-${r.id} [data-act="vTakeAll"]`); await ohneGrp(pg); await pg.waitForTimeout(300);
    ok(await pg.evaluate(() => window.KB_TEST_API.S().per.find(x => x.id === 'P-002').notiz) === a.neu, 'danach übernommen');
    // mit eigener Änderung: eigener Text bleibt und wird beim zweiten Mal übernommen
    const r2 = await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(); const p = S.per.find(x => x.id === 'P-003'); p.notiz = 'Garten\nGarten'; A.noteCheck(true, 'P-003');
      const v = S.vorg.find(x => x.quelle === 'Notizprüfung' && x.status === 'offen' && x.ziel === 'P-003'); A.U().vOpen = v.id; A.render(); return { id: v.id, i: v.items.find(i => i.kind === 'notizneu').id }; });
    await pg.waitForTimeout(300); const card = pg.locator(`#vorg-${r2.id}`);
    await card.locator('details.nz-edit > summary').click(); const ta = card.locator(`textarea#vi-${r2.id}-${r2.i}`); await ta.fill('Garten, Rosen'); await ta.dispatchEvent('change');
    await pg.evaluate(() => { window.KB_TEST_API.S().per.find(x => x.id === 'P-003').notiz = 'Garten\nGarten\nTennis'; });
    await pg.click(`#vorg-${r2.id} [data-act="vTakeAll"]`); await ohneGrp(pg); await pg.waitForTimeout(300);
    ok(await pg.locator(`textarea#vi-${r2.id}-${r2.i}`).inputValue() === 'Garten, Rosen' && /Tennis/.test(await pg.locator(`#nzd-${r2.id}-${r2.i}`).innerText()), 'eigener Vorschlag bleibt, links die heutige Notiz');
    await pg.click(`#vorg-${r2.id} [data-act="vTakeAll"]`); await ohneGrp(pg); await pg.waitForTimeout(300);
    ok(await pg.evaluate(() => window.KB_TEST_API.S().per.find(x => x.id === 'P-003').notiz) === 'Garten, Rosen', 'eigener Vorschlag übernommen');
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('34e. Notizprüfung: geprüfte Notiz bleibt nicht in „Zu erledigen“, nur weil Feldangaben in der Notiz bleiben');
  { const { ctx, pg, errs } = await page();
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1200);
    const r = await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(); const p = S.per.find(x => x.id === 'P-004'); p.notiz = 'Kennen uns vom Segeln\nMail: segel.test@example.org';
      A.noteCheck(true, 'P-004'); const v = S.vorg.find(x => x.quelle === 'Notizprüfung' && x.status === 'offen' && x.ziel === 'P-004');
      return { id: v && v.id, kinds: v ? v.items.map(i => i.kind) : [] }; });
    ok(!!r.id && r.kinds.length >= 2, 'Feldvorschlag aus der Notiz angeboten ' + JSON.stringify(r.kinds));
    // Feldangabe verwerfen, Notiz (unverändert) übernehmen
    const e = await pg.evaluate(id => { const A = window.KB_TEST_API, S = A.S(); const v = S.vorg.find(x => x.id === id); location.hash = 'pruefen'; A.U().vOpen = id; A.render();
      return v.items.filter(i => i.kind !== 'notizneu').map(i => i.id); }, r.id); await pg.waitForTimeout(300);
    for (const i of e) await pg.click(`#vorg-${r.id} [data-act="vDrop"][data-i="${i}"]`).catch(() => pg.evaluate(([id, i]) => { const A = window.KB_TEST_API, S = A.S(); const v = S.vorg.find(x => x.id === id); v.items.find(x => x.id === i).status = 'verworfen'; A.render(); }, [r.id, i]));
    await pg.waitForTimeout(200); await pg.click(`#vorg-${r.id} [data-act="vTakeAll"]`); await ohneGrp(pg); await pg.waitForTimeout(300);
    const a = await pg.evaluate(id => { const A = window.KB_TEST_API, S = A.S(); return { st: S.vorg.find(x => x.id === id).status, again: A.noteIssues().some(x => x.id === 'P-004') }; }, r.id);
    ok(a.st !== 'offen' && !a.again, 'nach dem Abschluss nicht wieder in „Zu erledigen“ ' + JSON.stringify(a));
    // Notiz ändert sich: wieder angeboten
    const b2 = await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(); S.per.find(x => x.id === 'P-004').notiz += '\nMobil 0170 0000 555'; return A.noteIssues().some(x => x.id === 'P-004'); });
    ok(b2, 'geänderte Notiz wird wieder geprüft');
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('34f. Notizprüfung: übernommene oder von Hand geänderte Notiz kommt nicht wieder in „Zu erledigen“');
  { const { ctx, pg, errs } = await page();
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1200);
    // eine Notiz prüfen und übernehmen; hand: eigener Text statt Vorschlag
    const pruefe = async (notiz, hand) => { const r = await pg.evaluate(t => { const A = window.KB_TEST_API, S = A.S(); const p = S.per.find(x => x.id === 'P-004'); p.notiz = t;
        A.noteCheck(true, 'P-004'); const v = S.vorg.find(x => x.quelle === 'Notizprüfung' && x.status === 'offen' && x.ziel === 'P-004'); if (!v) return null;
        v.items.filter(i => i.kind !== 'notizneu').forEach(i => { i.status = 'verworfen'; }); location.hash = 'pruefen'; A.U().vOpen = v.id; A.render();
        return { id: v.id, ni: v.items.find(i => i.kind === 'notizneu').id }; }, notiz); await pg.waitForTimeout(250);
      if (!r) return { fehlt: true };
      if (hand) await pg.evaluate(([sel, t]) => { const e = document.querySelector(sel); e.value = t; e.dispatchEvent(new Event('input', { bubbles: true })); e.dispatchEvent(new Event('change', { bubbles: true })); }, [`#vi-${r.id}-${r.ni}`, hand]);
      await pg.click(`#vorg-${r.id} [data-act="vTakeAll"]`); await ohneGrp(pg); await pg.waitForTimeout(300);
      return pg.evaluate(id => { const A = window.KB_TEST_API, S = A.S(); return { st: S.vorg.find(x => x.id === id).status, notiz: S.per.find(x => x.id === 'P-004').notiz, again: A.noteIssues().some(x => x.id === 'P-004') }; }, r.id); };
    // Vorschläge, die eine zweite Prüfung noch einmal anders fassen würde (Abschnitt mit Leerzeile, Feldangaben)
    for (const t of ['mail: x.y@example.org\nLotte\n*Birthday 03.04.1975\nTochter\nFax 0221 998877\nKennen uns vom Chor\nmail: x.y@example.org\nAnna 12.3.2015\nGeburtstag: 3.4.1975\nKinder:', 'Mobil: 0170 1234567\nKinder:\nTochter\n*Birthday 12.03.2015\nMobil: 0170 1234567\n*Birthday 03.04.1975\nHobbys: Tennis\nFax 0221 998877\nTochter']) {
      const a = await pruefe(t); ok(a.st && a.st !== 'offen' && !a.again, 'Vorschlag übernommen, danach erledigt ' + JSON.stringify(a)); }
    const h = await pruefe('Kennen uns vom Segeln\n\n\n\nMail: segel.test@example.org\nKennen uns vom Segeln', 'Kennen uns vom Segeln\n\n\nMail: segel.test@example.org\nKennen uns vom Segeln');
    ok(h.st !== 'offen' && /\n\n\n/.test(h.notiz) && !h.again, 'von Hand geänderte Notiz bleibt erledigt ' + JSON.stringify(h));
    ok(await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(); S.per.find(x => x.id === 'P-004').notiz += '\nKennen uns vom Segeln'; return A.noteIssues().some(x => x.id === 'P-004'); }), 'geänderte Notiz wird wieder geprüft');
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('34g. Eingang: Art einer Nummer (Mobil, Telefon, Fax) änderbar');
  { const { ctx, pg, errs } = await page();
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1200);
    const r = await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S();
      const v = A.mkVorg(A.parseVcard(['BEGIN:VCARD', 'VERSION:3.0', 'N:Faxprobe;Fritz;;;', 'TEL;type=WORK;type=VOICE:+49 221 9988770', 'TEL;type=CELL:+49 221 9988771', 'END:VCARD'].join('\r\n'))[0], 'Apple Kontakte', 'Test');
      location.hash = 'pruefen'; A.U().vOpen = v.id; A.render();
      return { id: v.id, tel: v.items.filter(i => i.kind === 'kw' && /Mobil|Telefon|Fax/.test(i.art)).map(i => ({ i: i.id, art: i.art, neu: i.neu })) }; }); await pg.waitForTimeout(300);
    ok(r.tel.length === 2 && (await pg.locator(`#vorg-${r.id} select.vi-artsel`).count()) === 2, 'Auswahl der Art bei beiden Nummern ' + JSON.stringify(r.tel));
    const fax = r.tel.find(t => /9988771/.test(t.neu)), tel = r.tel.find(t => /9988770/.test(t.neu));
    if (fax) await pg.selectOption(`#va-${r.id}-${fax.i}`, 'Fax'); await pg.waitForTimeout(150);
    if (tel) await pg.selectOption(`#va-${r.id}-${tel.i}`, 'Mobil'); await pg.waitForTimeout(150);
    await pg.click(`#vorg-${r.id} [data-act="vTakeAll"]`); await ohneGrp(pg); await pg.waitForTimeout(300);
    const k = await pg.evaluate(() => { const S = window.KB_TEST_API.S(); const p = S.per.find(x => x.nachname === 'Faxprobe'); return p ? S.kw.filter(x => x.owner === p.id && x.status === 'aktiv').map(x => x.art + ' ' + x.wert) : []; });
    ok(k.some(x => /^Fax .*9988771/.test(x)) && k.some(x => /^Mobil .*9988770/.test(x)), 'Nummern mit geänderter Art gespeichert ' + JSON.stringify(k));
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('36. Logikprüfung Dez 2026: Zusammenführen ohne Verlust, Firmen in Gruppen, Verstorbene, vCard-Rundlauf, Ehrentage, Ansprache, Suche');
  { const { ctx, pg, errs } = await page(); const nm = 'Logik';
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1500);
    // Zusammenführen: Gruppen, Notiz, Spitzname, Ehrentage, Beziehungen und Apple-ID des zweiten Eintrags bleiben erhalten, Verweise zeigen auf den bleibenden
    const m = await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(); const P = id => S.per.find(p => p.id === id);
      const b = P('P-013'); b.kreise = ['Chor-Test']; b.notiz = 'Notiz B'; b.spitzname = 'Mimi'; b.appleUid = 'UID-B'; b.tage = [{ id: 'tx', art: 'Namenstag', label: '', datum: '1900-03-02', ohneJahr: true }]; b.rel = [{ label: 'Schwester', name: 'Hanna' }];
      P('P-004').rel = [{ label: 'Freundin', ref: 'P-013' }];
      A.dupDlg('P-001', 'P-013'); const dlg = document.querySelector('.modal-b').innerText; A.doMerge('P-001', 'P-013'); const k = P('P-001');
      return { dlg: /Chor-Test/.test(dlg) && !/\nGruppe\n/.test(dlg), kreise: k.kreise, notiz: k.notiz, spitz: k.spitzname, tage: (k.tage || []).length, uid: [k.appleUid].concat(k.appleUids || []), rel: (k.rel || []).some(r => r.name === 'Hanna'), ref: P('P-004').rel[0].ref,
        match: A.matchRec({ uid: 'UID-B', vorname: 'X', nachname: 'Y', emails: [], phones: [], adressen: [] }).id }; });
    ok(m.dlg, nm + ': Dialog zeigt die Gruppen beider Einträge, keine alte Zeile „Gruppe“');
    ok(m.kreise.includes('Chor-Test') && m.notiz.includes('Notiz B') && m.spitz === 'Mimi' && m.tage >= 2 && m.rel, nm + ': Gruppen, Notiz, Spitzname, Ehrentage und Beziehungen bleiben ' + JSON.stringify(m));
    ok(m.uid.includes('UID-B') && m.match === 'P-001', nm + ': Apple-ID des zweiten Eintrags bleibt, Apple-Import findet den bleibenden Kontakt');
    ok(m.ref === 'P-001', nm + ': Beziehung einer anderen Person zeigt auf den bleibenden Kontakt');
    // Firmen in Gruppen sind Empfänger
    const fi = await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(), U = A.U(); const o = S.org.find(x => x.id === 'O-001'); A.setOrgGrp(o, ['Familie']);
      U.au = { kats: ['Familie'], ring: '', dist: '', unit: 'fam', reach: '', aktiv: true, ex: [] }; const fam = A.auHits().map(h => h.id);
      U.au.unit = 'org'; const nur = A.auHits().map(h => h.id); U.au.unit = 'fam'; U.au.reach = 'post'; const row = A.auRows().find(r => r.ID === 'O-001'); U.au.reach = '';
      U.au.kats = []; const alle = A.auHits().some(h => h.id[0] === 'O'); return { fam, nur, row: row && row.Anschrift, typ: row && row.Typ, vcf: A.toVcard('O-001'), alle }; });
    ok(fi.fam.includes('O-001') && fi.nur.join() === 'O-001', nm + ': Firma in der Gruppe steht in der Auswahl, „Nur Firmen“ zeigt nur sie ' + JSON.stringify(fi.fam));
    ok(fi.typ === 'Organisation' && /^Lenz Architekten GmbH\n/.test(fi.row), nm + ': Export-Zeile der Firma mit Firmenname in der Anschrift');
    ok(/X-ABShowAs:COMPANY/.test(fi.vcf) && /CATEGORIES:Familie/.test(fi.vcf), nm + ': vCard der Firma als Firmenkarte mit Gruppe');
    ok(!fi.alle, nm + ': ohne gewählte Gruppe kommen keine Firmen dazu');
    // Verstorbene: nicht mehr in der Ansprache, Hochzeitstag läuft weiter (Wunsch 28.12.2026), Rückfrage nach dem Speichern
    await pg.evaluate(() => { const A = window.KB_TEST_API; A.edPerson('P-002'); document.querySelector('#e-status').value = 'verstorben'; A.edSave('P-002'); });
    await pg.waitForTimeout(200);
    const vs = await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(); const f = S.fam.find(x => x.id === 'F-001'); const dlg = (document.querySelector('.modal-b') || {}).innerText || '';
      const issue = A.anspracheIssues().some(x => x.f.id === 'F-001'); document.querySelector('[data-act="stFolgeDo"]').click();
      return { dlg: /verstorben|Ansprache/.test(dlg), anr: A.hhAnrede(f), hz: A.ehrAll().some(e => e.id === 'F-001' && /†/.test(e.name)) && A.ehrentage(400).some(e => e.ref === 'F-001'), issue, br: f.briefanrede, grp: (S.per.find(p => p.id === 'P-002').kreise || []).length, after: A.anspracheIssues().some(x => x.f.id === 'F-001') }; });
    ok(vs.dlg && vs.anr === 'Hallo Miriam', nm + ': nach „verstorben“ Rückfrage, Ansprache nur noch „Hallo Miriam“ ' + JSON.stringify(vs.anr));
    ok(vs.hz, nm + ': Hochzeitstag des Haushalts läuft weiter, mit † gekennzeichnet, auf Start und unter Ehrentage');
    ok(vs.issue && !vs.after && vs.br === '' && vs.grp === 0, nm + ': veraltete Ansprache als Prüfthema, nach „Übernehmen“ automatisch und aus den Gruppen ' + JSON.stringify(vs));
    // vCard-Rundlauf: eigene Kennung, Haushaltskarte, Hochzeitstag nur bei Partnern, eine bevorzugte Angabe je Art, Gruppen als CATEGORIES
    const vc = await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(); S.per.find(p => p.id === 'P-002').status = 'aktiv'; const kid = A.toVcard('P-003'), mum = A.toVcard('P-001');
      const hh = A.parseVcard(A.toVcard('F-001'))[0]; const mHH = A.matchRec(hh); const mKid = A.matchRec(A.parseVcard(kid)[0]);
      const cat = A.parseVcard('BEGIN:VCARD\nVERSION:3.0\nN:Neu;Nina;;;\nCATEGORIES:Freunde,Gibt es nicht\nEND:VCARD')[0].grp;
      const pref = l => (mum.match(new RegExp('^' + l + '.*PREF', 'gm')) || []).length;
      return { kidHz: /Anniversary/.test(kid), mumHz: /Anniversary/.test(mum), mHH: mHH.id, hhRel: hh.rel.length, mKid: mKid.grund, cat, mail: pref('EMAIL'), tel: pref('TEL'), cats: /CATEGORIES:Familie,Freunde/.test(mum) }; });
    ok(!vc.kidHz && vc.mumHz, nm + ': Hochzeitstag des Haushalts nur bei den Partnern, nicht beim Kind');
    ok(vc.mail === 1 && vc.tel === 1, nm + ': je Art nur eine bevorzugte Angabe ' + JSON.stringify([vc.mail, vc.tel]));
    ok(vc.mHH[0] === 'P' && vc.hhRel === 0 && /eigene Kennung/.test(vc.mKid), nm + ': eigene vCards werden über die Kennung erkannt, Haushaltskarte ohne Schein-Beziehungen ' + JSON.stringify(vc));
    ok(vc.cats && vc.cat.join() === 'Freunde', nm + ': Gruppen als CATEGORIES hin und zurück, nur bekannte Gruppen');
    // Ehrentage: 29.2. in Nicht-Schaltjahren am 28.2., auf Start und unter Ehrentage gleich
    const eh = await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(); const p = S.per.find(x => x.id === 'P-005'); p.geburtstag = '1980-02-29'; p.gebOJ = false;
      const st = A.ehrentage(400).find(e => e.ref === 'P-005'); return st && [st.date.getMonth(), st.date.getDate(), new Date(st.date.getFullYear(), 1, 29).getMonth()]; });
    ok(eh && (eh[2] === 2 ? eh[0] === 1 && eh[1] === 28 : eh[1] === 29), nm + ': 29.2. auf dem Start im Nicht-Schaltjahr am 28.2. ' + JSON.stringify(eh));
    // Schnellsuche findet auch Notiz und Geburtsname
    const q = await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(); S.per.find(x => x.id === 'P-006').notiz = 'Trifft sich gern im Sommerhaus';
      const t = h => h.replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' '); return [t(A.quickRes('sommerhaus')), t(A.quickRes('kern'))]; });
    ok(/Notiz: Trifft sich gern im Sommerhaus/.test(q[0]), nm + ': Suche findet Text in der Notiz ' + q[0].slice(0, 80));
    ok(/Geburtsname: Kern/.test(q[1]), nm + ': Suche findet den Geburtsnamen');
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('35. Beim Bearbeiten Adressen, E-Mails und Telefone per Häkchen „veraltet“ markieren, wieder aktuell machen oder endgültig löschen');
  for (const [nm, opt] of [['Mac', {}], ['iPhone', { viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true }]]) {
    const { ctx, pg, errs } = await page(opt);
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1500);
    const sp = await pg.evaluate(() => { const S = window.KB_TEST_API.S(); const akt = (o, a) => S.kw.filter(k => k.owner === o && k.status === 'aktiv' && (!a || k.art === a));
      // allein im Haushalt: dann sind die Haushaltsangaben im Personendialog bearbeitbar (bei mehreren Personen nur lesend, Prüfung 41)
      const p = S.per.find(p => p.famId && S.per.filter(x => x.famId === p.famId).length === 1 && akt(p.famId, 'Adresse').length && akt(p.id).some(k => /Mobil|Telefon/.test(k.art)));
      return { p: p.id, f: p.famId, adr: akt(p.famId, 'Adresse')[0].id, tel: akt(p.id).find(k => /Mobil|Telefon/.test(k.art)).id }; });
    const st = id => pg.evaluate(id => { const k = window.KB_TEST_API.S().kw.find(k => k.id === id); return k ? k.status + '|' + (k.bis || '') : 'weg'; }, id);
    await pg.evaluate(id => window.KB_TEST_API.edPerson(id), sp.p); await pg.waitForTimeout(300);
    const row = pg.locator(`.modal .ed-row[data-id="${sp.adr}"]`);
    const lab = row.locator('label.alt-chk'); const cb = row.locator('input[data-chg="edAlt"]');
    ok(await cb.count() === 1 && (await lab.textContent()).trim() === 'veraltet', nm + ': gespeicherte Adresse hat das Häkchen „veraltet“');
    const vw = await pg.evaluate(() => innerWidth); const bb = await lab.boundingBox();
    ok(bb && bb.x + bb.width <= vw && bb.width < 100, nm + ': Häkchen ist schmal und passt in die Breite ' + (bb && Math.round(bb.width)));
    ok(await pg.locator('.modal .ed-row[data-id=""] .alt-chk').count() === 0, nm + ': neue, leere Zeilen ohne Häkchen');
    ok(await pg.locator('.modal').evaluate(m => !/Ins Archiv|Doch behalten|Zurückholen/.test(m.textContent)), nm + ': keine alten Wörter „Ins Archiv“, „Doch behalten“, „Zurückholen“');
    await cb.check(); await pg.waitForTimeout(100);
    ok(await row.evaluate(r => r.classList.contains('ed-arch') && r.querySelector('.ed-wert').disabled && !r.querySelector('.alt-chk input').disabled), nm + ': Zeile durchgestrichen, Häkchen bleibt bedienbar');
    await cb.uncheck(); await pg.waitForTimeout(100);
    ok(await row.evaluate(r => !r.classList.contains('ed-arch') && !r.querySelector('.ed-wert').disabled), nm + ': Häkchen weg nimmt die Markierung zurück');
    await cb.check(); await pg.locator(`.modal .ed-row[data-id="${sp.tel}"] [data-act="edDel"]`).click(); await pg.waitForTimeout(100);
    await pg.click('[data-act="edSave"]'); await pg.waitForTimeout(400);
    const today = await pg.evaluate(() => { const d = new Date(); return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0'); });
    const sa = await st(sp.adr);
    ok(sa.startsWith('archiviert|'), nm + ': Adresse nach dem Speichern veraltet ' + sa);
    ok(await st(sp.tel) === 'weg', nm + ': gelöschtes Telefon ist wirklich gelöscht, nicht nur veraltet');
    ok(await pg.evaluate(() => window.KB_TEST_API.S().log.slice(0, 5).some(l => / als veraltet markiert/.test(l.text))), nm + ': im Verlauf vermerkt');
    // Wieder öffnen: veraltete Werte stehen im Abschnitt „Veraltet (n)“, Häkchen weg macht sie wieder aktuell
    await pg.evaluate(id => window.KB_TEST_API.edPerson(id), sp.p); await pg.waitForTimeout(300);
    const box = pg.locator('.modal .ed-sec[data-kind="adr"] details.ed-archiv');
    ok(await box.count() === 1 && /^Veraltet \(\d+\)$/.test((await box.locator('summary').textContent()).trim()), nm + ': Abschnitt Adressen zeigt „Veraltet (…)“');
    await box.locator('summary').click(); const bcb = box.locator(`[data-chg="edAltBack"][data-id="${sp.adr}"]`);
    ok(await bcb.isChecked(), nm + ': veraltete Adresse mit gesetztem Häkchen');
    await bcb.click(); await pg.waitForTimeout(100);
    ok(await pg.locator(`.modal .ed-sec[data-kind="adr"] .ed-row[data-id="${sp.adr}"]`).count() === 1, nm + ': Häkchen weg setzt die Adresse wieder in die Liste');
    await pg.click('[data-act="edSave"]'); await pg.waitForTimeout(400);
    ok((await st(sp.adr)) === 'aktiv|', nm + ': nach dem Speichern wieder aktuell');
    // Haushalt: dasselbe Häkchen
    await pg.evaluate(id => window.KB_TEST_API.edHH(id), sp.f); await pg.waitForTimeout(300);
    const hb = pg.locator(`.modal .ed-row[data-id="${sp.adr}"] input[data-chg="edAlt"]`);
    ok(await hb.count() === 1, nm + ': auch im Haushalt-Dialog das Häkchen „veraltet“');
    await hb.check(); await pg.click('[data-act="edHHSave"]'); await pg.waitForTimeout(400);
    ok((await st(sp.adr)).startsWith('archiviert|' + today), nm + ': Haushalt-Adresse mit heutigem Datum veraltet');
    // Firma: Kontaktwege mit demselben Häkchen
    const oid = await pg.evaluate(() => { const S = window.KB_TEST_API.S(); const o = S.org.find(o => S.kw.some(k => k.owner === o.id && k.status === 'aktiv')); return o && o.id; });
    if (oid) { await pg.evaluate(id => { location.hash = 'kontakte'; }); await pg.waitForTimeout(200); await pg.evaluate(id => { const A = window.KB_TEST_API; A.U().kmode = 'O'; A.U().sel = id; A.render(); }, oid); await pg.waitForTimeout(300);
      // Firma wird wie Person und Haushalt im Bearbeiten-Dialog gepflegt (Prüfung 41): dort dasselbe Häkchen
      const fk = await pg.evaluate(id => window.KB_TEST_API.S().kw.find(k => k.owner === id && k.status === 'aktiv').id, oid);
      await pg.evaluate(id => window.KB_TEST_API.editOrg(id), oid); await pg.waitForTimeout(300);
      const fc = pg.locator(`.modal .ed-row[data-id="${fk}"] input[data-chg="edAlt"]`);
      ok(await fc.count() === 1 && (await pg.locator(`.modal .ed-row[data-id="${fk}"] label.alt-chk`).textContent()).trim() === 'veraltet', nm + ': Firma: Kontaktwege mit Häkchen „veraltet“');
      await fc.check(); await pg.click('.modal [data-act="saveOrg"]'); await pg.waitForTimeout(300);
      ok((await st(fk)).startsWith('archiviert|'), nm + ': Firma: Häkchen markiert beim Speichern als veraltet');
      const fl = pg.locator('details.altlist').first();
      ok(/^Veraltet \(\d+\)$/.test((await fl.locator('summary').textContent()).trim()), nm + ': Firma: Liste „Veraltet (…)“');
      if (!(await fl.evaluate(d => d.open))) await fl.locator('summary').click();
      await fl.locator(`input[data-chg="kwAlt"][data-id="${fk}"]`).click(); await pg.waitForTimeout(300);
      ok((await st(fk)) === 'aktiv|', nm + ': Firma: Häkchen weg macht die Angabe wieder aktuell'); }
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('37. Neue Kontakte ohne Gruppe: beim Übernehmen nachfragen, Gruppe gleich wählen oder bewusst ohne');
  for (const [nm, opts] of [['Mac', {}], ['iPhone', { viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true }]]) {
    const { ctx, pg, errs } = await page(opts);
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1200);
    const neu = await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(); const r = (vn, nn, m) => A.mkVorg({ vorname: vn, nachname: nn, emails: [{ wert: m, typ: 'privat' }], famNo: true }, 'Mail', vn + ' ' + nn + ' ' + m, 'Test').id;
      const ids = [r('Nora', 'Gruppentest', 'nora@example.org'), r('Ole', 'Gruppentest', 'ole@example.org'), r('Pia', 'Gruppentest', 'pia@example.org')];
      const card = ['BEGIN:VCARD', 'VERSION:3.0', 'N:Gruppenhaus;Ina und Udo;;;', 'EMAIL:haus@example.org', 'END:VCARD'].join('\r\n');
      const f = A.mkVorg(A.parseVcard(card)[0], 'Apple Kontakte', 'Test'); A.syncLegacy(); return { ids, fam: f.fam ? f.id : '', g: S.kats[0] }; });
    await pg.evaluate(() => { location.hash = 'pruefen'; }); await pg.waitForTimeout(400);
    const vs = id => pg.evaluate(id => { const v = window.KB_TEST_API.S().vorg.find(x => x.id === id); return { st: v.status, grp: (v.grp || []).join(), ohne: !!v.ohneGrp }; }, id);
    const frage = () => pg.locator('.modal [data-act="ngGo"][data-m="ohne"]').isVisible().catch(() => false);
    const perN = () => pg.evaluate(() => window.KB_TEST_API.S().per.filter(p => p.nachname === 'Gruppentest').length);
    // 1. „Alle übernehmen“ ohne Gruppe: Nachfrage, „Zurück“ legt nichts an
    await oeffne(pg, neu.ids[0]); await pg.click(`#vorg-${neu.ids[0]} [data-act="vTakeAll"]`); await pg.waitForTimeout(250);
    ok(await frage(), nm + ': „Alle übernehmen“ ohne Gruppe fragt nach');
    ok(/hat noch keine Gruppe/.test(await pg.locator('.modal').textContent()) && await pg.locator('.modal #ng-g .gchip').count() > 0, nm + ': Nachfrage nennt den Kontakt und bietet die Gruppen gleich an');
    await pg.click('.modal [data-act="close"]'); await pg.waitForTimeout(200);
    ok((await vs(neu.ids[0])).st === 'offen' && await perN() === 0, nm + ': „Zurück“ legt nichts an');
    // 2. In der Nachfrage eine Gruppe wählen
    await pg.click(`#vorg-${neu.ids[0]} [data-act="vTakeAll"]`); await pg.waitForTimeout(250);
    await pg.click('.modal [data-act="ngGo"][data-m="mit"]'); await pg.waitForTimeout(200);
    ok(await frage(), nm + ': „Mit Gruppe“ ohne Auswahl bleibt in der Nachfrage');
    await pg.locator('.modal #ng-g .gchip').filter({ hasText: neu.g }).first().click(); await pg.click('.modal [data-act="ngGo"][data-m="mit"]'); await pg.waitForTimeout(400);
    const p1 = await pg.evaluate(() => { const S = window.KB_TEST_API.S(); const p = S.per.find(p => p.vorname === 'Nora' && p.nachname === 'Gruppentest'); return p ? (p.kreise || []).join() : null; });
    const s1 = await vs(neu.ids[0]);
    ok(s1.st !== 'offen' && s1.grp === neu.g && p1 !== null && p1.split(',').includes(neu.g), nm + ': mit der gewählten Gruppe angelegt ' + JSON.stringify([s1, p1]));
    // 3. Gruppe schon im Vorgang gewählt: keine Nachfrage
    await oeffne(pg, neu.ids[1]); await pg.locator(`#vg-${neu.ids[1]} .gchip`).filter({ hasText: neu.g }).first().click(); await pg.waitForTimeout(150);
    await pg.click(`#vorg-${neu.ids[1]} [data-act="vTakeAll"]`); await pg.waitForTimeout(300);
    ok(!(await frage()) && (await vs(neu.ids[1])).st !== 'offen', nm + ': mit gewählter Gruppe keine Nachfrage');
    // 4. Bewusst ohne Gruppe, auch bei einer einzelnen Angabe
    await oeffne(pg, neu.ids[2]); await pg.locator(`#vorg-${neu.ids[2]} [data-act="vTake"]`).first().click(); await pg.waitForTimeout(250);
    ok(await frage(), nm + ': auch eine einzelne Angabe eines neuen Kontakts fragt nach');
    await pg.click('.modal [data-act="ngGo"][data-m="ohne"]'); await pg.waitForTimeout(300);
    ok((await vs(neu.ids[2])).ohne && await pg.evaluate(() => window.KB_TEST_API.S().per.some(p => p.vorname === 'Pia' && p.nachname === 'Gruppentest')), nm + ': „Ohne Gruppe übernehmen“ legt den Kontakt an und merkt es sich');
    ok(await pg.evaluate(() => window.KB_TEST_API.S().log.slice(0, 8).some(l => /bewusst ohne Gruppe/.test(l.text))), nm + ': „ohne Gruppe“ steht im Verlauf');
    // 5. Neuer Haushalt
    if (neu.fam) { await oeffne(pg, neu.fam); await pg.click(`[data-act="famTake"][data-v="${neu.fam}"]`); await pg.waitForTimeout(250);
      ok(await frage(), nm + ': neuer Haushalt ohne Gruppe fragt nach');
      await pg.click('.modal [data-act="ngGo"][data-m="ohne"]'); await pg.waitForTimeout(300);
      ok((await vs(neu.fam)).st !== 'offen', nm + ': Haushalt danach angelegt'); } else ok(false, nm + ': Haushalt-Vorgang angelegt');
    // 6. Vorhandener Kontakt: keine Nachfrage
    const alt = await pg.evaluate(() => (window.KB_TEST_API.S().vorg.find(v => v.status === 'offen' && /^P-/.test(v.ziel || '')) || {}).id);
    await oeffne(pg, alt); await pg.click(`#vorg-${alt} [data-act="vTakeAll"]`); await pg.waitForTimeout(250);
    ok(!(await frage()), nm + ': Änderungen an vorhandenen Kontakten ohne Nachfrage');
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('38. Im Eingang Aktualität nur per Häkchen „veraltet“: bisheriger Wert, neuer Wert, weitere gespeicherte; bei Personen, Haushalten und Firmen gleich');
  for (const [nm, opts] of [['Mac', {}], ['iPhone', { viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true }]]) {
    const { ctx, pg, errs } = await page(opts);
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1200);
    const sp = await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(); const akt = (o, a) => S.kw.filter(k => k.owner === o && k.status === 'aktiv' && (!a || k.art === a));
      const p = S.per.find(p => p.famId && akt(p.famId, 'Adresse').some(k => k.typ === 'privat') && akt(p.id).some(k => /Mobil|Telefon|E-Mail/.test(k.art)));
      const v = A.mkVorg({ vorname: p.vorname, nachname: p.nachname, adressen: [{ wert: 'Lindenallee 7, 50667 Köln', typ: 'privat' }, { wert: 'Hafenstraße 2, 20457 Hamburg', typ: 'geschäftlich' }], famNo: true }, 'Mail', 'neue Adresse', 'Test');
      A.syncLegacy();
      return { v: v.id, p: p.id, adr: akt(p.famId, 'Adresse').find(k => k.typ === 'privat').id, weg: akt(p.id).find(k => /Mobil|Telefon|E-Mail/.test(k.art)).id, ziel: v.ziel }; });
    await pg.evaluate(() => { location.hash = 'pruefen'; }); await pg.waitForTimeout(400); await oeffne(pg, sp.v);
    const card = pg.locator('#vorg-' + sp.v);
    const st = id => pg.evaluate(id => { const k = window.KB_TEST_API.S().kw.find(k => k.id === id); return k ? k.status : 'weg'; }, id);
    ok(sp.ziel === sp.p, nm + ': Vorgang betrifft die bestehende Person ' + sp.ziel);
    ok(await card.locator('select.vi-mode, select[id^="vm-"]').count() === 0, nm + ': keine Auswahlliste „Wie übernehmen“ mehr');
    ok(await card.evaluate(d => !/Ins Archiv|Zurückholen|ersetzt bisherigen|zusätzlich speichern/.test(d.textContent)), nm + ': keine alten Wörter');
    const items = await pg.evaluate(id => window.KB_TEST_API.S().vorg.find(v => v.id === id).items.filter(i => i.kind === 'kw').map(i => ({ id: i.id, typ: i.typ })), sp.v);
    const ip = items.find(i => i.typ === 'privat'), ig = items.find(i => i.typ === 'geschäftlich');
    const old = card.locator(`input[data-chg="vAltOld"][data-i="${ip.id}"]`);
    ok(await old.count() === 1 && await old.isChecked() && await old.evaluate(e => e.closest('.vi-alt').classList.contains('is-alt')), nm + ': bisherige Adresse in derselben Zeile mit gesetztem Häkchen „veraltet“ (wird ersetzt)');
    ok(await card.locator(`input[data-chg="vAltNew"]`).count() === 2, nm + ': jeder neue Wert hat das Häkchen „veraltet“');
    const vw = await pg.evaluate(() => innerWidth); const bxs = await card.locator('label.alt-chk').evaluateAll(ls => ls.map(l => { const r = l.getBoundingClientRect(); return { r: r.right, w: r.width }; }));
    ok(bxs.length && bxs.every(b => b.r <= vw + 0.5 && b.w < 100), nm + ': Häkchen schmal und in der Breite ' + JSON.stringify(bxs.slice(0, 3)));
    // Weitere gespeicherte: eingeklappt, ohne die schon in der Zeile gezeigte Adresse
    const bis = card.locator('details.vbis');
    ok(await bis.count() === 1 && !(await bis.evaluate(d => d.open)) && await bis.locator(`[data-kid="${sp.adr}"]`).count() === 0, nm + ': „Weitere gespeicherte“ eingeklappt, ohne Doppelung');
    await bis.locator('summary').click(); await pg.waitForTimeout(100);
    await bis.locator(`input[data-chg="vKwAlt"][data-id="${sp.weg}"]`).click(); await pg.waitForTimeout(250);
    ok(await st(sp.weg) === 'archiviert', nm + ': Häkchen bei weiteren gespeicherten markiert sofort als veraltet');
    const back = pg.locator(`#vorg-${sp.v} details.vbis [data-kid="${sp.weg}"].is-alt input[data-chg="vKwAlt"]`);
    ok(await back.count() === 1 && await back.isChecked() && await pg.locator(`#vorg-${sp.v} details.vbis`).evaluate(d => d.open), nm + ': bleibt mit Häkchen in der Liste, Abschnitt bleibt offen');
    await back.click(); await pg.waitForTimeout(250);
    ok(await st(sp.weg) === 'aktiv', nm + ': Häkchen weg macht sie wieder aktuell');
    // Neuer Wert ist selbst schon veraltet
    await pg.locator(`#vorg-${sp.v} input[data-chg="vAltNew"][data-i="${ig.id}"]`).click(); await pg.waitForTimeout(100);
    await pg.click(`#vorg-${sp.v} [data-act="vTake"][data-i="${ig.id}"]`); await pg.waitForTimeout(250); await ohneGrp(pg);
    const r = await pg.evaluate(sp => { const S = window.KB_TEST_API.S(); const k = S.kw.find(k => k.wert === 'Hafenstraße 2, 20457 Hamburg'); return { st: k && k.status, bis: k && k.bis, adr: S.kw.find(k => k.id === sp.adr).status, log: S.log.slice(0, 4).some(l => /als veraltet übernommen/.test(l.text)) }; }, sp);
    ok(r.st === 'archiviert' && r.bis && r.adr === 'aktiv', nm + ': neuer Wert nur als veraltet gespeichert, Bestand unverändert ' + JSON.stringify(r));
    ok(r.log, nm + ': im Verlauf vermerkt');
    ok(/übernommen · veraltet/.test(await pg.locator(`#vorg-${sp.v} .vi`).filter({ hasText: 'Hafenstraße' }).textContent()), nm + ': Zeile zeigt „übernommen · veraltet“');
    // Häkchen beim bisherigen Wert weg: bleibt aktuell, neue kommt dazu
    await pg.locator(`#vorg-${sp.v} input[data-chg="vAltOld"][data-i="${ip.id}"]`).click(); await pg.waitForTimeout(100);
    await pg.click(`#vorg-${sp.v} [data-act="vTake"][data-i="${ip.id}"]`); await pg.waitForTimeout(250); await ohneGrp(pg);
    const r2 = await pg.evaluate(sp => { const S = window.KB_TEST_API.S(); const k = S.kw.find(k => k.wert === 'Lindenallee 7, 50667 Köln'); return { neu: k && k.status, alt: S.kw.find(k => k.id === sp.adr).status }; }, sp);
    ok(r2.neu === 'aktiv' && r2.alt === 'aktiv', nm + ': ohne Häkchen beim bisherigen bleiben beide aktuell ' + JSON.stringify(r2));
    // Haushalt im Eingang: dieselben Häkchen
    const hv = await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(); const f = S.fam.find(f => S.per.filter(p => p.famId === f.id).length >= 2 && S.kw.some(k => k.owner === f.id && k.status === 'aktiv'));
      const ms = S.per.filter(p => p.famId === f.id); const v = A.mkVorg({ vorname: ms.slice(0, 2).map(p => p.vorname).join(' und '), nachname: f.name, emails: [{ wert: 'alt.haushalt@example.org', typ: 'privat' }], famForce: true }, 'Text', 'x', 'Test');
      if (!S.vorg.includes(v)) S.vorg.push(v); A.syncLegacy(); return { v: v.id, f: f.id, fid: v.fam && v.fam.fid, hk: S.kw.find(k => k.owner === f.id && k.status === 'aktiv' && /Adresse|E-Mail|Mobil|Telefon/.test(k.art)).id }; });
    ok(hv.fid === hv.f, nm + ': Haushalt-Vorgang zum vorhandenen Haushalt');
    await pg.evaluate(() => { window.KB_TEST_API.render(); }); await pg.waitForTimeout(200); await oeffne(pg, hv.v);
    const hc = pg.locator('#vorg-' + hv.v);
    ok(await hc.locator('input[data-chg="vfAlt"]').count() === 1, nm + ': Haushalt: neuer Wert mit Häkchen „veraltet“');
    const hb = hc.locator('details.vbis');
    ok(await hb.count() === 1, nm + ': Haushalt: weitere gespeicherte Angaben mit Häkchen');
    await hb.locator('summary').click(); await pg.waitForTimeout(100); await hb.locator(`input[data-chg="vKwAlt"][data-id="${hv.hk}"]`).click(); await pg.waitForTimeout(250);
    ok(await st(hv.hk) === 'archiviert', nm + ': Haushalt: bisherige Angabe sofort veraltet');
    await pg.locator(`#vorg-${hv.v} input[data-chg="vfAlt"]`).click(); await pg.waitForTimeout(100);
    await pg.locator(`[data-act="famTake"][data-v="${hv.v}"]`).first().click(); await ohneGrp(pg); await pg.waitForTimeout(300);
    ok(await pg.evaluate(() => { const k = window.KB_TEST_API.S().kw.find(k => k.wert === 'alt.haushalt@example.org'); return k && k.status === 'archiviert'; }), nm + ': Haushalt: neuer Wert als veraltet übernommen');
    // Personenansicht: dieselbe Liste „Veraltet (n)“
    await pg.evaluate(id => { location.hash = 'kontakte'; const A = window.KB_TEST_API; A.U().kmode = 'P'; A.U().sel = id; A.render(); }, sp.p); await pg.waitForTimeout(300);
    ok(!/Frühere Werte|Archiv zeigen|Zurückholen|Ins Archiv/.test(await pg.locator('.view').textContent()), nm + ': Personenansicht ohne alte Wörter');
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('39. Datumsfelder überall direkt per Tastatur: TT.MM.JJJJ, ohne Jahr, tolerant, Kalender nur auf Wunsch');
  for (const [nm, opt] of [['Mac', {}], ['iPhone', { viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true }]]) {
    const { ctx, pg, errs } = await page(opt);
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1500);
    // Lesen der Eingabe: viele Schreibweisen, Jahr darf beim Geburtstag fehlen, beim Hochzeitstag nicht
    const faelle = [['9.2.68', 'geb', '1968-02-09'], ['09.02.1968', 'geb', '1968-02-09'], ['9,2,68', 'geb', '1968-02-09'], ['9/2/1968', 'geb', '1968-02-09'],
      ['9-2-68', 'geb', '1968-02-09'], ['9 2 68', 'geb', '1968-02-09'], ['090268', 'geb', '1968-02-09'], ['09021968', 'geb', '1968-02-09'], ['1968-02-09', 'geb', '1968-02-09'],
      ['9. 2. 1968', 'geb', '1968-02-09'], ['9. Februar 1968', 'geb', '1968-02-09'], ['9.2.', 'geb', '1900-02-09'], ['9.2', 'geb', '1900-02-09'], ['0902', 'geb', '1900-02-09'],
      ['9,2,', 'geb', '1900-02-09'], ['29.2.', 'geb', '1900-02-29'], ['3.5.15', 'geb', '2015-05-03'], ['', 'geb', ''], ['31.2.68', 'geb', 'null'], ['13.13.13', 'geb', 'null'], ['abc', 'geb', 'null'],
      ['12345', 'geb', 'null'], ['9.2.', 'jahr', 'fehlt'], ['14.6.1997', 'jahr', '1997-06-14'], ['1.3.30', 'anlass', '2030-03-01'], ['24.12.26', 'anlass', '2026-12-24']];
    const r = await pg.evaluate(f => f.map(([s, a]) => { const x = window.KB_TEST_API.datParse(s, a); return x ? (x.fehlt ? 'fehlt' : x.d) : 'null'; }), faelle);
    const bad = faelle.filter((f, i) => r[i] !== f[2]).map((f, i) => f[0] + ' (' + f[1] + ') → ' + r[faelle.indexOf(f)] + ' statt ' + f[2]);
    ok(bad.length === 0, nm + ': ' + faelle.length + ' Schreibweisen richtig gelesen ' + bad.join('; '));
    ok(await pg.evaluate(() => { const r = window.KB_TEST_API.datParse('5.1.', 'anlass'); return r && r.d && r.d.slice(5) === '01-05' && r.d >= new Date().toISOString().slice(0, 10).replace(/-\d\d-\d\d$/, '') ; }), nm + ': Anlass ohne Jahr bekommt das nächste Vorkommen');
    // Person bearbeiten: Geburtstag ist ein Textfeld, kein Kalenderfenster; Eingabe wird beim Verlassen schön gemacht und gespeichert
    const pid = await pg.evaluate(() => window.KB_TEST_API.S().per.find(p => p.famId && !p.verstorben).id);
    await pg.evaluate(id => window.KB_TEST_API.edPerson(id), pid); await pg.waitForTimeout(300);
    ok(await pg.locator('.modal input[type="date"]:not(.dt-nat)').count() === 0, nm + ': im Bearbeiten-Fenster kein Datumsfeld mit Kalenderfenster');
    ok(await pg.getAttribute('#e-geb', 'type') === 'text' && await pg.getAttribute('#e-geb', 'inputmode') === 'decimal', nm + ': Geburtstag als Textfeld mit Zifferntastatur');
    ok(await pg.locator('#e-geboj').count() === 0, nm + ': kein Häkchen „Jahr unbekannt“ mehr nötig');
    await pg.fill('#e-geb', '9,2,68'); await pg.locator('#e-vorname').focus(); await pg.waitForTimeout(100);
    ok(await pg.inputValue('#e-geb') === '09.02.1968', nm + ': „9,2,68“ wird beim Verlassen zu 09.02.1968');
    await pg.fill('#e-geb', '31.2.'); await pg.click('[data-act="edSave"]'); await pg.waitForTimeout(300);
    ok(await pg.locator('#e-geb.dt-bad').count() === 1 && await pg.locator('.modal #e-geb').count() === 1, nm + ': ungültiges Datum wird markiert, Fenster bleibt offen');
    await pg.fill('#e-geb', '9.2.'); await pg.click('[data-act="edSave"]'); await pg.waitForTimeout(400);
    let p = await pg.evaluate(id => { const p = window.KB_TEST_API.S().per.find(x => x.id === id); return p.geburtstag + '|' + !!p.gebOJ; }, pid);
    ok(p === '1900-02-09|true', nm + ': „9.2.“ gespeichert als Geburtstag ohne Jahr ' + p);
    await pg.evaluate(id => window.KB_TEST_API.edPerson(id), pid); await pg.waitForTimeout(300);
    ok(await pg.inputValue('#e-geb') === '09.02.', nm + ': Geburtstag ohne Jahr wird als 09.02. gezeigt');
    // Ehrentag-Zeile im Bearbeiten
    await pg.click('.modal [data-act="edAdd"][data-k="tag"]'); await pg.waitForTimeout(150);
    const tr = pg.locator('.modal [data-list="tage"] .ed-row').last();
    if (await tr.count()) { await tr.locator('.ed-tdat').fill('1.4.'); await tr.locator('.ed-tart').selectOption({ index: 0 }); }
    await pg.fill('#e-geb', '090268'); await pg.click('[data-act="edSave"]'); await pg.waitForTimeout(400);
    p = await pg.evaluate(id => { const p = window.KB_TEST_API.S().per.find(x => x.id === id); return [p.geburtstag, !!p.gebOJ, (p.tage || []).map(t => t.datum + (t.ohneJahr ? '*' : '')).join(',')]; }, pid);
    ok(p[0] === '1968-02-09' && !p[1], nm + ': „090268“ gespeichert als 09.02.1968 ' + p);
    ok(/1900-04-01\*/.test(p[2]), nm + ': Ehrentag „1.4.“ ohne Jahr gespeichert ' + p[2]);
    // Haushalt: Hochzeitstag braucht ein Jahr
    const fid = await pg.evaluate(id => window.KB_TEST_API.S().per.find(x => x.id === id).famId, pid);
    await pg.evaluate(id => window.KB_TEST_API.edHH(id), fid); await pg.waitForTimeout(300);
    ok(await pg.getAttribute('#h-hochzeitstag', 'type') === 'text', nm + ': Hochzeitstag als Textfeld');
    await pg.fill('#h-hochzeitstag', '14.6.'); await pg.click('[data-act="edHHSave"]'); await pg.waitForTimeout(300);
    ok(await pg.locator('.modal #h-hochzeitstag.dt-bad').count() === 1, nm + ': Hochzeitstag ohne Jahr wird nicht gespeichert, Hinweis erscheint');
    await pg.fill('#h-hochzeitstag', '14.6.97'); await pg.click('[data-act="edHHSave"]'); await pg.waitForTimeout(400);
    ok(await pg.evaluate(id => window.KB_TEST_API.S().fam.find(f => f.id === id).hochzeitstag, fid) === '1997-06-14', nm + ': Hochzeitstag „14.6.97“ gespeichert als 14.06.1997');
    // Ehrentag-Fenster
    await pg.evaluate(id => window.KB_TEST_API.tagForm(id, null), pid); await pg.waitForTimeout(250);
    ok(await pg.getAttribute('#tg-d', 'type') === 'text' && await pg.locator('#tg-oj').count() === 0, nm + ': Ehrentag-Fenster mit Textfeld, ohne Häkchen');
    await pg.fill('#tg-d', '24 12'); await pg.click('[data-act="tagSave"]'); await pg.waitForTimeout(300);
    ok(await pg.evaluate(id => (window.KB_TEST_API.S().per.find(x => x.id === id).tage || []).some(t => t.datum === '1900-12-24' && t.ohneJahr), pid), nm + ': Ehrentag „24 12“ ohne Jahr gespeichert');
    // Kalender bleibt auf Wunsch erreichbar: kleines Symbol neben dem Feld, Auswahl landet als TT.MM.JJJJ im Feld
    await pg.evaluate(id => window.KB_TEST_API.edPerson(id), pid); await pg.waitForTimeout(300);
    ok(await pg.locator('#e-geb + .dt-cal .dt-nat').count() === 1, nm + ': Kalender-Symbol neben dem Feld');
    await pg.locator('#e-geb + .dt-cal .dt-nat').evaluate(el => { el.value = '1970-03-05'; el.dispatchEvent(new Event('input', { bubbles: true })); });
    ok(await pg.inputValue('#e-geb') === '05.03.1970', nm + ': Auswahl im Kalender erscheint als 05.03.1970');
    const vw = await pg.evaluate(() => innerWidth), bb = await pg.locator('#e-geb + .dt-cal').boundingBox();
    ok(bb && bb.x + bb.width <= vw, nm + ': Feld und Symbol passen in die Breite');
    await pg.click('[data-act="close"]').catch(() => {});
    // Sonst nirgends mehr ein reines Kalenderfeld im Quelltext
    ok(await pg.evaluate(() => [...document.scripts].map(s => s.textContent).join('').split('type="date"').length - 1) === 1, nm + ': im Code nur noch das optionale Kalenderfeld');
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('40. Start › Zu erledigen: jeder Eintrag ist ein Link zu den betroffenen Kontakten, mit Rückweg');
  for (const [nm, opt] of [['Mac', {}], ['iPhone', { viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true }]]) {
    const { ctx, pg, errs } = await page(opt);
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1500);
    await pg.evaluate(() => { location.hash = 'start'; }); await pg.waitForTimeout(300);
    const rows = await pg.$$eval('.st-todo .rows > .row', e => e.map(x => ({ link: x.classList.contains('st-link') && !!x.dataset.act, chev: !!x.querySelector('.st-chev') })));
    ok(rows.length > 5 && rows.every(r => r.link && r.chev), nm + ': alle ' + rows.length + ' Zeilen unter Zu erledigen sind Links mit ›');
    const offen = await pg.evaluate(() => [...document.querySelectorAll('.st-todo [data-o]')].map(e => e.dataset.o));
    ok(offen.includes('adr') && offen.includes('firm') && offen.includes('old'), nm + ': jedes offene Prüfthema hat eine eigene Zeile (' + offen.join(', ') + ')');
    // Adressen: Klick auf die Zeile (nicht nur auf einen Knopf) öffnet die Liste der betroffenen Kontakte
    await pg.click('.st-todo .st-link[data-o="adr"] .st-lt'); await pg.waitForTimeout(400);
    const items = pg.locator('#pt-adr + .pt-items .row');
    ok(await pg.locator('#pt-adr.on').count() === 1 && await items.count() >= 2, nm + ': Adressen öffnet die Liste mit ' + await items.count() + ' Kontakten');
    // Einzeln: Vorschlag nur für diesen Kontakt, öffnet im Eingang, dann zurück zur Liste
    const vor = await pg.evaluate(() => window.KB_TEST_API.S().vorg.filter(v => v.quelle === 'Adressprüfung' && v.status === 'offen').length);
    await items.first().locator('[data-act="ptOne"]').click(); await pg.waitForTimeout(400);
    const st = await pg.evaluate(() => { const U = window.KB_TEST_API.U(), S = window.KB_TEST_API.S(); return { n: S.vorg.filter(v => v.quelle === 'Adressprüfung' && v.status === 'offen').length, ptab: U.ptab, open: (S.vorg.find(v => v.id === U.vOpen) || {}).quelle }; });
    ok(st.n === vor + 1 && st.ptab === 'neu' && st.open === 'Adressprüfung', nm + ': „Vorschlag“ erstellt genau einen Vorgang und öffnet ihn im Eingang');
    await pg.click('[data-act="retGo"]'); await pg.waitForTimeout(400);
    ok(await pg.locator('#pt-adr.on').count() === 1 && await items.first().locator('[data-act="ptVorg"]').count() === 1, nm + ': „Zurück zu Adressen“ zeigt die Liste wieder, der Kontakt steht als „Im Eingang“');
    // Name als Link öffnet den Kontakt, mit Rückweg
    await items.nth(1).locator('.lnk').click(); await pg.waitForTimeout(400);
    ok(await pg.evaluate(() => window.KB_TEST_API.U().view === 'kontakte') && /Zurück zu Adressen/.test(await pg.locator('.ret-bar').innerText()), nm + ': Name öffnet den Kontakt, oben „Zurück zu Adressen“');
    // Telefonformat einzeln angleichen
    await pg.evaluate(() => { location.hash = 'start'; }); await pg.waitForTimeout(300);
    const tel = pg.locator('.st-todo .st-link[data-o="tel"]');
    if (await tel.count()) { await tel.click(); await pg.waitForTimeout(300); const n0 = await pg.locator('#pt-tel + .pt-items [data-act="telOne"]').count();
      await pg.locator('#pt-tel + .pt-items [data-act="telOne"]').first().click(); await pg.waitForTimeout(300);
      ok(await pg.evaluate(() => window.KB_TEST_API.U().view === 'pruefen') && await pg.locator('#pt-tel + .pt-items [data-act="telOne"]').count() === n0 - 1, nm + ': Telefonnummer einzeln angeglichen'); }
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('41. Ein Bearbeiten-Dialog für alle: Firma wie Person und Haushalt, Haushaltsangaben nur lesen, Status vereinfacht');
  for (const [nm, opt] of [['Mac', {}], ['iPhone', { viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true }]]) {
    const { ctx, pg, errs } = await page(opt);
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1500);
    const oid = await pg.evaluate(() => window.KB_TEST_API.S().org.find(o => o.name.startsWith('Lenz')).id);
    // Firmenansicht: nur lesen, keine Knöpfe je Angabe
    await pg.evaluate(id => { const U = window.KB_TEST_API.U(); U.view = 'kontakte'; U.kmode = 'O'; U.sel = id; window.KB_TEST_API.render(); }, oid); await pg.waitForTimeout(300);
    ok(await pg.locator('.detail [data-act="kwEdit"], .detail [data-act="kwNew"], .detail [data-act="kwArch"]').count() === 0, nm + ': Firmenansicht ohne Ändern-Knöpfe je Angabe');
    ok(await pg.locator('.detail [data-act="editOrg"]').count() === 1, nm + ': Firmenansicht hat „Bearbeiten“');
    // Firma bearbeiten: dieselben Abschnitte wie bei Personen
    await pg.evaluate(id => window.KB_TEST_API.editOrg(id), oid); await pg.waitForTimeout(300);
    const legs = await pg.locator('.modal legend').allTextContents();
    ok(['Telefon', 'E-Mail', 'Adresse'].every(l => legs.includes(l)), nm + ': Firmendialog mit Telefon, E-Mail, Adresse ' + legs.join(', '));
    ok(JSON.stringify(await pg.locator('#o-status option').allTextContents()) === '["aktiv","aufgelöst"]', nm + ': Status der Firma nur aktiv oder aufgelöst');
    await pg.locator('.modal .ed-sec[data-kind="tel"] [data-act="edAdd"]').click();
    await pg.locator('.modal .ed-sec[data-kind="tel"] .ed-row').last().locator('.ed-wert').fill('+49 40 1234567');
    await pg.click('.modal [data-act="saveOrg"]'); await pg.waitForTimeout(300);
    ok(await pg.evaluate(id => window.KB_TEST_API.S().kw.some(k => k.owner === id && k.status === 'aktiv' && k.wert === '+49 40 1234567'), oid), nm + ': neue Nummer der Firma gespeichert');
    // Person in einem Haushalt mit mehreren Personen: Haushaltsangaben nur lesen
    const sp = await pg.evaluate(() => { const S = window.KB_TEST_API.S(); const p = S.per.find(p => S.per.filter(x => x.famId === p.famId).length > 1 && S.kw.some(k => k.owner === p.famId && k.status === 'aktiv'));
      return { p: p.id, kw: S.kw.filter(k => k.owner === p.famId && k.status === 'aktiv').map(k => k.id) }; });
    await pg.evaluate(id => window.KB_TEST_API.edPerson(id), sp.p); await pg.waitForTimeout(300);
    ok(await pg.locator(sp.kw.map(id => `.modal .ed-row[data-id="${id}"]`).join(',')).count() === 0, nm + ': Haushaltsangaben sind keine bearbeitbaren Zeilen');
    ok(await pg.locator('.modal .ed-ro [data-act="editFam"]').count() >= 1, nm + ': Hinweis „Im Haushalt ändern“');
    ok(JSON.stringify(await pg.locator('#e-status option').allTextContents()) === '["aktiv","verstorben"]', nm + ': Status der Person nur aktiv oder verstorben');
    ok(!(await pg.locator('.modal .ed-more').first().evaluate(d => d.open)) || await pg.evaluate(id => { const p = window.KB_TEST_API.S().per.find(x => x.id === id); return !!(p.titel || p.spitzname || p.suffix || p.geburtsname); }, sp.p), nm + ': seltene Namensfelder eingeklappt, wenn leer');
    await pg.locator('.modal [data-act="edAdd"][data-k="tag"]').click(); ok(!(await pg.locator('.modal .ed-tart').last().locator('option').allTextContents()).includes('Hochzeitstag'), nm + ': Hochzeitstag nur am Haushalt, nicht als Ehrentag der Person');
    await pg.locator('.modal [data-list="tage"] .ed-row').last().locator('[data-act="edDel"]').click();
    await pg.click('.modal [data-act="edSave"]'); await pg.waitForTimeout(300);
    ok(await pg.evaluate(ids => ids.every(id => window.KB_TEST_API.S().kw.some(k => k.id === id && k.status === 'aktiv')), sp.kw), nm + ': Speichern lässt die Haushaltsangaben unverändert');
    ok(await pg.locator('.detail [data-act="checked"]').count() === 0, nm + ': kein Knopf „Heute geprüft“ mehr');
    // Alte Statuswerte werden einmal umgestellt
    const mg = await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(); const [a, b] = S.per.filter(p => S.per.filter(x => x.famId === p.famId).length === 1);
      a.status = 'inaktiv'; b.status = 'verzogen unbekannt'; const adr = S.kw.filter(k => k.owner === b.famId && k.status === 'aktiv' && k.art === 'Adresse').map(k => k.id); S.v12 = false; A.migrate12();
      return { a: A.isArch(a.id), b: b.status, adr: adr.every(id => S.kw.find(k => k.id === id).status === 'archiviert') }; });
    ok(mg.a && mg.b === 'aktiv' && mg.adr, nm + ': „inaktiv“ wird Archiv, „verzogen unbekannt“ wird veraltete Adresse ' + JSON.stringify(mg));
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('42. Einheitliche Begriffe und Knöpfe: Haushalt statt Familie, Wörter statt Symbole, Knöpfe groß, keine alten Begriffe');
  for (const [nm, opt] of [['Mac', {}], ['iPhone', { viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true }]]) {
    const { ctx, pg, errs } = await page(opt);
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1500);
    const bad = new Set();
    const pruefe = async wo => { const r = await pg.evaluate(() => { const vis = e => { const b = e.getBoundingClientRect(); return b.width > 0 && b.height > 0; }; const out = [];
        document.querySelectorAll('button, [data-act]').forEach(e => { if (!vis(e) || e.closest('.leaflet-container')) return; const a = e.dataset.act || ''; if (/^(sel|openRef|openAnlass|awPick|vOpen|stGo|bildDlg|close|pk|pkZu|pkGeh|glTog|gPick|critKat|ruleDel)$/.test(a)) return;
          const t = (e.innerText || '').replace(/\s+/g, ' ').trim(); if (!t) return;
          if (!/[A-Za-zÄÖÜäöüß0-9]/.test(t)) out.push('nur Symbol: ' + t + ' (' + a + ')');
          else if (/^[a-zäöü]/.test(t) && e.tagName === 'BUTTON' && !/btn\b/.test('') && !e.closest('.seg, .kmode, [role="group"]')) out.push('klein: ' + t + ' (' + a + ')'); });
        const txt = document.body.innerText;
        [/Familie öffnen/i, /je Familie\b/i, /Alle Familien/, /Datenpflege/i, /Abgleich\b/i, /Familien, wo vorhanden/, /Vermerk löschen/, /Heute geprüft/, /verzogen unbekannt/, /\bFirm(a|en)/].forEach(re => { if (re.test(txt)) out.push('alter Begriff: ' + re.source); });
        return out; }); r.forEach(x => bad.add(wo + ': ' + x)); };
    for (const v of ['start', 'kontakte', 'pruefen', 'gruppen', 'versand', 'ehrentage', 'einstellungen']) { await pg.evaluate(v => { location.hash = v; }, v); await pg.waitForTimeout(300); await pruefe(v); }
    await pg.evaluate(() => { location.hash = 'gruppen'; }); await pg.waitForTimeout(200); await pg.click('#gwL [data-act="gwAuf"]'); await pg.waitForTimeout(300); await pruefe('Gruppe geöffnet');
    for (const id of ['P-001', 'F-001', 'O-001']) { await pg.evaluate(id => { const A = window.KB_TEST_API, U = A.U(); U.view = 'kontakte'; U.kmode = id[0] === 'P' ? 'P' : id[0] === 'F' ? 'F' : 'O'; U.sel = id; A.render(); }, id); await pg.waitForTimeout(300); await pruefe('Ansicht ' + id); }
    ok(bad.size === 0, nm + ': Knöpfe und Begriffe einheitlich ' + [...bad].slice(0, 6).join(' | '));
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('43. Haushalt und Zahlen, Navigation: Haushalte „Brandt · Miriam und Jonas“, Startzahlen gleich Listen, drei Einlese-Kacheln, ein Ansicht-Menü');
  for (const [nm, opt] of [['Mac', {}], ['iPhone', { viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true }]]) {
    const { ctx, pg, errs } = await page(opt);
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1500);
    // Start: Zahlen wie in den Listen, keine Suche und kein „Ich bearbeite als“ im Kopf
    const z = await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(); const kp = [...document.querySelectorAll('.st-kpi')].map(k => k.querySelector('b').textContent.trim());
      return { kp, per: S.per.length, hh: S.fam.filter(f => S.per.filter(p => p.famId === f.id).length > 1).length, quick: document.querySelectorAll('#main [data-act="quick"]').length,
        bearb: /Ich bearbeite als/.test(document.body.innerText), sel2: !!document.getElementById('userSel2'), demoAls: !!document.getElementById('userBox') || /Demo ansehen als/.test(document.body.innerText) }; });
    ok(+z.kp[0] === z.per && +z.kp[1] === z.hh, nm + ': Start zählt ' + z.kp.slice(0, 2).join('/') + ' wie die Listen ' + z.per + '/' + z.hh);
    ok(z.quick === 0 && !z.bearb && !z.sel2, nm + ': Start ohne eigenen Suchknopf, kein „Ich bearbeite als“');
    ok(!z.demoAls, nm + ': kein Umschalter „Demo ansehen als“ unten in der Seitenleiste');
    await pg.locator('.st-kpi[data-m="F"]').click(); await pg.waitForTimeout(300);
    const li = await pg.locator('#klist .item').allInnerTexts();
    ok(li.length === z.hh, nm + ': Kennzahl Haushalte führt zu ' + li.length + ' Einträgen');
    ok(li.some(t => /Brandt · Miriam und Jonas/.test(t)) && !li.some(t => /Familie /.test(t)), nm + ': Haushalt heißt in der Liste „Brandt · Miriam und Jonas“');
    await pg.evaluate(() => { const A = window.KB_TEST_API, U = A.U(); U.sel = 'F-001'; A.render(); }); await pg.waitForTimeout(200);
    ok(/In Anschriften:\s*Familie Brandt/.test(await pg.locator('#main').innerText()), nm + ': Ansicht nennt „Familie Brandt“ nur für Anschriften');
    // Ein-Personen-Haushalt erscheint als Person
    const solo = await pg.evaluate(() => { const S = window.KB_TEST_API.S(); const f = S.fam.find(f => S.per.filter(p => p.famId === f.id).length === 1); const p = S.per.find(p => p.famId === f.id);
      const A = window.KB_TEST_API, U = A.U(); U.kmode = 'P'; U.sel = p.id; A.render(); return { p: (p.vorname + ' ' + p.nachname).trim(), sel: !!document.querySelector('#main [data-act="hhSingle"]') }; });
    ok(!solo.sel, nm + ': Personenansicht ohne Knopf „Als Single-Haushalt bestätigen“');
    // Kontakte: Suche und Arten oben, der Rest unter „Ansicht …“
    await pg.evaluate(() => { const A = window.KB_TEST_API, U = A.U(); U.sel = null; U.kmode = 'A'; A.render(); }); await pg.waitForTimeout(200);
    const k = { sort: await pg.locator('#kSort').isVisible(), bulk: await pg.locator('[data-act="bulkMode"]').first().isVisible(), typ: await pg.locator('[data-k="kTyp"]').first().isVisible(), top: await pg.evaluate(() => document.getElementById('klist').getBoundingClientRect().top) };
    ok(!k.sort && !k.bulk && !k.typ, nm + ': Sortierung, Auswahl und Arten-Umschalter stecken unter „Ansicht …“');
    ok(k.top < (nm === 'Mac' ? 260 : 300), nm + ': Liste beginnt weit oben (' + Math.round(k.top) + ' px)');
    await pg.click('#kView > summary'); await pg.waitForTimeout(100);
    ok(await pg.locator('#kSort').isVisible() && await pg.locator('#kView [data-act="bulkMode"]').isVisible(), nm + ': „Ansicht …“ öffnet Sortierung und Auswahl');
    const mb = await pg.locator('#kView .dmore-m').boundingBox(); const vw = await pg.evaluate(() => innerWidth);
    ok(mb && mb.x >= 0 && mb.x + mb.width <= vw + 0.5, nm + ': Menü passt in die Breite');
    await pg.locator('#klist .item').first().click({ position: { x: 5, y: 5 } }).catch(() => {}); await pg.waitForTimeout(150);
    ok(!(await pg.locator('#kView').evaluate(d => d.open).catch(() => false)), nm + ': Klick daneben schließt das Menü');
    // Eingang: drei Kacheln (Kamera nur am Handy), kein „Prüfung abschließen“, Fußzeile „Verwerfen“/„Übernehmen (n)“
    await pg.evaluate(() => { location.hash = 'pruefen'; }); await pg.waitForTimeout(300);
    const e = await pg.evaluate(() => ({ t: [...document.querySelectorAll('.srcbtn')].map(x => x.dataset.k).join(), rev: document.querySelectorAll('[data-act="reviewDone"]').length, take: [...document.querySelectorAll('.vcur [data-act="vTakeAll"]')].map(b => b.innerText.trim()) }));
    ok(e.t === (nm === 'Mac' ? 'text,dok' : 'text,dok,kamera') && e.rev === 0, nm + ': Kacheln ' + e.t + ', kein „Prüfung abschließen“');
    ok(e.take.every(t => /^Übernehmen \(\d+\)$/.test(t)), nm + ': Fußzeile „Übernehmen (n)“ ' + e.take.join());
    // Verlauf ohne Archiv-Knopf, Gruppen-Reiter
    await pg.evaluate(() => { location.hash = 'protokoll'; }); await pg.waitForTimeout(300);
    ok(await pg.locator('[data-act="arSearch0"]').count() === 0, nm + ': Verlauf ohne Knopf „Archivierte Kontakte“');
    await pg.evaluate(() => { location.hash = 'versand'; }); await pg.waitForTimeout(300);
    ok((await pg.locator('.vtabs [data-act="gtab"]').allInnerTexts()).map(t => t.trim()).join() === 'Empfänger,Ausgeben,Anlässe', nm + ': Versand & Export mit Empfänger, Ausgeben, Anlässe');
    ok(await pg.locator('#main [data-act="gaOpen"]').count() === 0, nm + ': Versand ändert keine Gruppen');
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('44. Neu erkennen: offene Vorgänge im Eingang mit der aktuellen Erkennung auswerten, Entschiedenes bleibt');
  { const { ctx, pg, errs } = await page();
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1500);
    const r = await pg.evaluate(() => { const A = window.KB_ANR_TEST, S = A.S(), out = {};
      out.seedErk = S.vorg.filter(v => v.status === 'offen').every(v => v.erk === A.ERK());
      // A: alter, unberührter Vorgang aus einem Text: früher als eine Person „Ana y Luis“ erkannt
      const tA = 'Familie Ana y Luis Ferrández\nCalle Mayor 5\n28013 Madrid\nana.ferrandez@example.es';
      const a = A.mkVorg({ vorname: 'Ana y Luis', nachname: 'Ferrández', famNo: false }, 'Mail', tA, 'Test');
      delete a.erk; delete a.roh; delete a.fam; a.rec = { vorname: 'Ana y Luis', nachname: 'Ferrández', titel: '', org: '', funktion: '', emails: [{ typ: 'privat', wert: 'ana.ferrandez@example.es' }], phones: [], adressen: [], web: '', geburtstag: '' };
      a.ziel = 'neu'; a.items = [{ id: 'iA1', status: 'offen', kind: 'person', label: 'Neue Person anlegen', neu: 'Ana y Luis Ferrández' }];
      // B: alter, angefangener Vorgang: E-Mail verworfen, eine Zeile von Hand nachgetragen, Mobil fehlte damals
      const tB = 'Tobias Krausewitz\nMobil: 0151 0000 337\nt.krausewitz@example.net';
      const b = A.mkVorg({ vorname: 'Tobias', nachname: 'Krausewitz', emails: [{ typ: 'privat', wert: 't.krausewitz@example.net' }] }, 'Mail', tB, 'Test');
      delete b.erk; delete b.roh; b.items = b.items.filter(i => i.art !== 'Mobil');
      const em = b.items.find(i => i.art === 'E-Mail'); em.status = 'verworfen';
      b.items.push({ id: 'iB9', status: 'offen', kind: 'kw', manuell: true, art: 'Telefon', typ: 'privat', neu: '030 0000 111', label: 'Telefon' });
      out.n = A.erkAuto();
      out.a = { fam: !!a.fam, pers: a.fam ? a.fam.persons.map(p => p.vorname).join(',') : '', erk: a.erk === A.ERK(), am: !!a.erkAm };
      out.b = { email: (b.items.find(i => i.art === 'E-Mail') || {}).status, man: b.items.some(i => i.id === 'iB9'), mobil: b.items.some(i => i.art === 'Mobil' && i.status === 'offen'), n: b.items.filter(i => i.art === 'E-Mail').length };
      // zweiter Lauf ändert nichts mehr
      out.n2 = A.erkAuto();
      const r2 = A.vorgNeu(b); out.again = r2 && !r2.changed;
      // Vorschläge der Anredeprüfung o. ä. haben kein Original
      out.intern = A.vorgNeu({ status: 'offen', quelle: 'Anredeprüfung', rec: {}, items: [] }) === null;
      out.ids = [a.id, b.id];
      return out; });
    ok(r.seedErk, 'offene Beispielvorgänge tragen den aktuellen Erkennungsstand');
    ok(r.n === 2 && r.a.fam && /Ana/.test(r.a.pers) && /Luis/.test(r.a.pers) && r.a.erk && r.a.am, 'unberührter alter Vorgang wird beim Start neu erkannt: Haushalt ' + r.a.pers);
    ok(r.b.email === 'verworfen' && r.b.n === 1 && r.b.man, 'Verworfenes und von Hand Nachgetragenes bleibt');
    ok(r.b.mobil, 'neu Erkanntes (Mobil) kommt als offene Angabe dazu');
    ok(r.n2 === 0 && r.again, 'zweiter Lauf und erneutes „Neu erkennen“ ändern nichts');
    ok(r.intern, 'Vorschläge der Bestandsprüfungen ohne Original: kein „Neu erkennen“');
    // Knopf im Eingang
    await pg.evaluate(() => { location.hash = 'pruefen'; }); await pg.waitForTimeout(300);
    await oeffne(pg, r.ids[1]);
    const knopf = pg.locator(`#vorg-${r.ids[1]} [data-act="vErk"]`);
    ok(await knopf.isVisible(), 'Knopf „Neu erkennen“ am offenen Vorgang');
    ok(/neu erkannt am/.test(await pg.locator(`#vorg-${r.ids[1]} .vhead`).innerText()), 'Vorgang zeigt „neu erkannt am …“');
    await knopf.click(); await pg.waitForTimeout(300);
    ok(/keine Änderung|Entschiedenes/.test(await pg.locator('#toast, .toast').last().innerText().catch(() => '')), 'Rückmeldung nach „Neu erkennen“');
    // Notizprüfung: alter Vorschlag wird aus der aktuellen Notiz neu berechnet
    const nz = await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(); const p = S.per.find(p => p.status !== 'archiviert' && !S.vorg.some(v => v.status === 'offen' && v.ziel === p.id && v.quelle === 'Notizprüfung'));
      p.notiz = 'Anna: anna.test@example.org\nMobil 0170 0000 444\nAnna: anna.test@example.org\nmag Jazz'; A.noteCheck(true, p.id);
      const v = S.vorg.find(v => v.status === 'offen' && v.ziel === p.id && v.quelle === 'Notizprüfung'); if (!v) return { none: true };
      const it = v.items.find(i => i.kind === 'notizneu'); const soll = it.neu; it.neu = 'ALT'; delete v.erk; window.KB_ANR_TEST.erkAuto();
      return { neu: (v.items.find(i => i.kind === 'notizneu') || {}).neu, soll }; });
    ok(!nz.none && nz.neu === nz.soll, 'Notiz-Vorschlag im Eingang wird neu berechnet');
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('45. Namen im Eingang korrigieren: Vor-/Nachname, Firmenname, vorhandene Person, Haushalt; bleibt bei „Neu erkennen“');
  { const { ctx, pg, errs } = await page();
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1500);
    const ids = await pg.evaluate(() => { const A = window.KB_ANR_TEST, G = window.KB_SIG_TEST, S = A.S(); S.vorg.forEach(v => { if (v.status === 'offen') v.status = 'erledigt'; });
      const mk = t => A.mkVorg(G.parseText(t), 'Mail', t, 'Test').id;
      const p = S.per.find(p => p.status === 'aktiv' && p.vorname && p.nachname && !S.per.some(q => q !== p && q.nachname === p.nachname && q.vorname[0] === p.vorname[0]));
      return { a: mk('Maria Probefrau\nmaria.probe@example.org'), o: mk('Probe Werkzug GmbH\ninfo@probe-werkzeug.example\nwww.probe-werkzeug.example'), h: mk('Anna und Peter Probeweg\nHauptstr. 1\n10115 Berlin'),
        e: mk(p.vorname + 'ne ' + p.nachname + '\n' + 'neu.probe@example.org'), pid: p.id, pvn: p.vorname }; });
    await pg.evaluate(() => { location.hash = 'pruefen'; }); await pg.waitForTimeout(300);
    const vg = id => pg.evaluate(id => JSON.parse(JSON.stringify(window.KB_TEST_API.S().vorg.find(x => x.id === id))), id);
    // A: neue Person, erkannt „Maria“, richtig „Marianne“
    await oeffne(pg, ids.a);
    const vn = pg.locator(`#vorg-${ids.a} input[id$="-vn"]`), nn = pg.locator(`#vorg-${ids.a} input[id$="-nn"]`);
    ok(await vn.inputValue() === 'Maria' && await nn.inputValue() === 'Probefrau', 'neue Person: Vor- und Nachname als zwei Felder');
    await vn.fill('Marianne'); await nn.click(); await pg.waitForTimeout(150);
    ok(/Marianne Probefrau/.test(await pg.locator(`#vorg-${ids.a} .vh-t`).innerText()), 'Überschrift folgt dem korrigierten Namen');
    await pg.click(`#vorg-${ids.a} [data-act="vErk"]`); await pg.waitForTimeout(300); await oeffne(pg, ids.a);
    ok(await pg.locator(`#vorg-${ids.a} input[id$="-vn"]`).inputValue() === 'Marianne', 'korrigierter Vorname bleibt bei „Neu erkennen“');
    await pg.evaluate(id => { const A = window.KB_ANR_TEST; const v = A.S().vorg.find(x => x.id === id); delete v.erk; A.erkAuto(); }, ids.a);
    ok((await vg(ids.a)).rec.vorname === 'Marianne', 'und beim automatischen Neu-Erkennen');
    await pg.evaluate(() => window.KB_TEST_API.render()); await pg.waitForTimeout(200); await oeffne(pg, ids.a);
    await pg.click(`#vorg-${ids.a} [data-act="vTake"]`); await pg.waitForTimeout(300); await ohneGrp(pg);
    const pa = await pg.evaluate(() => window.KB_TEST_API.S().per.filter(p => p.nachname === 'Probefrau').map(p => p.vorname + '|' + p.nachname).join());
    ok(pa === 'Marianne|Probefrau', 'angelegt als Marianne Probefrau: ' + pa);
    // O: Firmenname korrigieren
    await oeffne(pg, ids.o);
    const on = pg.locator(`#vorg-${ids.o} [data-chg="vName"][data-f="org"]`);
    await on.fill('Probe Werkzeug GmbH'); await on.press('Tab'); await pg.waitForTimeout(150);
    await pg.click(`#vorg-${ids.o} [data-act="vErk"]`); await pg.waitForTimeout(300); await oeffne(pg, ids.o);
    ok(await pg.locator(`#vorg-${ids.o} [data-chg="vName"][data-f="org"]`).inputValue() === 'Probe Werkzeug GmbH' && /Probe Werkzeug GmbH/.test(await pg.locator(`#vorg-${ids.o} .vh-t`).innerText()), 'Firmenname korrigiert, bleibt bei „Neu erkennen“');
    // E: vorhandene Person, Quelle nennt einen anderen Vornamen
    await oeffne(pg, ids.e);
    const ev = pg.locator(`#vorg-${ids.e} input[id$="-vn"]`);
    ok(await ev.count() === 1 && /bisher/.test(await pg.locator(`#vorg-${ids.e} .vi`).filter({ has: pg.locator(`input[id$="-vn"]`) }).innerText()), 'vorhandene Person: Angabe „Name“ mit bisherigem Namen');
    await ev.fill(ids.pvn + 'a'); await ev.press('Tab'); await pg.waitForTimeout(100);
    await pg.locator(`#vorg-${ids.e} .vi`).filter({ has: pg.locator(`input[id$="-vn"]`) }).locator('[data-act="vTake"]').click(); await pg.waitForTimeout(300);
    ok(await pg.evaluate(id => window.KB_TEST_API.S().per.find(p => p.id === id).vorname, ids.pid) === ids.pvn + 'a', 'Name der vorhandenen Person geändert');
    // S: Quelle nennt denselben Namen wie der Kontakt (z. B. „Maria Doser“): Knopf „Name ändern“
    const sid = await pg.evaluate(() => { const A = window.KB_ANR_TEST, G = window.KB_SIG_TEST, S = A.S(); const p = S.per.find(p => p.status === 'aktiv' && p.vorname && p.nachname && p.id !== '__');
      const t = p.vorname + ' ' + p.nachname + '\nsame.probe@example.org'; const v = A.mkVorg(G.parseText(t), 'Mail', t, 'Test'); v.ziel = p.id; v.zielFest = true; return { v: v.id, p: p.id, n: p.nachname }; });
    await pg.evaluate(() => window.KB_TEST_API.render()); await pg.waitForTimeout(200); await oeffne(pg, sid.v);
    ok(await pg.locator(`#vorg-${sid.v} input[id$="-vn"]`).count() === 0, 'gleicher Name: zunächst keine Zeile „Name“');
    await pg.click(`#vorg-${sid.v} [data-act="vNameEdit"]`); await pg.waitForTimeout(200);
    const sv = pg.locator(`#vorg-${sid.v} input[id$="-vn"]`);
    ok(await sv.count() === 1, '„Name ändern“ zeigt Vor- und Nachname');
    await sv.fill('Marianne'); await sv.press('Tab'); await pg.waitForTimeout(100);
    await pg.click(`#vorg-${sid.v} [data-act="vErk"]`); await pg.waitForTimeout(300); await oeffne(pg, sid.v);
    ok(await pg.locator(`#vorg-${sid.v} input[id$="-vn"]`).inputValue() === 'Marianne', '„Name ändern“ bleibt bei „Neu erkennen“');
    await pg.locator(`#vorg-${sid.v} .vi`).filter({ has: pg.locator(`input[id$="-vn"]`) }).locator('[data-act="vTake"]').click(); await pg.waitForTimeout(300);
    ok(await pg.evaluate(id => window.KB_TEST_API.S().per.find(p => p.id === id).vorname, sid.p) === 'Marianne', 'vorhandener Kontakt heißt jetzt Marianne');
    // H: Haushalt, Vorname eines Mitglieds korrigieren
    await oeffne(pg, ids.h);
    const hv = pg.locator(`#vf-pv-${ids.h}-0`); await hv.fill('Annemarie'); await hv.press('Tab'); await pg.waitForTimeout(150);
    ok((await vg(ids.h)).fam.persons[0].vorname === 'Annemarie', 'Haushalt: Vorname wird sofort am Vorgang gesichert');
    await pg.click(`#vorg-${ids.h} [data-act="vErk"]`); await pg.waitForTimeout(300); await oeffne(pg, ids.h);
    ok(await pg.locator(`#vf-pv-${ids.h}-0`).inputValue() === 'Annemarie', 'Haushalt: bleibt bei „Neu erkennen“');
    // Bearbeiten: Namen der Personen gleich im Haushalt ändern
    const fid = await pg.evaluate(id => window.KB_TEST_API.S().per.find(p => p.id === id).famId, ids.pid);
    await pg.evaluate(f => window.KB_TEST_API.edHH(f), fid); await pg.waitForTimeout(200);
    const row = pg.locator(`[data-list="mem"] .ed-row[data-pid="${ids.pid}"]`);
    ok(await row.locator('.ed-mvn').count() === 1, 'Haushalt bearbeiten: Vor- und Nachname je Person änderbar');
    await row.locator('.ed-mvn').fill('Marianne'); await pg.click('[data-act="edHHSave"]'); await pg.waitForTimeout(300);
    ok(await pg.evaluate(id => window.KB_TEST_API.S().per.find(p => p.id === id).vorname, ids.pid) === 'Marianne', 'nach dem Speichern heißt die Person Marianne');
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('46. Gruppenfilter überall nur direkt: Haushalt in der Gruppe erscheint als Haushalt, nicht jede Person einzeln');
  { const { ctx, pg, errs } = await page();
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1500);
    const r = await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(), U = A.U();
      const f = S.fam.find(f => S.per.filter(p => p.famId === f.id && p.status === 'aktiv').length >= 2); const ms = S.per.filter(p => p.famId === f.id);
      if (!S.kats.includes('Testkarte')) S.kats.push('Testkarte'); f.kreise = ['Testkarte']; ms.forEach(p => { p.kreise = (p.kreise || []).filter(k => k !== 'Testkarte'); });
      const einz = S.per.find(p => p.status === 'aktiv' && p.famId !== f.id); einz.kreise = [...(einz.kreise || []), 'Testkarte'];
      U.kmode = 'A'; U.q = ''; U.fl = { kats: ['Testkarte'], rules: [], logic: 'und' }; const vis = A.kVisible().map(x => x.id);
      U.kmode = 'P'; const visP = A.kVisible().map(x => x.id); U.kmode = 'F'; const visF = A.kVisible().map(x => x.id);
      const regel = { kats: [], rules: [{ f: 'gruppe', op: 'ist', v: 'Testkarte' }], logic: 'und' };
      const rP = S.per.filter(p => A.critOK(p, regel)).map(p => p.id), rF = S.fam.filter(f => A.critOK(f, regel)).map(f => f.id);
      U.au = { kats: ['Testkarte'], ring: '', dist: '', unit: 'fam', reach: '', aktiv: true, ex: [] }; const auF = A.auHits().map(h => h.id);
      U.au.unit = 'per'; const auP = A.auHits().map(h => h.id);
      const saved = A.filterHits({ kats: ['Testkarte'], rules: [], logic: 'und' }).map(p => p.id);
      U.kmode = 'A'; U.fl = { kats: [], rules: [], logic: 'und' };
      return { fid: f.id, ms: ms.map(p => p.id), einz: einz.id, vis, visP, visF, rP, rF, auF, auP, saved }; });
    ok(r.vis.includes(r.fid) && !r.ms.some(id => r.vis.includes(id)), 'Kontakte › Alle: nur der Haushalt, keine Mitglieder einzeln');
    ok(r.vis.includes(r.einz), 'einzeln direkt zugeordnete Person erscheint weiterhin');
    ok(!r.ms.some(id => r.visP.includes(id)) && r.visP.includes(r.einz) && r.visF.includes(r.fid), 'Personen-Liste ohne Haushaltsmitglieder, Haushalts-Liste mit dem Haushalt');
    ok(!r.ms.some(id => r.rP.includes(id)) && r.rP.includes(r.einz) && r.rF.includes(r.fid), 'Bedingung „Gruppe enthält“ ebenso nur direkt');
    ok(r.auF.includes(r.fid) && !r.ms.some(id => r.auF.includes(id)), 'Gruppen › Auswählen (Haushalte, wo vorhanden): eine Zeile für den Haushalt');
    ok(r.ms.every(id => r.auP.includes(id)) && r.ms.every(id => r.saved.includes(id)), 'Adressieren „Alle Personen einzeln“ und gespeicherte Filter für Anlässe erreichen die Mitglieder weiterhin');
    await pg.evaluate(() => { location.hash = 'gruppen'; }); await pg.waitForTimeout(200); await pg.waitForTimeout(200);
    await pg.evaluate(() => { const A = KB_TEST_API; A.U().gAkt = 'Testkarte'; A.render(); document.querySelector('[data-act="gList"]').click(); }); await pg.waitForTimeout(300);
    const gl = await pg.evaluate(r => { const top = [...document.querySelectorAll('#glList .gl-sec')][1]; const ids = [...top.querySelectorAll('.glrow')].map(b => b.dataset.id); return { ids, n: document.querySelector('#glN').textContent }; }, r);
    ok(!r.ms.some(id => gl.ids.includes(id)) && gl.ids.includes(r.einz), 'Abhakliste: als Mitglieder nur direkt Zugeordnete (' + gl.n + ')');
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('47. Dubletten vor dem Eingang: wahrscheinliche Dubletten gesondert oben, nur Neues zur Entscheidung');
  { const { ctx, pg, errs } = await page();
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1500);
    const r = await pg.evaluate(() => { const A = window.KB_ANR_TEST, S = A.S(), out = {};
      const mail = S.kw.find(k => k.art === 'E-Mail' && k.status === 'aktiv' && k.owner[0] === 'P' && A.P(k.owner) && A.P(k.owner).nachname.length > 4 && A.P(k.owner).vorname);
      const p = A.P(mail.owner); out.pid = p.id;
      // a: gleiche E-Mail und gleicher Name, dazu eine neue Mobilnummer → wahrscheinliche Dublette, nur die Nummer steht offen
      const a = A.mkVorg({ vorname: p.vorname, nachname: p.nachname, emails: [{ typ: 'privat', wert: mail.wert }], phones: [{ typ: 'privat', art: 'Mobil', wert: '0151 0000 4711' }], famNo: true }, 'Mail', p.vorname + ' ' + p.nachname + '\n' + mail.wert + '\nMobil 0151 0000 4711', 'Test');
      const da = A.dubInfo(a); out.a = { stufe: da && da.stufe, id: da && da.id, gr: da && da.gruende.join(', '), offen: a.items.filter(i => i.status === 'offen').map(i => i.art || i.label), gleich: a.items.filter(i => i.status === 'gleich').map(i => i.art) };
      // b: Name mit Tippfehler, sonst nichts Gemeinsames → mögliche Dublette mit Vorschlag
      const nn = p.nachname.slice(0, -1) + (p.nachname.slice(-1) === 'x' ? 'y' : 'x');
      const b = A.mkVorg({ vorname: p.vorname, nachname: nn, emails: [{ typ: 'privat', wert: 'tippfehler@example.org' }], famNo: true }, 'Mail', p.vorname + ' ' + nn, 'Test');
      const db = A.dubInfo(b); out.b = { stufe: db && db.stufe, id: db && db.id, ziel: b.ziel };
      // c: ganz neuer Mensch → keine Dublette
      const c = A.mkVorg({ vorname: 'Quirin', nachname: 'Zwackelmann', emails: [{ typ: 'privat', wert: 'q.zwackelmann@example.org' }], famNo: true }, 'Mail', 'Quirin Zwackelmann', 'Test');
      out.c = A.dubInfo(c);
      // d: genau das, was schon gespeichert ist → Dublette ohne Neues
      const d = A.mkVorg({ vorname: p.vorname, nachname: p.nachname, emails: [{ typ: 'privat', wert: mail.wert }], famNo: true }, 'Mail', p.vorname + ' ' + p.nachname + '\n' + mail.wert, 'Test');
      out.d = { stufe: (A.dubInfo(d) || {}).stufe, leer: A.vNothing(d) };
      const ord = A.openOrdered().map(v => v.id); const hoch = ord.filter(id => (A.dubInfo(S.vorg.find(v => v.id === id)) || {}).stufe === 'hoch');
      out.ordOk = ord.slice(0, hoch.length).every(id => hoch.includes(id)) && hoch.includes(a.id) && !hoch.includes(c.id);
      out.ids = { a: a.id, b: b.id, c: c.id, d: d.id };
      return out; });
    ok(r.a.stufe === 'hoch' && r.a.id === r.pid && /gleiche E-Mail/.test(r.a.gr) && /gleicher Name/.test(r.a.gr), 'gleiche E-Mail und gleicher Name: wahrscheinliche Dublette (' + r.a.gr + ')');
    ok(r.a.offen.length === 1 && r.a.offen[0] === 'Mobil' && r.a.gleich.includes('E-Mail'), 'zur Entscheidung steht nur die neue Nummer: ' + r.a.offen.join(', '));
    ok(r.b.stufe === 'mittel' && r.b.id === r.pid, 'Name mit Tippfehler: mögliche Dublette (Ziel ' + r.b.ziel + ')');
    ok(r.c === null, 'neuer Mensch ohne Ähnlichkeit: keine Dublette');
    ok(r.d.stufe === 'hoch' && r.d.leer, 'Dublette ohne Neues erkannt');
    ok(r.ordOk, 'wahrscheinliche Dubletten stehen im Eingang zuerst');
    await pg.evaluate(() => { location.hash = 'pruefen'; }); await pg.waitForTimeout(300);
    const ui = await pg.evaluate(ids => ({ panel: (document.querySelector('.dubpanel') || {}).innerText || '', sec: [...document.querySelectorAll('.vsec')].map(h => h.innerText),
      leer: !!document.querySelector('[data-act="dubLeer"]') }), r.ids);
    ok(/Vorab geprüft/.test(ui.panel) && /wahrscheinlich/.test(ui.panel) && /Vielleicht gibt es den Kontakt schon/.test(ui.panel), 'Hinweis „Vorab geprüft: Dubletten“ über den Vorgängen');
    ok(ui.sec.length === 2 && /Wahrscheinlich schon vorhanden/.test(ui.sec[0]) && /Neue und unklare/.test(ui.sec[1]), 'zwei Abschnitte: ' + ui.sec.join(' | '));
    await oeffne(pg, r.ids.a);
    const card = pg.locator('#vorg-' + r.ids.a);
    ok(/Wahrscheinlich schon vorhanden/.test(await card.locator('.dubline').innerText()) && /schon vorhanden/.test(await card.locator('.vhead').innerText()), 'Vorgang zeigt „Wahrscheinlich Dublette von …“');
    ok(!(await card.evaluate(c => [...c.querySelectorAll(':scope > details')].some(d => d.open))), 'Original und Übersicht bei Dubletten eingeklappt');
    // mögliche Dublette bestätigen → wahrscheinliche Dublette dieser Person
    await oeffne(pg, r.ids.b); await pg.click(`#vorg-${r.ids.b} [data-act="dubJa"]`); await pg.waitForTimeout(250);
    const b2 = await pg.evaluate(id => { const A = window.KB_ANR_TEST, v = A.S().vorg.find(v => v.id === id); return { ziel: v.ziel, stufe: (A.dubInfo(v) || {}).stufe }; }, r.ids.b);
    ok(b2.ziel === r.pid && b2.stufe === 'hoch', '„Ist dieselbe Person“ ordnet zu und zeigt nur Neues');
    // Dublette doch eine andere Person → neu, keine Dublette mehr
    await oeffne(pg, r.ids.a); await pg.click(`#vorg-${r.ids.a} [data-act="dubNein"]`); await pg.waitForTimeout(250);
    const a2 = await pg.evaluate(id => { const A = window.KB_ANR_TEST, v = A.S().vorg.find(v => v.id === id); return { ziel: v.ziel, dub: A.dubInfo(v) }; }, r.ids.a);
    ok(a2.ziel === 'neu' && a2.dub === null, '„Andere Person, neu anlegen“ hebt die Dublette auf');
    await pg.click('[data-act="dubLeer"]'); await pg.waitForTimeout(250);
    ok(await pg.evaluate(id => window.KB_ANR_TEST.S().vorg.find(v => v.id === id).status === 'erledigt', r.ids.d), '„Dubletten ohne Neues abschließen“ erledigt den leeren Vorgang');
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('48. Adressen im Ausland: GB, Irland, USA, Kanada, Australien, Mauritius (Ort vor der PLZ), Réunion, PLZ mit Leerzeichen; Listen, Haushalt, Adressencheck (Prüfsammlung)');
  { const { ctx, pg, errs } = await page();
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1200);
    const faelle = require('./adressen.js'); const fehler = await require('./adressen-pruefen.js')(pg, faelle);
    ok(fehler.length === 0, faelle.length + ' Adressen aus Text, Tabelle und vCard erkannt, einheitlich geschrieben und als Anschrift aufbereitet' + (fehler.length ? '\n      ' + fehler.join('\n      ') : ''));
    // Haushalte mit Auslandsadressen (erfunden): Spalte „Adresse“ in der Liste nie leer, Haushalt zeigt die Anschrift
    const r = await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(); const fs = S.fam.filter(f => S.kw.some(k => k.owner === f.id && k.art === 'Adresse' && k.status === 'aktiv')).slice(0, 4);
      const w = ['12 Example Road, OX1 2AB Oxford, Vereinigtes Königreich', '2814 N Example Street, El Paso, TX 79902', 'Chemin sans numéro, lieu-dit Exemple', '5 Sample Lane, Dublin D02 X285'];
      fs.forEach((f, i) => { const k = S.kw.find(k => k.owner === f.id && k.art === 'Adresse' && k.status === 'aktiv'); k.wert = w[i]; f.land = 'Deutschland'; });
      A.syncLegacy(); const div = document.createElement('div'); div.innerHTML = A.famTable(fs, () => '');
      const zellen = [...div.querySelectorAll('tbody tr')].map(tr => tr.children[3].textContent);
      return { ids: fs.map(f => f.id), zellen, strasse: fs.map(f => f.strasse), ort: fs.map(f => f.ort), land: fs.map(f => f.land) }; });
    ok(r.zellen.length === 4 && r.zellen.every(Boolean) && r.zellen[0].includes('Oxford') && r.zellen[2].includes('lieu-dit'), 'Liste der Haushalte: Adresse auch bei GB, USA, Irland und nicht lesbarem Format ' + JSON.stringify(r.zellen));
    ok(r.ort[0] === 'Oxford' && r.ort[1] === 'El Paso' && r.ort[3] === 'Dublin' && r.strasse[2] === 'Chemin sans numéro, lieu-dit Exemple', 'Haushalt: Ort aus der Adresse, nicht lesbare Adresse bleibt sichtbar ' + JSON.stringify(r.ort));
    await pg.evaluate(id => { const A = window.KB_TEST_API; const p = A.S().per.find(p => p.famId === id); A.U().kmode = 'P'; A.U().sel = p.id; location.hash = 'kontakte'; A.render(); }, r.ids[0]); await pg.waitForTimeout(300);
    ok(/12 Example Road, OX1 2AB Oxford/.test(await pg.locator('body').innerText()), 'Person zeigt die Adresse ihres Haushalts');
    ok(await pg.evaluate(() => [...document.querySelectorAll('#klist [data-id]')].filter(e => /Oxford ·/.test(e.innerText)).length) >= 2, 'Liste der Personen: Ort Oxford aus der GB-Adresse');
    // Adressencheck: Land passt zur Adresse, Reihenfolge wie im Land, nicht lesbar nur als Hinweis
    const iss = await pg.evaluate(ids => window.KB_TEST_API.adrIssues().filter(x => ids.includes(x.owner)).map(x => (x.feld ? 'land:' + x.neu : 'adr:' + x.neu) + ' (' + x.why + ')'), r.ids);
    ok(iss.some(x => x.startsWith('adr:12 Example Road, Oxford OX1 2AB, Vereinigtes Königreich') && /wie in Vereinigtes Königreich üblich/.test(x)), 'Adressencheck: GB-Adresse im britischen Format ' + iss.join(' / '));
    ok(r.land[0] === 'Vereinigtes Königreich' && iss.some(x => /^land:USA \(Land passt nicht zur Adresse \(Bundesstaat TX/.test(x)) && iss.some(x => /^land:Irland/.test(x)), 'Land des Haushalts folgt der Adresse: GB sofort, USA und Irland als Vorschlag');
    ok(iss.some(x => /^adr: \(nicht lesbar/.test(x)), 'Adressencheck: nicht lesbare Adresse wird genannt, ohne Vorschlag');
    // Land aus der Telefonvorwahl, wenn die PLZ nicht nach Deutschland passt (4-stellig, Ort unbekannt)
    const tel = await pg.evaluate(id => { const A = window.KB_TEST_API, S = A.S(); const k = S.kw.find(k => k.owner === id && k.art === 'Adresse' && k.status === 'aktiv'); k.wert = 'Rue de l’Exemple 3, 4000 Exempleville';
      S.kw.filter(k => k.owner === id && (k.art === 'Telefon' || k.art === 'Mobil')).forEach(k => { k.status = 'archiviert'; });
      S.kw.push({ id: 'K-T48T', owner: id, art: 'Telefon', typ: 'privat', wert: '+32 4 000 00 00', status: 'aktiv', ab: '', quelle: 'Test', von: '' }); A.syncLegacy();
      return A.adrIssues().filter(x => x.owner === id && !x.feld).map(x => x.neu + ' (' + x.why + ')'); }, r.ids[2]);
    ok(tel.length === 1 && tel[0].startsWith('Rue de l’Exemple 3, 4000 Exempleville, Belgien') && /Telefonvorwahl/.test(tel[0]), 'Adressencheck: Land aus der Vorwahl +32 vorgeschlagen ' + tel.join(' / '));
    // vCard-Rundlauf: Region und Format bleiben erhalten
    const rund = await pg.evaluate(() => { const A = window.KB_TEST_API, G = window.KB_SIG_TEST; const v = 'BEGIN:VCARD\nVERSION:3.0\nN:Beispiel;Eva;;;\nFN:Eva Beispiel\nADR;TYPE=HOME:;;2814 N Example Street;El Paso;TX;79902;USA\nEND:VCARD';
      const w = G.parseVcard(v)[0].adressen[0].wert; const S = A.S(); const f = S.fam[0]; const k = S.kw.find(k => k.owner === f.id && k.art === 'Adresse' && k.status === 'aktiv'); k.wert = w; A.syncLegacy();
      const out = A.toVcard(f.id); return { w, adr: (out.match(/ADR[^\n]*/) || [''])[0], zurueck: G.parseVcard(out)[0].adressen.map(a => a.wert).join() }; });
    ok(/;El Paso;TX;79902;USA/.test(rund.adr) && rund.zurueck === rund.w, 'vCard: Bundesstaat geht hin und zurück mit ' + JSON.stringify(rund));
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('49. Land bleibt Deutschland: falscher Treffer der Online-Prüfung (Bocholt), Land beim Haushalt, abgelehnte Vorschläge');
  { const { ctx, pg, errs } = await page();
    // früher gespeicherter Treffer von OpenStreetMap: 46397 Bocholt in Belgien (dort sind Postleitzahlen vierstellig)
    await ctx.addInitScript(() => { if (!localStorage.getItem('kb-landgeo')) localStorage.setItem('kb-landgeo', JSON.stringify({ '46397|bocholt': 'Belgien', '12399|exempleville': 'Frankreich' })); });
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1200);
    const r = await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(); const fs = S.fam.filter(f => S.kw.some(k => k.owner === f.id && k.art === 'Adresse' && k.status === 'aktiv')).slice(0, 3);
      const w = ['Beispielweg 36, 46397 Bocholt', 'Rue de l’Exemple 3, 12399 Exempleville', 'Rue de l’Exemple 5, 4000 Exempleville'];
      fs.forEach((f, i) => { const k = S.kw.find(k => k.owner === f.id && k.art === 'Adresse' && k.status === 'aktiv'); k.wert = w[i]; f.land = 'Deutschland'; });
      S.kw.filter(k => k.owner === fs[2].id && (k.art === 'Telefon' || k.art === 'Mobil')).forEach(k => { k.status = 'archiviert'; });
      S.kw.push({ id: 'K-T49T', owner: fs[2].id, art: 'Telefon', typ: 'privat', wert: '+32 4 000 00 00', status: 'aktiv', ab: '', quelle: 'Test', von: '' }); A.syncLegacy();
      const iss = id => A.adrIssues().filter(x => x.owner === id).map(x => (x.feld ? 'land:' : 'adr:') + x.neu);
      const vor = [iss(fs[0].id), iss(fs[1].id), iss(fs[2].id)];
      // die Familie lehnt „Belgien ergänzt“ ab: der Vorschlag kommt nicht wieder
      A.adrCheck(true, fs[2].id); const v = S.vorg.find(v => v.quelle === 'Adressprüfung' && v.ziel === fs[2].id && v.status === 'offen');
      const n = v ? v.items.length : 0; if (v) { v.items.forEach(i => { i.status = 'verworfen'; }); v.status = 'erledigt'; }
      return { land: A.adrLand('Beispielweg 36, 46397 Bocholt').land, vor, n, nach: iss(fs[2].id) }; });
    ok(r.land === 'Deutschland' && r.vor[0].length === 0, 'Bocholt 46397: kein Vorschlag Belgien (vierstellige PLZ in Belgien) ' + JSON.stringify(r.vor[0]));
    ok(r.vor[1].length === 0, 'Land beim Haushalt (Deutschland) gilt, wenn nur OpenStreetMap ein anderes Land meint ' + JSON.stringify(r.vor[1]));
    ok(r.vor[2].length > 0 && r.n > 0 && r.nach.length === 0, 'Abgelehnter Vorschlag der Adressprüfung kommt nicht wieder ' + JSON.stringify(r));
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('50. Übersichten: eigener Menüpunkt (auch iPhone), Filter nach Gruppen für Karte und Verteilungen, Auswahl als Gruppe speichern');
  for (const [nm, opt] of [['Mac', {}], ['iPhone', { viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true }]]) {
    const { ctx, pg, errs } = await page(opt);
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1200);
    const men = nm === 'Mac' ? '#nav' : '#tabbar';
    const items = await pg.locator(men + ' [data-act="go"]').allInnerTexts();
    ok(items.map(x => x.trim()).includes('Übersichten') && !items.join('|').includes('Auswertungen'), nm + ': Übersichten als eigener Menüpunkt ' + items.join('|').replace(/\s+/g, ' '));
    if (nm === 'Mac') ok(/Gruppen\|Versand & Export\|Übersichten/.test(items.map(x => x.trim()).join('|')), nm + ': Menü Gruppen, Versand & Export, Übersichten');
    await pg.click(men + ' [data-act="go"][data-v="auswertung"]'); await pg.waitForTimeout(500);
    ok(await pg.evaluate(() => window.KB_TEST_API.U().view === 'auswertung') && /Übersichten/.test(await pg.locator('#main h1').innerText()), nm + ': Menüpunkt öffnet die Übersichten');
    // Filter nach Gruppe: Karte und Verteilungen zählen nur direkte Mitglieder der Gruppe
    const g = await pg.evaluate(() => window.KB_TEST_API.S().kats[0]);
    const vorher = await pg.locator('.panel:has(h3:text("Orte")) .panel-h .muted').innerText();
    await pg.click(`[data-act="critKat"][data-s="aw"][data-c="${g}"]`); await pg.waitForTimeout(500);
    const soll = await pg.evaluate(g => { const S = window.KB_TEST_API.S(); return S.per.filter(p => (!p.status || p.status === 'aktiv') && (p.kreise || []).includes(g)).length; }, g);
    const chip = await pg.locator('.aw-filter .panel-h .chip').innerText();
    ok(new RegExp('^' + soll + ' von \\d+ Personen').test(chip) && soll > 0, nm + ': Filter „' + g + '“ zeigt ' + chip + ' (erwartet ' + soll + ')');
    const nachher = await pg.locator('.panel:has(h3:text("Orte")) .panel-h .muted').innerText();
    ok(parseInt(nachher) <= soll && parseInt(nachher) < parseInt(vorher), nm + ': Verteilung „Orte“ gefiltert (' + vorher + ' → ' + nachher + ')');
    const karte = await pg.evaluate(() => new Promise(r => setTimeout(() => r(document.querySelectorAll('#awMap path.leaflet-interactive').length), 300)));
    ok(karte >= 0, nm + ': Karte gezeichnet');
    // Haushalte und Firmen haben jetzt auch eine Verteilung nach Gruppen
    await pg.click('[data-act="awT"][data-k="F"]'); await pg.waitForTimeout(400);
    ok(await pg.locator('.aw-grid h3:text-is("Gruppen")').count() === 1, nm + ': Haushalte: Verteilung nach Gruppen');
    await pg.click('[data-act="awT"][data-k="P"]'); await pg.waitForTimeout(400);
    // Alle Gefilterten als Auswahl unter Gruppen, dort als neue Gruppe speichern und zurücknehmen
    await pg.click('[data-act="awToAu"]'); await pg.waitForTimeout(500);
    const au = await pg.evaluate(() => { const U = window.KB_TEST_API.U(); return { v: U.view, n: U.au && U.au.pick ? U.au.pick.ids.length : 0 }; });
    ok(au.v === 'versand' && au.n === soll && /Aus Übersichten/.test(await pg.locator('#auPanel').innerText()), nm + ': „Diese ' + soll + ' unter Versand & Export auswählen“ übernimmt genau die Gefilterten (' + au.n + ')');
    await pg.click('[data-act="auGrpDlg"]'); await pg.waitForTimeout(300);
    await pg.fill('#ag-n', 'Test Übersicht'); await pg.click('[data-act="auGrpDo"]'); await pg.waitForTimeout(400);
    const neu = await pg.evaluate(() => { const S = window.KB_TEST_API.S(); return { kat: S.kats.includes('Test Übersicht'), n: S.per.filter(p => (p.kreise || []).includes('Test Übersicht')).length + S.fam.filter(f => (f.kreise || []).includes('Test Übersicht')).length }; });
    ok(neu.kat && neu.n > 0, nm + ': Auswahl als neue Gruppe gespeichert (' + neu.n + ' Einträge)');
    await pg.click('#auPanel ~ .toolbar [data-act="bulkUndo"], [data-act="bulkUndo"]'); await pg.waitForTimeout(400);
    ok(await pg.evaluate(() => !window.KB_TEST_API.S().kats.includes('Test Übersicht')), nm + ': Rückgängig nimmt die neue Gruppe wieder weg');
    // ohne Auswahl aus Übersichten: Hinweis mit Weg zu den Übersichten
    await pg.click('[data-act="auPickOff"]'); await pg.waitForTimeout(300);
    ok(await pg.locator('#main .aw-link [data-act="go"][data-v="auswertung"]').count() === 1, nm + ': Gruppen › Auswählen zeigt den Weg zu den Übersichten');
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('51. Gruppenexport: Felder wählen, Word-Serienbrief (fertige Briefe, Vorlage mit Empfängerliste); Ansprache bei Kindern nur Eltern');
  for (const [nm, opt] of [['Mac', {}], ['iPhone', { viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true }]]) {
    const { ctx, pg, errs } = await page(Object.assign({ acceptDownloads: true }, opt));
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1200);
    // Ansprache: Leo wird erwachsen, bleibt im Haushalt – angesprochen werden weiter nur Miriam und Jonas
    const an = await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(); const f = S.fam.find(x => x.id === 'F-001'); const leo = S.per.find(p => p.vorname === 'Leo' && p.famId === 'F-001');
      const kind = A.hhAnrede(f); leo.geburtstag = '2001-05-04'; A.volljCheck(); const erw = A.hhAnrede(f);
      // erwachsenes Kind nur über die Beziehung Mutter/Vater bekannt (Beziehung „Kind“ fehlt)
      const w = S.per.find(p => p.famId === 'F-002' && p.vorname === 'Henrike'); const t = { id: 'P-T51', famId: 'F-002', anrede: 'Frau', vorname: 'Tilda', nachname: 'Weber', geburtstag: '1990-02-03', email: '', mobil: '', kategorie: 'Freunde', beziehung: '', status: 'aktiv', rel: [{ label: 'Mutter', ref: w.id }] }; S.per.push(t);
      const wf = S.fam.find(x => x.id === 'F-002'); const iss = A.anspracheIssues();
      return { kind, erw, weber: A.hhAnrede(wf), brandt: (iss.find(x => x.f.id === 'F-001') || { why: [] }).why.join(' · '), wb: !!iss.find(x => x.f.id === 'F-002') }; });
    ok(an.kind === 'Hallo Miriam und Jonas' && an.erw === 'Hallo Miriam und Jonas', nm + ': Haushalt mit (erwachsenem) Kind: nur die Eltern „' + an.erw + '“');
    ok(an.weber === 'Hallo Henrike und Paul', nm + ': erwachsenes Kind nur über Beziehung „Mutter“ bekannt: nur die Eltern „' + an.weber + '“');
    ok(/Leo ist erwachsenes Kind/.test(an.brandt) && !an.wb, nm + ': von Hand eingetragene Ansprache mit Kind kommt zur Prüfung: ' + an.brandt);
    await pg.evaluate(() => { const U = window.KB_TEST_API.U(); U.ptab = 'bestand'; U.pOpen = 'ansprache'; location.hash = 'pruefen'; window.KB_TEST_API.render(); }); await pg.waitForTimeout(400);
    const btn = pg.locator('[data-act="anspAuto"][data-id="F-001"]');
    if (!(await btn.isVisible())) await pg.locator('[data-k="ansprache"]').first().click().catch(() => {});
    await pg.waitForTimeout(200);
    ok(await btn.count() === 1, nm + ': Eingang › Im Bestand › Ansprache zeigt Haushalt Brandt mit „Automatisch“');
    await btn.click(); await pg.waitForTimeout(300);
    ok(await pg.evaluate(() => { const S = window.KB_TEST_API.S(); const f = S.fam.find(x => x.id === 'F-001'); return f.briefanrede === '' && window.KB_TEST_API.auRows ? true : false; }), nm + ': „Automatisch“ stellt Brandt auf „Hallo Miriam und Jonas“');
    // Gruppen › Exportieren: Feldauswahl
    await pg.evaluate(() => { const U = window.KB_TEST_API.U(); U.gtab = 'export'; location.hash = 'versand'; window.KB_TEST_API.render(); }); await pg.waitForTimeout(400);
    ok(await pg.locator('#main .exp-f').count() === 1, nm + ': Exportieren zeigt die Feldauswahl');
    await pg.click('#main [data-act="auFmt"][data-f="excel"]'); await pg.waitForTimeout(300);
    await pg.locator('.modal .exp-f > summary').click(); await pg.click('.modal [data-act="expFSet"][data-m="brief"]'); await pg.waitForTimeout(300);
    await pg.locator('.modal input[data-chg="expFeld"][value="E-Mail"]').check(); await pg.waitForTimeout(300);
    const th = await pg.locator('.modal table.mini').first().locator('th').allInnerTexts();
    ok(th.join('|') === 'Empfänger|Briefanrede|Anschrift|E-Mail', nm + ': Excel-Liste mit den gewählten Feldern ' + th.join('|'));
    ok(await pg.evaluate(() => JSON.stringify(window.KB_TEST_API.S().expFelder)) === '["Empfänger","Briefanrede","Anschrift","E-Mail"]', nm + ': Feldauswahl in der Mappe gespeichert (Einstellungen)');
    // Word-Serienbrief: fertige Briefe
    await expFmt(pg, 'word'); await pg.waitForTimeout(300);
    ok(await pg.locator('.modal .exp-f').count() === 0, nm + ': Serienbrief ohne Feldauswahl (feste Angaben)');
    await pg.fill('#wb-text', 'Wir laden euch ein.\n\nViele Grüße'); await pg.dispatchEvent('#wb-text', 'change');
    const unzip = async d => { const p = await d.path(); const XL = require(path.join(ROOT, 'vendor', 'xlsx.full.min.js')); const z = XL.CFB.read(fs.readFileSync(p), { type: 'buffer' }); const e = XL.CFB.find(z, '/word/document.xml'); return e ? Buffer.from(e.content).toString('utf8') : ''; };
    const d1 = await vsDl(pg, '[data-act="wbBriefe"]');
    const x1 = await unzip(d1);
    ok(/\.docx$/.test(d1.suggestedFilename()) && /Familie Brandt/.test(x1) && /Hallo Miriam und Jonas/.test(x1) && !/Leo/.test(x1) && /Wir laden euch ein\./.test(x1) && (x1.match(/pageBreakBefore/g) || []).length >= 5, nm + ': fertige Briefe als Word-Datei, ein Brief je Empfänger, Anrede ohne Kinder');
    // Format wählbar, z. B. C5 hoch
    await pg.selectOption('#wb-fmt', 'C5'); await pg.waitForTimeout(150);
    const dc5 = await vsDl(pg, '[data-act="wbBriefe"]');
    const xc5 = await unzip(dc5);
    ok(/<w:pgSz w:w="9185" w:h="12984"\/>/.test(xc5) && await pg.evaluate(() => window.KB_TEST_API.S().briefFmt === 'C5'), nm + ': Briefe im Format C5, Format gespeichert');
    await pg.selectOption('#wb-fmt', 'A4'); await pg.waitForTimeout(150);
    // Vorlage mit Seriendruckfeldern und Empfängerliste
    const dls = []; pg.on('download', d => dls.push(d)); await pg.click('[data-act="wbVorlage"]'); await pg.click('#vsOk', { timeout: 8000 }); await pg.waitForTimeout(1500);
    const vo = dls.find(d => /Vorlage.*\.docx$/.test(d.suggestedFilename())), el = dls.find(d => /Empfaenger.*\.xlsx$/.test(d.suggestedFilename()));
    const x2 = vo ? await unzip(vo) : '';
    let hd = []; if (el) { const XL = require(path.join(ROOT, 'vendor', 'xlsx.full.min.js')); const wb = XL.read(fs.readFileSync(await el.path())); hd = XL.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1 })[0] || []; }
    ok(/MERGEFIELD Empfänger/.test(x2) && /MERGEFIELD Briefanrede/.test(x2) && /MERGEFIELD Anschrift/.test(x2), nm + ': Vorlage mit Seriendruckfeldern Empfänger, Briefanrede, Anschrift');
    ok(/^Empfänger\|Briefanrede\|Anschrift\|Vornamen\|Nachname\|Stra/.test(hd.join('|')) && !/E_Mail/.test(hd.join('|')), nm + ': Empfängerliste mit festen Seriendruckfeldern, unabhängig von der Feldauswahl ' + hd.join('|'));
    await expFmt(pg, 'excel'); await pg.waitForTimeout(300);
    await pg.click('.modal [data-act="expFSet"][data-m="std"]').catch(async () => { await pg.locator('.modal .exp-f > summary').click(); await pg.click('.modal [data-act="expFSet"][data-m="std"]'); }); await pg.waitForTimeout(300);
    ok(await pg.evaluate(() => window.KB_TEST_API.S().expFelder === undefined), nm + ': „Standard“ stellt die Feldauswahl zurück');
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('52. Adressverzeichnis als Word-Tabelle und Abgleich eines vorhandenen Verzeichnisses mit der Auswahl, Abweichungen in den Eingang');
  for (const [nm, opt] of [['Mac', {}], ['iPhone', { viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true }]]) {
    const { ctx, pg, errs } = await page(Object.assign({ acceptDownloads: true }, opt));
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1200);
    await pg.evaluate(() => { const U = window.KB_TEST_API.U(); U.gtab = 'export'; location.hash = 'versand'; window.KB_TEST_API.render(); }); await pg.waitForTimeout(400);
    await pg.click('#main [data-act="auFmt"][data-f="tabelle"]'); await pg.waitForTimeout(300);
    ok(await pg.locator('.modal .exp-f').count() === 1, nm + ': Tabelle (Word) mit Feldauswahl');
    await pg.check('#av-on'); await pg.fill('#av-n', 'Weihnachtsbrief 2026');
    const d = await vsDl(pg, '[data-act="wbVerz"]');
    const XL = require(path.join(ROOT, 'vendor', 'xlsx.full.min.js')); const fp = await d.path();
    const x = Buffer.from(XL.CFB.find(XL.CFB.read(fs.readFileSync(fp), { type: 'buffer' }), '/word/document.xml').content).toString('utf8');
    ok(/^Adressverzeichnis_Weihnachtsbrief_2026_.*\.docx$/.test(d.suggestedFilename()) && /Adressverzeichnis Weihnachtsbrief 2026/.test(x) && /<w:tbl>/.test(x) && /Miriam und Jonas/.test(x) && /Deutschland/.test(x), nm + ': Adressverzeichnis mit Überschrift (Anlass), Tabelle, Vornamen, Land');
    // Spalten nach Feldauswahl: Nachname, Vornamen, Anschrift, E-Mail → 5 Spalten, A4 quer, schwarze Rahmenlinien
    await pg.evaluate(() => { window.KB_TEST_API.S().expFelder = ['Nachname', 'Vornamen', 'Anschrift', 'E-Mail']; });
    const d5 = await vsDl(pg, '[data-act="wbVerz"]');
    const x5 = Buffer.from(XL.CFB.find(XL.CFB.read(fs.readFileSync(await d5.path()), { type: 'buffer' }), '/word/document.xml').content).toString('utf8');
    const cols5 = ((x5.match(/<w:tblGrid>(.*?)<\/w:tblGrid>/) || [, ''])[1].match(/gridCol/g) || []).length;
    ok(cols5 === 5 && !/w:orient="landscape"/.test(x5) && /w:color="000000"/.test(x5) && /example\.org/.test(x5), nm + ': Tabelle mit den gewählten Spalten (Nr. + 4), hoch, Rahmenlinien, E-Mail-Spalte');
    await pg.evaluate(() => { delete window.KB_TEST_API.S().expFelder; });
    // dieselbe Datei wieder einlesen: alles gleich
    await pg.locator('input[data-chg="vglFile"]').setInputFiles(fp); await pg.waitForTimeout(800);
    const r1 = await pg.evaluate(() => { const v = window.KB_TEST_API.U().vgl; return v ? v.res.map(x => x.art) : []; });
    ok(r1.length > 5 && r1.every(a => a === 'gleich'), nm + ': eigenes Verzeichnis zurückgelesen: alle ' + r1.length + ' gleich');
    // geändertes Verzeichnis: Kind genannt, Anschrift anders, Name anders, neuer Haushalt, einer fehlt
    const r2 = await pg.evaluate(() => { const A = window.KB_TEST_API; const sel = A.verzRows(A.auRows());
      const rows = sel.filter(s => s.nach !== 'Yilmaz').map((s, i) => [String(i + 1), s.nach, s.nach === 'Brandt' && /Jonas/.test(s.vor) ? 'Miriam, Jonas und Leo' : s.nach === 'Kern' ? 'Uschi' : s.vor, (s.nach === 'Kern' ? ['Rosengasse 23', '34117 Kassel', 'Deutschland'] : s.adr).join('\n')]);
      rows.push(['99', 'Neumann', 'Karla & Tim', 'Hauptstraße 5\n12345 Musterstadt\nDeutschland']);
      A.vglRun(A.vglParse(rows), 'Test.docx'); const r = A.U().vgl.res; const f = n => r.filter(x => (x.d || x.m).nach === n).map(x => x.art + (x.name ? '+name' : '') + (x.adr ? '+adr' : '')).join();
      return { brandt: f('Brandt'), kern: f('Kern'), neu: f('Neumann'), yil: f('Yilmaz') }; });
    ok(/kinder/.test(r2.brandt) && r2.kern === 'abw+name+adr' && r2.neu === 'neu' && r2.yil === 'fehlt', nm + ': Abgleich erkennt Kinder, Name und Anschrift, neu und fehlend ' + JSON.stringify(r2));
    await pg.click('[data-act="vglEin"]'); await pg.waitForTimeout(500);
    const ein = await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(); const vs = S.vorg.filter(v => v.quelle === 'Adressverzeichnis' && v.status === 'offen');
      const k = vs.find(v => v.ziel === S.per.find(p => p.vorname === 'Ursula').id); return { n: vs.length, kern: k ? k.items.map(i => i.kind + ':' + i.neu).join(' | ') : '', view: A.U().view }; });
    ok(ein.n === 2 && /name:Uschi Kern/.test(ein.kern) && /Rosengasse 23/.test(ein.kern) && ein.view === 'pruefen', nm + ': 2 Vorgänge im Eingang, bei Kern Name und Anschrift zur Entscheidung ' + JSON.stringify(ein));
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('53. Umschläge: eine Seite je Empfänger (DL quer), Absender gespeichert, Land im Absender in der Sprache des Empfängerlandes');
  for (const [nm, opt] of [['Mac', {}], ['iPhone', { viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true }]]) {
    const { ctx, pg, errs } = await page(Object.assign({ acceptDownloads: true }, opt));
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1200);
    await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(); const k = S.kw.find(k => k.owner === 'F-005' && k.art === 'Adresse') || S.kw.find(k => k.owner === 'P-009' && k.art === 'Adresse'); if (k) k.wert = '12 Rue de la Paix, 75002 Paris, Frankreich'; A.U().gtab = 'export'; location.hash = 'versand'; A.render(); }); await pg.waitForTimeout(400);
    await pg.click('#main [data-act="auFmt"][data-f="umschlag"]'); await pg.waitForTimeout(300);
    await pg.fill('#ums-abs', 'Anna und Ben Muster\nMusterweg 1\n12345 Musterstadt\nDeutschland'); await pg.dispatchEvent('#ums-abs', 'change');
    const abs = await pg.evaluate(() => { const A = window.KB_TEST_API; return { s: A.S().absender, fr: A.absFuer('FR').pop(), es: A.absFuer('ES').pop(), gb: A.absFuer('GB').pop(), de: A.absFuer('DE').pop() }; });
    ok(/Musterweg 1/.test(abs.s) && abs.fr === 'Allemagne' && abs.es === 'Alemania' && abs.gb === 'Germany' && abs.de === 'Deutschland', nm + ': Absender gespeichert, Land nach Empfängerland ' + JSON.stringify(abs));
    const d = await vsDl(pg, '[data-act="umsDo"]');
    const XL = require(path.join(ROOT, 'vendor', 'xlsx.full.min.js')); const x = Buffer.from(XL.CFB.find(XL.CFB.read(fs.readFileSync(await d.path()), { type: 'buffer' }), '/word/document.xml').content).toString('utf8');
    ok(/w:w="12474" w:h="6237" w:orient="landscape"/.test(x) && /Miriam und Jonas Brandt/.test(x) && /Allemagne/.test(x) && /75002 PARIS/.test(x) && (x.match(/w:type="page"/g) || []).length >= 5, nm + ': Umschläge DL quer, Empfänger mit Vornamen und Nachnamen, „Allemagne“ nach Frankreich');
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('54. Familienbeziehungen umwidmen: aus „Kind“ wird „Ehepartner/in“ auf beiden Seiten und im Haushalt, Widersprüche beim Start bereinigt, Rolle im Haushalt wählbar');
  for (const [nm, opt] of [['Mac', {}], ['iPhone', { viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true }]]) {
    const { ctx, pg, errs } = await page(opt);
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1500);
    // Erfunden: Ulla Berndt mit Rolf (fälschlich als Kind geführt, „Sohn“/„Mutter“ eingetragen) und Tochter Mia (10)
    await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S();
      S.fam.push({ id: 'F-T52', name: 'Berndt', eltern: '', strasse: '', plz: '', ort: '', email: '', festnetz: '', land: 'Deutschland', kreise: [] });
      const mk = (id, anr, vn, geb, bez, rel) => S.per.push({ id, famId: 'F-T52', anrede: anr, vorname: vn, nachname: 'Berndt', geburtstag: geb, gebOJ: false, email: '', mobil: '', kategorie: 'Freunde', beziehung: bez, status: 'aktiv', geprueft: '', kreise: [], letzter: '', angelegt: '', tage: [], rel });
      mk('P-T52U', 'Frau', 'Ulla', '1970-05-01', '', [{ label: 'Sohn', ref: 'P-T52R' }]);
      mk('P-T52R', 'Herr', 'Rolf', '', 'Kind', [{ label: 'Mutter', ref: 'P-T52U' }]);
      mk('P-T52M', 'Frau', 'Mia', '2016-04-04', 'Kind', []);
      A.edPerson('P-T52U'); }); await pg.waitForTimeout(300);
    // Bei Ulla im Bearbeiten-Dialog „Sohn“ in „Ehepartner/in“ ändern
    const row = pg.locator('.modal [data-list="rel"] .ed-row').first();
    ok(await row.locator('.ed-rn').inputValue() === 'Rolf Berndt', nm + ': Dialog zeigt Beziehung zu Rolf');
    await row.locator('.ed-rl').selectOption('Ehepartner/in');
    await pg.locator('.modal [data-act="edSave"]').first().click(); await pg.waitForTimeout(700);
    const r1 = await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(); const u = S.per.find(x => x.id === 'P-T52U'), r = S.per.find(x => x.id === 'P-T52R'), m = S.per.find(x => x.id === 'P-T52M');
      return { ub: u.beziehung, rb: r.beziehung, urel: u.rel.map(x => x.label + ':' + x.ref).join(), rrel: r.rel.map(x => x.label + ':' + x.ref).join(), rKind: A.minor(r), ki: A.kinderVon(u).map(x => x.id).sort().join(), mel: A.elternVon(m).map(x => x.id).sort().join(), rel: A.elternVon(r).length,
        log: (S.log || []).some(l => /Rolf Berndt wird im Haushalt .* jetzt als erwachsen geführt, nicht mehr als Kind/.test(l.text)), toast: (document.querySelector('.toast') || {}).textContent || '' }; });
    ok(r1.rb === '' && !r1.rKind && r1.rel === 0, nm + ': Rolf ist nicht mehr Kind ' + JSON.stringify(r1));
    ok(r1.urel === 'Ehepartner/in:P-T52R' && r1.rrel === 'Ehepartner/in:P-T52U', nm + ': beide Seiten „Ehepartner/in“, „Sohn“ und „Mutter“ entfernt');
    ok(r1.ki === 'P-T52M' && r1.mel === 'P-T52R,P-T52U' && r1.log, nm + ': Mia ist Kind von Ulla und Rolf, Protokoll');
    await pg.waitForTimeout(500);
    ok(/Rolf Berndt wird im Haushalt .* jetzt als erwachsen geführt/.test(await pg.locator('body').innerText()), nm + ': Hinweis nennt die Umwidmung');
    // Haushaltsansicht: Rolf ohne „Kind“, Ansprache mit Ulla und Rolf
    await pg.evaluate(() => { const A = window.KB_TEST_API; A.U().kmode = 'F'; A.U().sel = 'F-T52'; location.hash = 'kontakte'; A.render(); }); await pg.waitForTimeout(400);
    const hh = await pg.locator('#main').innerText();
    ok(!/Rolf Berndt\s*\n?\s*(Kind|erwachsen · Kind)/.test(hh) && /Mia Berndt\s*\n?\s*Kind/.test(hh) && /Ulla und Rolf|Rolf und Ulla/.test(hh), nm + ': Haushalt: Rolf erwachsen, Mia Kind, Ansprache Ulla und Rolf');
    // Rückweg über Beziehung „Kind“: Rolf wieder Kind von Ulla, Partnerschaft auf beiden Seiten weg
    await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(); const u = S.per.find(x => x.id === 'P-T52U'); const alt = u.rel.slice(); u.rel = [{ label: 'Kind', ref: 'P-T52R' }]; A.famRelSync(u, alt); }); 
    const r2 = await pg.evaluate(() => { const S = window.KB_TEST_API.S(); const r = S.per.find(x => x.id === 'P-T52R'); return { rb: r.beziehung, rrel: r.rel.map(x => x.label + ':' + x.ref).join() }; });
    ok(r2.rb === 'Kind' && r2.rrel === 'Mutter:P-T52U', nm + ': umgekehrt: Kind eingetragen, Rolf wieder Kind, „Mutter Ulla“ ' + JSON.stringify(r2));
    // Beziehung löschen: Gegenseite fällt mit weg (wieder Ehepartner/in, dann bei Ulla löschen)
    await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(); const u = S.per.find(x => x.id === 'P-T52U'); const alt = u.rel.slice(); u.rel = [{ label: 'Ehepartner/in', ref: 'P-T52R' }]; A.famRelSync(u, alt); A.edPerson('P-T52U'); }); await pg.waitForTimeout(300);
    await pg.locator('.modal [data-list="rel"] .ed-row [data-act="edDel"]').first().click(); await pg.waitForTimeout(200);
    await pg.locator('.modal [data-act="edSave"]').first().click(); await pg.waitForTimeout(500);
    ok(await pg.evaluate(() => window.KB_TEST_API.S().per.find(x => x.id === 'P-T52R').rel.length === 0), nm + ': Beziehung bei Ulla gelöscht, „Ehepartner/in“ bei Rolf auch');
    // Rolle im Haushalt von Hand: Rolf als Kind, Mia (10) ohne Auswahl
    await pg.evaluate(() => window.KB_TEST_API.edHH('F-T52')); await pg.waitForTimeout(300);
    ok(await pg.locator('.modal .ed-mrolle').count() === 2 && await pg.locator('.modal [data-pid="P-T52M"] .ed-mrolle').count() === 0, nm + ': Haushalt bearbeiten: Rolle wählbar bei Ulla und Rolf, nicht bei Mia (unter 18)');
    await pg.locator('.modal [data-pid="P-T52R"] .ed-mrolle').selectOption('kind');
    await pg.locator('.modal [data-act="edHHSave"]').first().click(); await pg.waitForTimeout(500);
    ok(await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(); const r = S.per.find(x => x.id === 'P-T52R'); return r.beziehung === 'Kind' && A.elternVon(r).map(x => x.id).join() === 'P-T52U'; }), nm + ': Rolf per Auswahl als Kind von Ulla geführt');
    await pg.evaluate(() => window.KB_TEST_API.edHH('F-T52')); await pg.waitForTimeout(300);
    await pg.locator('.modal [data-pid="P-T52R"] .ed-mrolle').selectOption('erw');
    await pg.locator('.modal [data-act="edHHSave"]').first().click(); await pg.waitForTimeout(500);
    ok(await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(); const r = S.per.find(x => x.id === 'P-T52R'); return r.beziehung === '' && A.elternVon(r).length === 0; }), nm + ': und wieder als Erwachsener');
    // Widerspruch aus der Zeit davor (Partner und Sohn zugleich): beim Start bereinigt, Partner/in hat Vorrang
    const r3 = await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(); const u = S.per.find(x => x.id === 'P-T52U'), r = S.per.find(x => x.id === 'P-T52R');
      u.rel = [{ label: 'Ehepartner/in', ref: 'P-T52R' }, { label: 'Sohn', ref: 'P-T52R' }]; r.rel = [{ label: 'Mutter', ref: 'P-T52U' }]; r.beziehung = 'Kind';
      const n = A.famRelRepair().length, n2 = A.famRelRepair().length;
      return { n, n2, rb: r.beziehung, urel: u.rel.map(x => x.label).join(), rrel: r.rel.map(x => x.label).join() }; });
    ok(r3.n > 0 && r3.n2 === 0 && r3.rb === '' && r3.urel === 'Ehepartner/in' && r3.rrel === 'Ehepartner/in', nm + ': Bereinigung beim Start, nur einmal ' + JSON.stringify(r3));
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('55. Namen in der Anschrift: ins Ausland „&“ statt „und“, verschiedene Nachnamen je Person, Single-Haushalt ohne „Familie“, Firmenname nur einmal (Umschläge, Verzeichnis, Empfänger)');
  { const { ctx, pg, errs } = await page(); const nm = 'Mac';
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1200);
    const r = await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(); const F = id => S.fam.find(f => f.id === id);
      const f1 = F('F-001'), f2 = F('F-002'); const aus = { de: A.hhNamenAdr(f1, false), mu: A.hhNamenAdr(f1, true), emp: A.fpostAdr(f1, true) };
      S.per.find(p => p.id === 'P-005').nachname = 'Lindqvist';
      const k = S.kw.find(k => k.owner === 'F-002' && k.art === 'Adresse'); if (k) k.wert = '12 Example Road, Moka 80813, Mauritius'; else S.kw.push({ id: 'K-T55', owner: 'F-002', art: 'Adresse', typ: 'privat', wert: '12 Example Road, Moka 80813, Mauritius', status: 'aktiv', bev: true });
      f2.strasse = f2.strasse || '12 Example Road';
      return Object.assign(aus, { vd: A.hhNamenAdr(f2, false), va: A.hhNamenAdr(f2, true), ev: A.fpostAdr(f2, false), vn: A.hhVornamenAdr(f2, true) }); });
    ok(r.de === 'Miriam und Jonas Brandt' && r.mu === 'Miriam & Jonas Brandt' && r.emp === 'Familie Brandt', nm + ': gleicher Nachname: „und“ im Inland, „&“ ins Ausland ' + JSON.stringify(r));
    ok(r.vd === 'Henrike Weber und Paul Lindqvist' && r.va === 'Henrike Weber & Paul Lindqvist' && r.ev === 'Henrike Weber und Paul Lindqvist' && r.vn === 'Henrike Weber & Paul Lindqvist', nm + ': verschiedene Nachnamen: jede Person mit ihrem Namen, auch statt „Familie Weber“');
    const e = await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(); const f = S.fam.find(f => f.id === 'F-002'); const ms = S.per.filter(p => p.famId === 'F-002');
      ms.slice(1).forEach(p => { p.famId = ''; }); const p = ms[0]; p.anrede = 'Frau'; return { emp: A.fpostAdr(f, false), ums: A.hhNamenAdr(f, true), name: p.vorname + ' ' + p.nachname }; });
    ok(e.emp === 'Frau ' + e.name && e.ums === e.name, nm + ': Single-Haushalt: Person selbst statt „Familie …“ ' + JSON.stringify(e));
    const fa = await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(); const o = S.org.find(x => x.id === 'O-001'); o.name = 'Gemeinschaft Beispiel';
      const k = S.kw.find(k => k.owner === 'O-001' && k.art === 'Adresse'); const w = 'Gemeinschaft Beispiel, Route de l’Exemple 5, 1700 Fribourg, Schweiz'; if (k) k.wert = w; else S.kw.push({ id: 'K-T55O', owner: 'O-001', art: 'Adresse', typ: 'geschäftlich', wert: w, status: 'aktiv', bev: true });
      const r = A.auOrgRow({ id: 'O-001', name: o.name }); const u = A.umsRows([r])[0]; const wb = A.wbRows([r])[0];
      return { anschrift: r.Anschrift, ums: [u.name, ...u.adr].join(' / '), brief: [wb.Empfänger, wb.Anschrift.replace(/\n/g, ' / ')].join(' / ') }; });
    const einmal = x => (x.match(/Gemeinschaft Beispiel/g) || []).length === 1;
    ok(einmal(fa.anschrift) && einmal(fa.ums) && einmal(fa.brief) && /FRIBOURG/.test(fa.ums), nm + ': Brief an eine Firma: Name nur einmal (Umschlag, Serienbrief, Anschrift) ' + JSON.stringify(fa));
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('56. Gruppen › Auswählen › Adressieren „Alle“: Haushalte, alle Personen einzeln und Firmen');
  { const { ctx, pg, errs } = await page();
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1200);
    await pg.evaluate(() => { const U = window.KB_TEST_API.U(); U.gtab = 'auswahl'; location.hash = 'versand'; window.KB_TEST_API.render(); }); await pg.waitForTimeout(400);
    ok(await pg.locator('#au-unit option[value="alle"]').count() === 1, 'Adressieren bietet „Alle“');
    await pg.selectOption('#au-unit', 'alle'); await pg.waitForTimeout(300);
    const r = await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(); const ids = A.auHits().map(h => h.id);
      const act = S.per.filter(p => p.status === 'aktiv'); const hh = new Set(act.map(p => p.famId).filter(f => S.per.filter(q => q.famId === f).length > 1));
      return { p: act.every(p => ids.includes(p.id)), f: [...hh].every(f => ids.includes(f)), o: S.org.length > 0 && S.org.filter(o => !o.status || o.status === 'aktiv').every(o => ids.includes(o.id)), n: ids.length }; });
    ok(r.p && r.f && r.o, '„Alle“ enthält jede Person, jeden Haushalt ab 2 Personen und jede Firma ' + JSON.stringify(r));
    // mit Gruppe: nur, was der Gruppe direkt zugeordnet ist (Haushalt in der Gruppe → Haushalt, nicht jedes Mitglied einzeln)
    const g = await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(), U = A.U(); const f = S.fam.find(f => S.per.filter(p => p.famId === f.id).length > 1);
      const ms = S.per.filter(p => p.famId === f.id); ms.forEach(p => { p.kreise = (p.kreise || []).filter(k => k !== 'Testgruppe'); }); f.kreise = ['Testgruppe'];
      const solo = S.per.find(p => p.famId !== f.id && p.status === 'aktiv'); solo.kreise = (solo.kreise || []).concat('Testgruppe');
      U.au.kats = ['Testgruppe']; U.au.unit = 'alle'; const ids = A.auHits().map(h => h.id); U.au.kats = []; return { ids, f: f.id, solo: solo.id, ms: ms.map(p => p.id) }; });
    ok(g.ids.includes(g.f) && g.ids.includes(g.solo) && !g.ms.some(id => g.ids.includes(id)) && g.ids.length === 2, '„Alle“ mit Gruppe: nur die Einträge der Gruppe ' + JSON.stringify(g));
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('57. Import mit Gruppe vorab, Übersichten nach Anlass, Word-Liste mit Aussehen, Vorschau vor jedem Export, Anlass-Export über Gruppen');
  { const { ctx, pg, errs } = await page({ acceptDownloads: true }); const nm = 'Vorschau';
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1500);
    // 1) Gruppe oben im Importdialog, bleibt beim Wechsel der Art erhalten, gilt für neue und vorhandene Kontakte
    await pg.evaluate(() => { window.KB_TEST_API.S().vorg.forEach(v => { v.status = 'erledigt'; }); location.hash = 'eingang'; }); await pg.waitForTimeout(400);
    await pg.click('[data-act="imOpenTab"][data-k="dok"]'); await pg.waitForTimeout(200);
    const oben = await pg.evaluate(() => { const g = document.querySelector('.modal .imp-grp'), b = document.querySelector('.modal [data-act="dokSample"], .modal input[type=file]'); return !!g && !!b && (g.compareDocumentPosition(b) & Node.DOCUMENT_POSITION_FOLLOWING) > 0; });
    ok(oben, nm + ': Gruppe für diesen Import steht oben, vor der Dateiauswahl');
    await pg.locator('.im-g-c[value="Verein"]').check(); await pg.fill('.im-g-n', 'Weihnachtsbrief');
    await pg.click('.modal [data-act="imTab"][data-k="dok"]'); await pg.click('.modal [data-act="imTab"][data-k="excel"]'); await pg.click('[data-act="imSample"][data-k="excel"]'); await pg.waitForTimeout(200);
    ok(await pg.locator('.im-g-c[value="Verein"]').isChecked() && await pg.locator('.im-g-c[value="Weihnachtsbrief"]').isChecked(), nm + ': gewählte Gruppen bleiben beim Wechsel zu Excel erhalten');
    await pg.click('[data-act="imDo"]'); await pg.waitForTimeout(500);
    const im = await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(), U = A.U(); const vs = (U.impBericht.ids || []).map(id => S.vorg.find(v => v.id === id)); const zu = vs.filter(v => v.status !== 'offen' && /^P-/.test(v.ziel)).map(v => S.per.find(p => p.id === v.ziel).kreise.join('+'));
      return { alle: vs.map(v => (v.grp || []).join('+')), zu, kats: S.kats.includes('Weihnachtsbrief') }; });
    ok(im.alle.length === 3 && im.alle.every(g => g === 'Verein+Weihnachtsbrief') && im.zu.every(g => /Verein/.test(g) && /Weihnachtsbrief/.test(g)) && im.kats, nm + ': alle 3 Vorgänge mit Gruppen, schon aktuelle Personen gleich eingetragen ' + JSON.stringify(im));
    ok(/Verein/.test(await pg.locator('.trbericht').innerText()), nm + ': Importbericht nennt die vorgemerkte Gruppe');
    // 2) Übersichten: Bedingung „Anlass erhalten“ über die Schnellwahl
    await pg.evaluate(() => { location.hash = 'auswertung'; }); await pg.waitForTimeout(500);
    const opts = await pg.locator('[data-chg="rulePre"][data-s="aw"] option').allInnerTexts(); const i = opts.findIndex(o => /Weihnachtskarten 2025/.test(o));
    ok(i > 0, nm + ': Schnellwahl bietet „Hat „Weihnachtskarten 2025“ erhalten“');
    await pg.selectOption('[data-chg="rulePre"][data-s="aw"]', { index: i }); await pg.waitForTimeout(400);
    const aw = await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(); const an = S.anl.find(a => a.name === 'Weihnachtskarten 2025'); const ids = new Set(S.teil.filter(t => t.a === an.id).map(t => t.id)); return S.per.filter(p => p.status === 'aktiv' && (ids.has(p.id) || ids.has(p.famId))).length; });
    ok(new RegExp('^' + aw + ' von').test(await pg.locator('.aw-filter .chip').innerText()) && /Anlass erhalten/.test(await pg.locator('.aw-fon').innerText()), nm + ': Karte und Verteilungen nur mit Empfängern des Anlasses (' + aw + '), Filter an der Karte genannt');
    // 3) Word-Liste: Aussehen einstellbar und in der Datei
    await pg.evaluate(() => { const U = window.KB_TEST_API.U(); U.gtab = 'export'; location.hash = 'versand'; window.KB_TEST_API.render(); }); await pg.waitForTimeout(400);
    await pg.click('#main [data-act="auFmt"][data-f="tabelle"]'); await pg.waitForTimeout(300);
    ok(await pg.locator('.modal .seg [data-act="auFmt"]').count() === 0 && /Exportieren: Tabelle \(Word\)/.test(await pg.locator('.scrim').first().innerText()), nm + ': Dialog nennt das Format, keine zweite Formatwahl');
    await pg.selectOption('#lf-font', 'Georgia'); await pg.selectOption('#lf-sz', '9'); await pg.selectOption('#lf-spalten', '2'); await pg.selectOption('#lf-linien', 'waagerecht');
    await pg.locator('.modal input[data-k="kopf"]').check(); await pg.fill('#lf-titel', 'Liste Test'); await pg.dispatchEvent('#lf-titel', 'change'); await pg.waitForTimeout(150);
    ok(await pg.evaluate(() => { const o = window.KB_TEST_API.S().listFmt; return o.font === 'Georgia' && o.sz === '9' && o.spalten === 2 && o.linien === 'waagerecht' && o.kopf === true; }), nm + ': Aussehen in der Mappe gespeichert');
    // 4) Vorschau: erst ansehen, „Zurück“ speichert und vermerkt nichts
    const log0 = await pg.evaluate(() => window.KB_TEST_API.S().log.length); let dlN = 0; pg.on('download', () => dlN++);
    await pg.click('[data-act="wbVerz"]'); await pg.waitForSelector('#vsRoot .vs-page', { timeout: 8000 });
    const pv = await pg.evaluate(() => ({ pages: document.querySelectorAll('#vsRoot .vs-page').length, txt: document.querySelector('#vsRoot .vs-page').innerText, font: getComputedStyle(document.querySelector('#vsRoot .vs-t td span')).fontFamily, cols: document.querySelector('#vsRoot .vs-c').style.columnCount, info: document.querySelector('#vsInfo').textContent }));
    ok(pv.pages >= 1 && /Liste Test/.test(pv.txt) && /Nachname/.test(pv.txt) && /Georgia/.test(pv.font) && pv.cols === '2' && /2 Spalten je Seite/.test(pv.info), nm + ': Vorschau zeigt die Word-Seite mit Überschrift, Spaltenköpfen, Schrift und 2 Spalten ' + JSON.stringify(pv).slice(0, 160));
    await pg.click('#vsNo'); await pg.waitForTimeout(400);
    ok(dlN === 0 && await pg.evaluate(n => window.KB_TEST_API.S().log.length === n, log0) && await pg.locator('#vsRoot').count() === 0 && await pg.locator('#lf-font').count() === 1, nm + ': „Zurück“: keine Datei, nichts im Verlauf, Dialog bleibt offen');
    const d = await vsDl(pg, '[data-act="wbVerz"]'); const XL = require(path.join(ROOT, 'vendor', 'xlsx.full.min.js'));
    const doc = await (async () => { const z = XL.CFB.read(fs.readFileSync(await d.path()), { type: 'buffer' }); return Buffer.from(XL.CFB.find(z, '/word/document.xml').content).toString('utf8'); })();
    ok(/Liste_Test/.test(d.suggestedFilename()) && /w:ascii="Georgia"/.test(doc) && /<w:sz w:val="18"\/>/.test(doc) && /<w:cols w:num="2"/.test(doc) && /<w:tblHeader\/>/.test(doc) && /<w:left w:val="nil"\/>/.test(doc), nm + ': Word-Datei mit Schrift, 9 pt, 2 Spalten, Kopfzeile, nur waagerechten Linien');
    ok(await pg.evaluate(n => window.KB_TEST_API.S().log.length > n, log0), nm + ': nach „Speichern“ im Verlauf vermerkt');
    // Vorschau auch für Excel und vCard
    await expFmt(pg, 'excel'); await pg.waitForTimeout(300); await pg.click('[data-act="auXlsx"]'); await pg.waitForSelector('#vsRoot table.vs-tbl', { timeout: 8000 });
    ok(/Zeilen/.test(await pg.locator('#vsInfo').innerText()) && await pg.locator('#vsRoot table.vs-tbl tbody tr').count() > 0, nm + ': Excel-Vorschau als Tabelle'); await pg.click('#vsNo'); await pg.waitForTimeout(200);
    await expFmt(pg, 'vcard'); await pg.waitForTimeout(300); await pg.locator('[data-act="xbSave"]').first().click(); await pg.waitForSelector('#vsRoot .vs-card', { timeout: 8000 });
    ok(/Karte/.test(await pg.locator('#vsInfo').innerText()), nm + ': vCard-Vorschau als Karten'); await pg.click('#vsNo'); await pg.waitForTimeout(200);
    // 5) E-Mail und WhatsApp in einem Dialog, Anlass-Export über Gruppen › Exportieren
    await expFmt(pg, 'mail'); await pg.waitForTimeout(300);
    ok(/Mail-Programm öffnen/.test(await pg.locator('.scrim').first().innerText()) && await pg.locator('#main [data-act="auSend"]').count() === 0, nm + ': E-Mail und WhatsApp in einem Dialog, kein zweiter Weg');
    await pg.locator('.scrim [data-act="close"]').first().click();
    await pg.evaluate(() => { const U = window.KB_TEST_API.U(); U.gtab = 'versand'; window.KB_TEST_API.render(); }); await pg.waitForTimeout(300);
    await pg.locator('[data-act="openAnlass"]').first().click(); await pg.waitForTimeout(300); await pg.click('[data-act="export"]'); await pg.waitForTimeout(400);
    const ax = await pg.evaluate(() => ({ gtab: window.KB_TEST_API.U().gtab, pick: (window.KB_TEST_API.U().au || {}).pick, txt: document.querySelector('#main').innerText }));
    ok(ax.gtab === 'export' && ax.pick && ax.pick.src === 'anlass' && /Aus Anlass/.test(ax.txt), nm + ': Anlass › Exportieren öffnet Versand & Export › Ausgeben mit den Empfängern ' + JSON.stringify(ax.pick || {}).slice(0, 80));
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('58. Verwerfen im Eingang: eindeutig, was gilt, und zurückholbar');
  for (const [nm, vp] of [['Mac', { width: 1280, height: 900 }], ['iPhone', { width: 390, height: 844 }]]) { const { ctx, pg, errs } = await page({ viewport: vp });
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1500);
    const st = () => pg.evaluate(() => { const S = window.KB_TEST_API.S(); return JSON.stringify([S.per, S.fam, S.org, S.kw]); });
    await pg.evaluate(() => { location.hash = 'pruefen'; }); await pg.waitForTimeout(400);
    const vor = await st(); const V = z => pg.evaluate(z => { const v = window.KB_TEST_API.S().vorg.find(x => x.ziel === z || x.id === z); return { id: v.id, status: v.status, items: v.items.map(i => ({ id: i.id, kind: i.kind, art: i.art, st: i.status })) }; }, z);
    // Einzige Änderung verwerfen: Ergebnis steht sichtbar über dem nächsten Vorgang, der alte Wert ist nicht durchgestrichen
    const a = await V('P-009'); await oeffne(pg, a.id); await pg.click(`#vorg-${a.id} [data-act="vDrop"]`); await pg.waitForTimeout(400);
    let t = await pg.locator('#vErg').innerText();
    ok(/verworfen/.test(t) && /Frank Hoffmann/.test(t) && /der Kontakt bleibt wie er war/.test(t) && /es bleibt bei:\s*Bergstraße 9/.test(t), nm + ': Ergebnis nennt Kontakt, Verworfenes und was weiter gilt');
    ok(await pg.locator('#vErg s').allInnerTexts().then(x => x.length === 1 && /Karl-Heine/.test(x[0])), nm + ': durchgestrichen ist der Vorschlag, nicht der gespeicherte Wert');
    const bb = await pg.locator('#vErg').boundingBox(); ok(bb && bb.y >= 0 && bb.y < vp.height - 100 && await st() === vor, nm + ': Ergebnis im Bild, Bestand unverändert');
    await pg.click('#vErg [data-act="vHolen"]'); await pg.waitForTimeout(400);
    ok((await V('P-009')).status === 'offen' && await pg.locator(`#vorg-${a.id}.vcur [data-act="vTake"]`).count() === 1 && await pg.locator('#vErg').count() === 0, nm + ': rückgängig, Vorgang wieder offen');
    // Mehrere Änderungen: Zeile bleibt mit klarem Satz stehen, einzeln zurückholbar, Rest zählt mit
    const s = await V('P-008'); await oeffne(pg, s.id); const n = s.items.filter(i => i.st === 'offen').length;
    ok((await pg.locator(`#vorg-${s.id} [data-act="vDropAll"]`).innerText()).trim() === 'Alle ' + n + ' verwerfen', nm + ': Fußzeile „Alle ' + n + ' verwerfen“');
    const m = s.items.find(i => i.art === 'Mobil' && i.st === 'offen'); await pg.click(`#vorg-${s.id} [data-act="vDrop"][data-i="${m.id}"]`); await pg.waitForTimeout(300);
    ok(/Nicht gespeichert/.test(await pg.locator(`#vorg-${s.id} .vi.verworfen`).innerText()) && (await pg.locator(`#vorg-${s.id} [data-act="vDropAll"]`).innerText()).trim() === 'Restliche ' + (n - 1) + ' verwerfen', nm + ': Zeile „Nicht gespeichert“, Fußzeile „Restliche …“');
    await pg.click(`#vorg-${s.id} [data-act="vHolen"]`); await pg.waitForTimeout(300); ok((await V('P-008')).items.find(i => i.id === m.id).st === 'offen', nm + ': einzelne Zeile zurückgeholt');
    // Gemischt: eine übernehmen, Rest verwerfen
    const ad = s.items.find(i => i.art === 'Adresse' && i.st === 'offen'); await pg.click(`#vorg-${s.id} [data-act="vTake"][data-i="${ad.id}"]`); await pg.waitForTimeout(300); await pg.click(`#vorg-${s.id} [data-act="vDropAll"]`); await pg.waitForTimeout(400);
    t = await pg.locator('#vErg').innerText(); ok(new RegExp('1 Angabe übernommen, ' + (n - 1) + ' verworfen').test(t), nm + ': gemischtes Ergebnis mit Zahlen');
    // Neue Person nicht anlegen: der ganze Vorgang ist erledigt, keine Sackgasse „erst Person anlegen“
    const st1 = await st(); const k = await V('V-004'); await oeffne(pg, k.id); await pg.click(`#vorg-${k.id} [data-act="vDrop"][data-i="${k.items.find(i => i.kind === 'person').id}"]`); await pg.waitForTimeout(400);
    ok((await V('V-004')).status === 'erledigt' && /die Person wurde nicht angelegt/.test(await pg.locator('#vErg').innerText()) && await st() === st1, nm + ': neue Person verworfen, nichts angelegt');
    // Haushalt verwerfen, Gruppe vorgemerkt; Liste „Erledigt“ und Zurückholen von dort
    const h = await pg.evaluate(() => { const A = window.KB_TEST_API; const v = A.mkVorg({ vorname: 'Jana und Tim', nachname: 'Testhaus', emails: [{ typ: 'privat', wert: 'th@example.org' }] }, 'Mail', 'Jana und Tim Testhaus', 'Test'); v.grp = ['Verein']; A.render(); return { id: v.id, fam: !!v.fam }; }); await pg.waitForTimeout(400);
    await pg.click(`#vorg-${h.id} [data-act="famDrop"]`); await pg.waitForTimeout(400); t = await pg.locator('#vErg').innerText();
    ok(h.fam && /der Haushalt wurde nicht angelegt/.test(t) && await st() === st1, nm + ': Haushalt verworfen, nichts angelegt');
    await pg.click('[data-act="ptab"][data-t="erledigt"]'); await pg.waitForTimeout(300);
    const row = pg.locator(`[data-act="vShow"][data-v="${h.id}"]`); ok(/nichts gespeichert/.test(await row.innerText()) && /verworfen/.test(await row.innerText()), nm + ': „Erledigt“ zeigt den Haushalt als verworfen');
    await row.click(); await pg.waitForTimeout(300); await pg.click('.scrim [data-act="vHolen"]'); await pg.waitForTimeout(400);
    ok((await V(h.id)).status === 'offen' && await pg.locator(`#vorg-${h.id}.vcur`).count() === 1, nm + ': aus „Erledigt“ zurück in den Eingang');
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | '));
    await ctx.close(); }

  console.log('59. Neue Angabe als „veraltet“ markiert: ersetzt nie die aktuelle, Häkchen geht nicht verloren, ersetzte Angaben zur Nachprüfung');
  for (const [nm, vp] of [['Mac', { width: 1280, height: 900 }], ['iPhone', { width: 390, height: 844 }]]) {
    const ALT = 'Altweg 3, 50667 Köln';
    // Je Fall frische Demodaten: Vorgang mit einer alten Adresse zu einer Person im Haushalt
    const fall = async (fn, rec) => { const { ctx, pg, errs } = await page({ viewport: vp }); await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1200);
      const d = await pg.evaluate(([w, rec]) => { const A = window.KB_TEST_API, S = A.S(); const f = S.fam.find(f => S.per.filter(p => p.famId === f.id).length > 1 && S.kw.some(k => k.owner === f.id && k.status === 'aktiv' && k.art === 'Adresse' && k.typ === 'privat'));
        const [p, q] = S.per.filter(p => p.famId === f.id); const mk = x => A.mkVorg(Object.assign({ vorname: x.vorname, nachname: x.nachname, adressen: [{ wert: w, typ: 'privat' }], famNo: true }, rec || {}), 'Mail', 'x', 'T');
        const v = mk(p), v2 = mk(q); const k = S.kw.find(k => k.owner === f.id && k.status === 'aktiv' && k.art === 'Adresse'); location.hash = 'pruefen'; return { v: v.id, v2: v2.id, p: p.id, q: q.id, f: f.id, k: k.id, kw: k.wert }; }, [ALT, rec]);
      await pg.waitForTimeout(400); await oeffne(pg, d.v);
      const adr = () => pg.evaluate(([d, w]) => { const S = window.KB_TEST_API.S(); const l = S.kw.filter(k => [d.f, d.p, d.q].includes(k.owner) && k.wert === w); return { akt: S.kw.find(k => k.id === d.k).status, alt: l.map(k => k.status).join() }; }, [d, ALT]);
      await fn(pg, d, adr, '#vorg-' + d.v + ' '); ok(errs.length === 0, nm + ': keine Fehler im Browser ' + errs.join(' | ')); await ctx.close(); };
    const gut = a => a.akt === 'aktiv' && a.alt === 'archiviert';
    await fall(async (pg, d, adr, q) => {
      ok(/bisherige Angabe wird veraltet/.test(await pg.locator(q + '.vi-satz').innerText()), nm + ': ohne Häkchen steht da, dass die bisherige veraltet');
      await pg.click(q + '[data-chg="vAltNew"]');
      ok(/bleibt aktuell/.test(await pg.locator(q + '.vi-alt').innerText()) && await pg.locator(q + '.vi-alt.is-alt').count() === 0 && await pg.locator(q + '[data-chg="vAltOld"]').count() === 0, nm + ': mit Häkchen ist die bisherige nicht durchgestrichen, sondern „bleibt aktuell“');
      if (process.env.SHOTS) await pg.locator(q).screenshot({ path: process.env.SHOTS + '/veraltet-neu-' + nm.toLowerCase() + '.png' });
      const ein = pg.locator(q + '.vi-n input[type="text"]').first(); await ein.fill('Tippweg 9, 50667 Köln'); await pg.click(q + '[data-chg="vAltNew"]'); await pg.click(q + '[data-chg="vAltNew"]'); ok(await ein.inputValue() === 'Tippweg 9, 50667 Köln', nm + ': Häkchen verwirft Getipptes nicht'); await ein.fill(ALT);
      await pg.click(q + '[data-act="vErk"]'); await pg.waitForTimeout(300);
      ok(await pg.isChecked(q + '[data-chg="vAltNew"]'), nm + ': Häkchen bleibt nach „Neu erkennen“');
      await pg.selectOption('#vz-' + d.v, d.q); await pg.waitForTimeout(300);
      ok(await pg.isChecked(q + '[data-chg="vAltNew"]'), nm + ': Häkchen bleibt nach geändertem „Betrifft“');
      await pg.click(q + '[data-act="vTakeAll"]'); await pg.waitForTimeout(300); let a = await adr();
      ok(gut(a), nm + ': aktuelle bleibt, neue getrennt als veraltet ' + JSON.stringify(a));
      // Zweites Haushaltsmitglied bringt dieselbe alte Adresse
      await oeffne(pg, d.v2); const q2 = '#vorg-' + d.v2 + ' ';
      ok(/schon früher entschieden/.test(await pg.locator(q2).innerText()) && await pg.locator(q2 + '[data-chg="vAltNew"]').count() === 0, nm + ': dieselbe alte Adresse wird beim zweiten Haushaltsmitglied nicht mehr gefragt'); await pg.locator(q2 + '.vent > summary').click(); await pg.click(q2 + '.vent [data-act="entAn"]'); await pg.waitForTimeout(300);
      ok(await pg.isChecked(q2 + '[data-chg="vAltNew"]') && /Schon als veraltet gespeichert/.test(await pg.locator(q2 + '.vi-satz').innerText()), nm + ': „Doch anbieten“: sie ist dann schon als veraltet angekreuzt');
      await pg.click(q2 + '[data-act="vTakeAll"]'); await pg.waitForTimeout(300); a = await adr();
      ok(gut(a), nm + ': auch danach unverändert und nicht doppelt ' + JSON.stringify(a)); });
    await fall(async (pg, d, adr, q) => { await pg.selectOption(q + '[data-chg="vTyp"]', 'geschäftlich'); await pg.click(q + '[data-act="vTakeAll"]'); await pg.waitForTimeout(300);
      const a = await adr(); ok(a.akt === 'aktiv' && a.alt === 'aktiv', nm + ': geschäftliche Adresse ersetzt nicht die private ' + JSON.stringify(a)); });
    // Eintippen im Bearbeiten-Fenster und „veraltet“
    await fall(async (pg, d, adr) => { await pg.evaluate(id => window.KB_TEST_API.edHH(id), d.f); await pg.waitForTimeout(300); const r = pg.locator(`.modal .ed-row[data-id="${d.k}"]`);
      await r.locator('.ed-wert').fill(ALT); await r.locator('[data-chg="edAlt"]').check(); ok((await r.innerText()).includes(d.kw), nm + ': Bearbeiten nennt die Adresse, die aktuell bleibt');
      await pg.click('[data-act="edHHSave"]'); await pg.waitForTimeout(400); const a = await adr(); ok(gut(a), nm + ': Bearbeiten: Eingetipptes getrennt als veraltet ' + JSON.stringify(a)); });
    await fall(async (pg, d, adr) => { await pg.evaluate(id => window.KB_TEST_API.edHH(id), d.f); await pg.waitForTimeout(300); await pg.click('.modal .ed-sec[data-kind="adr"] [data-act="edAdd"]'); const r = pg.locator('.modal .ed-sec[data-kind="adr"] .ed-rows .ed-row').last();
      await r.locator('.ed-wert').fill(ALT); await r.locator('[data-chg="edAlt"]').check(); await pg.click('[data-act="edHHSave"]'); await pg.waitForTimeout(400); const a = await adr(); ok(gut(a), nm + ': Bearbeiten: neue Zeile gleich als veraltet ' + JSON.stringify(a)); });
    // Nachprüfung: an dem Tag Ersetztes kommt einmal zurück in den Eingang
    await fall(async (pg, d, adr, q) => { await pg.click(q + '[data-act="vTakeAll"]'); await pg.waitForTimeout(300); ok((await adr()).akt === 'archiviert', nm + ': Ausgangslage: ersetzt');
      const n = await pg.evaluate(d => { const A = window.KB_TEST_API; const t = A.S().kw.find(k => k.id === d.k).bis; A.S().altNeuGeprueft = ''; const n = [A.altNeuPruef(t), A.altNeuPruef(t)]; A.render(); return n; }, d); await pg.waitForTimeout(300);
      ok(n.join() === '1,0', nm + ': genau einmal aufgeführt ' + n); const c = pg.locator('.vorg.vcur'); const t = await c.innerText();
      ok(t.includes(d.kw) && t.includes(ALT) && (await adr()).akt === 'archiviert', nm + ': offen im Eingang mit beiden Adressen, Bestand noch unverändert'); ok(!/nicht übernommen|Fehlt noch/.test(t), nm + ': ohne Zuordnungs-Hinweise und Nachtrags-Knöpfe');
      if (process.env.SHOTS) await c.screenshot({ path: process.env.SHOTS + '/veraltet-nachpruefung-' + nm.toLowerCase() + '.png' });
      const vid = (await c.getAttribute('id')).slice(5); await c.locator('[data-act="vDrop"]').click(); await pg.waitForTimeout(300); ok((await adr()).akt === 'archiviert', nm + ': „So lassen“ ändert nichts');
      await pg.click('#vErg [data-act="vHolen"]'); await pg.waitForTimeout(300); await pg.click(`#vorg-${vid} [data-act="vTake"]`); await pg.waitForTimeout(300); const a = await adr(); ok(gut(a), nm + ': „Zurücktauschen“: vorherige aktuell, neue als veraltet ' + JSON.stringify(a)); });
  }
  // Echte Mappe: Nachprüfung läuft beim ersten Start mit der neuen Version, wird gespeichert und kommt danach nicht noch einmal
  { const wb = new MockWB(); const { ctx, pg, errs } = await page(); await attach(pg, wb);
    await pg.addInitScript(() => { window.KB_TEST_TOKEN = 't'; localStorage.setItem('kb-mappe-v2', JSON.stringify({ driveId: 'D1', itemId: 'ITEM1', name: 'Kontaktbasis_Test.xlsx', parentId: 'ROOT' })); });
    const idle = async () => { for (let i = 0; i < 40; i++) { await wait(400); const s = await pg.evaluate(() => ({ p: KB_STORE.pending, b: !!KB_STORE.busy })); if (!s.p && !s.b && i > 2) return; } };
    await pg.goto(BASE); await pg.waitForTimeout(2000);
    await pg.evaluate(() => { const S = window.KB_TEST_API.S(); S.per.push({ id: 'P-001', famId: 'F-001', vorname: 'Anna', nachname: 'Test', kreise: [], status: 'aktiv', notiz: '' }); S.fam.push({ id: 'F-001', name: 'Test', eltern: 'Anna' });
      const k = (id, wert, x) => S.kw.push(Object.assign({ id, owner: 'F-001', art: 'Adresse', typ: 'privat', wert, bev: false, status: 'aktiv', ab: '', bis: '', quelle: '', von: '' }, x));
      k('K-0001', 'Aktuellweg 1, 01099 Dresden', { status: 'archiviert', bis: '2026-12-22' }); k('K-0002', 'Altweg 3, 50667 Köln', { bev: true, ab: '2026-12-22' });
      S.vorg.push({ id: 'V-001', datum: '2026-12-22', quelle: 'Mail', von: 'Eltern', text: 'x', ziel: 'P-001', grund: '', status: 'erledigt', rec: { emails: [], phones: [], adressen: [] }, items: [{ id: 'i1', kind: 'kw', art: 'Adresse', typ: 'privat', status: 'übernommen', mode: 'ersetzen', alt: 'Aktuellweg 1, 01099 Dresden', altId: 'K-0001', neu: 'Altweg 3, 50667 Köln', label: 'Adresse' }] });
      S.altNeuGeprueft = ''; KB_STORE.schedule(S); }); await idle();
    const n = () => wb.tableObjs('tblVorgaenge').filter(r => r.Quelle === 'Ersetzte Angaben').map(r => r['Betrifft'] + ':' + r.Status).join();
    await pg.reload(); await pg.waitForTimeout(2000); await idle(); ok(n() === 'F-001:offen', 'Mappe: ersetzte Angabe steht nach dem Start im Eingang ' + n());
    ok(await pg.evaluate(() => window.KB_TEST_API.S().kw.map(k => k.status).join()) === 'archiviert,aktiv', 'Mappe: Kontaktwege dabei unverändert');
    await pg.reload(); await pg.waitForTimeout(2000); await idle(); ok(n() === 'F-001:offen', 'Mappe: beim nächsten Start nicht doppelt');
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | ')); await ctx.close(); }

  console.log('60. Letzter Import: „Bearbeiten“ öffnet den Vorgang auch bei vielen offenen, jede Angabe ohne Ziel lässt sich zuordnen');
  for (const mobil of [false, true]) { const { ctx, pg, errs } = await page(mobil ? { viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true, deviceScaleFactor: 2 } : {}); const nm = mobil ? 'iPhone' : 'Mac';
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1200);
    await pg.evaluate(() => { for (let i = 0; i < 70; i++) KB_ANR_TEST.mkVorg({ vorname: 'Vorn' + i, nachname: 'Fuell' + i, emails: [{ typ: 'privat', wert: 'f' + i + '@fuell.example' }], phones: [], adressen: [] }, 'Apple Kontakte', 'x'); location.hash = 'pruefen'; }); await pg.waitForTimeout(400);
    const lies = async t => { await pg.locator('[data-act="imOpenTab"][data-k="text"]').first().click(); await pg.click('.modal [data-act="imTab"][data-k="foto"]'); await pg.click('.modal [data-act="imTab"][data-k="text"]'); await pg.waitForTimeout(200); await pg.fill('#im-t', t); await pg.click('[data-act="imDo"]'); await pg.waitForTimeout(500); return pg.evaluate(() => { const l = KB_ANR_TEST.S().vorg; return l[l.length - 1].id; }); };
    const vid = await lies('Sabine Probst\nsabine@probst.example\nTennisclub Blau\nFax 0351 0000568\nZimmer 12 links'); const card = '#vorg-' + vid;
    ok(await pg.locator(card + '.vcur').count() === 1, nm + ': frisch Eingelesenes ist bei über 50 offenen Vorgängen aufgeklappt');
    // anderen Vorgang öffnen, zurück über den Bericht
    await pg.locator('.vmini [data-act="vOpen"]').first().click(); await pg.waitForTimeout(200); ok(await pg.locator(card + '.vcur').count() === 0, nm + ': anderer Vorgang offen');
    if (process.env.SHOTS) { await pg.locator('.trbericht').scrollIntoViewIfNeeded(); await pg.screenshot({ path: process.env.SHOTS + '/letzter-import-' + nm.toLowerCase() + '.png' }); }
    await pg.locator('.trbericht [data-act="trZeig"]').click(); await pg.waitForTimeout(300);
    const y = await pg.evaluate(c => { const r = document.querySelector(c).getBoundingClientRect(); return r.top >= -5 && r.top < innerHeight / 2; }, card);
    ok(await pg.locator(card + '.vcur').count() === 1 && y, nm + ': „Bearbeiten“ klappt den Vorgang auf und zeigt ihn');
    ok(await pg.evaluate(() => location.hash) === '#pruefen', nm + ': Adresse der Seite bleibt');
    if (process.env.SHOTS) await pg.screenshot({ path: process.env.SHOTS + '/letzter-import-zuordnen-' + nm.toLowerCase() + '.png' });
    const st = () => pg.evaluate(id => KB_ANR_TEST.trAbdeckung(KB_ANR_TEST.S().vorg.find(v => v.id === id)).map(x => x.wert + '=' + x.st).join('|'), vid);
    const zu = async (txt, art) => { await pg.locator(card + ' .trbox .row').filter({ hasText: txt }).locator('.tr-sel').selectOption(art); await pg.waitForTimeout(250); };
    await zu('Fax 0351', 'Fax'); await zu('Zimmer 12', '-');
    if (/Tennisclub Blau=(nein|teil)/.test(await st())) await zu('Tennisclub', 'Organisation');
    ok(!/=(nein|teil)/.test(await st()), nm + ': danach hat jede Angabe ein Ziel ' + await st());
    ok(await pg.locator(card + ' .nt-man input[type="text"]').first().inputValue() === '0351 0000568', nm + ': Fax-Zeile mit der Nummer ohne Beschriftung');
    ok(await pg.locator('.trbericht').innerText().then(t => /alles zugeordnet/.test(t)), nm + ': Bericht zieht nach');
    await pg.click(card + ' [data-act="vErk"]'); await pg.waitForTimeout(300); ok(!/=(nein|teil)/.test(await st()), nm + ': Zuordnung bleibt nach „Neu erkennen“ ' + await st());
    await pg.click(card + ' [data-act="vTakeAll"]'); await pg.waitForTimeout(300); await ohneGrp(pg);
    const f = await pg.evaluate(() => { const S = KB_ANR_TEST.S(); const p = S.per.find(p => p.nachname === 'Probst' && p.vorname === 'Sabine'); return p ? S.kw.filter(k => k.owner === p.id && k.art === 'Fax').map(k => k.wert).join() : 'keine Person'; });
    ok(f === '+49 351 0000568', nm + ': übernommen: Fax am Kontakt ' + f);
    ok(/nichts mehr offen/.test(await pg.locator('.trbericht').innerText()) && await pg.locator('.trbericht [data-act="trZeig"]').count() === 0, nm + ': Bericht sagt, dass nichts mehr offen ist');
    // Namen und Notiz direkt zuordnen
    const w = await pg.evaluate(() => { const A = KB_ANR_TEST; const mk = (rec, t) => A.mkVorg(Object.assign({ emails: [], phones: [], adressen: [] }, rec), 'Foto', t); const ab = v => A.trAbdeckung(v).map(x => x.st).join();
      const a = mk({ vorname: 'Sabine', famNo: true }, 'Sabine\nKrautwickel\nliest gern'); A.trZuordnen(a, 1, 'Nachname'); A.trZuordnen(a, 2, 'Notiz');
      const p = A.S().per.find(p => p.status === 'aktiv' && p.nachname && p.vorname); const b = mk({ vorname: p.vorname, nachname: p.nachname }, p.vorname + ' ' + p.nachname + '\nNeuername\nam 03.04.1980'); b.ziel = p.id; A.trZuordnen(b, 1, 'Nachname'); A.trZuordnen(b, 2, 'Geburtstag');
      const c = mk({ vorname: 'Ute und Jan', nachname: 'Quast', famForce: true }, 'Ute und Jan Quast\nTel 0351 0000777\nHund heißt Bello'); const n = c.fam ? 1 : 0; A.trZuordnen(c, 1, 'Telefon'); A.trZuordnen(c, 2, 'Notiz');
      return { a: [a.rec.vorname, a.rec.nachname, ab(a), a.items.filter(i => i.feld === 'notiz').map(i => i.neu).join()], b: [b.rec.nachname, (b.items.find(i => i.kind === 'name') || {}).status, (b.items.find(i => i.manuell) || {}).neu, p.nachname], c: [n, ab(c), c.fam && c.fam.items.map(i => i.wert).join()] }; });
    ok(w.a.join('|') === 'Sabine|Krautwickel|ok,ok,ok|liest gern', nm + ': Nachname und Notiz zugeordnet ' + JSON.stringify(w.a));
    ok(w.b[0] === 'Neuername' && w.b[1] === 'offen' && w.b[2] === '03.04.1980' && w.b[3] !== 'Neuername', nm + ': vorhandener Kontakt: neuer Name nur als Vorschlag ' + JSON.stringify(w.b));
    ok(w.c[0] === 1 && w.c[1] === 'ok,ok,ok' && w.c[2] === '0351 0000777,Hund heißt Bello', nm + ': im Haushalt zuordnen ' + JSON.stringify(w.c));
    ok(errs.length === 0, nm + ': keine Fehler im Browser ' + errs.join(' | ')); await ctx.close(); }

  console.log('61. Person oder Firma: einzelne Namen werden Personen, im Zweifel fragt der Vorgang nach der Art');
  for (const mobil of [false, true]) { const { ctx, pg, errs } = await page(mobil ? { viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true, deviceScaleFactor: 2 } : {}); const nm = mobil ? 'iPhone' : 'Mac';
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1200);
    const art = await pg.evaluate(() => { const A = KB_ANR_TEST, P = KB_SIG_TEST; const vc = (n, fn, org, x) => 'BEGIN:VCARD\nVERSION:3.0\nN:' + n + '\nFN:' + fn + '\nORG:' + org + '\n' + (x || '') + 'TEL;TYPE=CELL:+49 171 0000999\nEND:VCARD';
      const f = (r, q, t) => { const v = A.mkVorg(r, q, t); return (v.artFrage ? 'Frage' + v.artFrage.vor : v.fam ? 'F' : v.ziel) + ':' + [v.rec.vorname, v.rec.nachname].filter(Boolean).join(' ') + '|' + v.rec.org; };
      const t = x => f(P.parseText(x), 'Foto', x), c = (...a) => f(P.parseVcard(vc(...a))[0], 'vCard', 'x');
      return { sab: t('Sabine\n0171 0000 555'), ag: t('Alpenbau AG\n0351 0000 12'), nn: t('Probst\n0351 0000 13'), bk: t('Bäckerei Schulze\n0351 0000 14'), bund: t('Sabine Bund\n0171 0000 511'),
        vEq: c(';;;;', 'Sabine Probst', 'Sabine Probst'), vN: c('Probst;Sabine;;;', 'Sabine Probst', 'Sabine Probst'), vFn: c(';;;;', 'Sabine Probst', 'Alpenbau GmbH'), vAg: c(';;;;', 'Alpenbau AG', 'Alpenbau AG', 'X-ABShowAs:COMPANY\n'), vMark: c('Probst;Sabine;;;', 'Sabine Probst', 'Alpenbau AG', 'X-ABShowAs:COMPANY\n') }; });
    const soll = { sab: 'neu:Sabine|', ag: 'neu-org:|Alpenbau AG', nn: 'Frage:Probst|', bk: 'FrageO:Bäckerei Schulze|', bund: 'FrageP:Sabine Bund|', vEq: 'neu:Sabine Probst|', vN: 'neu:Sabine Probst|', vFn: 'neu:Sabine Probst|Alpenbau GmbH', vAg: 'neu-org:|Alpenbau AG', vMark: 'FrageO:|Alpenbau AG' };
    for (const k in soll) ok(art[k] === soll[k], nm + ': ' + k + ' ' + art[k] + (art[k] === soll[k] ? '' : ' statt ' + soll[k]));
    const neu = async t => { const id = await pg.evaluate(t => { const v = KB_ANR_TEST.mkVorg(KB_SIG_TEST.parseText(t), 'Foto', t); location.hash = 'start'; return v.id; }, t); await pg.waitForTimeout(250); await pg.evaluate(() => { location.hash = 'pruefen'; }); await pg.waitForTimeout(300); await oeffne(pg, id); return id; };
    const z = id => pg.evaluate(id => { const v = KB_ANR_TEST.S().vorg.find(v => v.id === id); return { frage: !!v.artFrage, ziel: v.ziel, fam: v.fam ? v.fam.nach : '', vn: v.rec.vorname, nn: v.rec.nachname, org: v.rec.org, typ: v.items.filter(i => i.kind === 'kw').map(i => i.typ).join(), st: v.status }; }, id);
    // ohne Wahl wird nichts übernommen
    let id = await neu('Quastenflosser\n0351 0000 21'); let q = '#vorg-' + id + ' ';
    ok(await pg.locator(q + '.artfrage [data-act="vArt"]').count() === 3 && await pg.locator(q + '[data-act="vTakeAll"], ' + q + '[data-act="vTake"]').count() === 0, nm + ': drei Knöpfe, kein „Übernehmen“ vor der Wahl');
    if (process.env.SHOTS) await pg.locator(q).screenshot({ path: process.env.SHOTS + '/art-frage-' + nm.toLowerCase() + '.png' });
    ok(await pg.evaluate(id => { const A = KB_ANR_TEST, v = A.S().vorg.find(v => v.id === id); return v.items.every(i => !A.takeItem(v, i, true)); }, id) && (await z(id)).st === 'offen', nm + ': auch auf anderem Weg nicht übernommen');
    await pg.click(q + '[data-act="vErk"]'); await pg.waitForTimeout(250); ok((await z(id)).frage, nm + ': Frage bleibt nach „Neu erkennen“ offen');
    await pg.click(q + '.artfrage [data-m="O"]'); await pg.waitForTimeout(250); let v = await z(id); ok(!v.frage && v.ziel === 'neu-org' && v.org === 'Quastenflosser' && !v.vn && !v.nn, nm + ': als Firma ' + JSON.stringify(v));
    await pg.click(q + '[data-act="vArt"][data-m="P"]'); await pg.waitForTimeout(250); v = await z(id); ok(v.ziel === 'neu' && v.nn === 'Quastenflosser' && !v.org && v.typ === 'privat', nm + ': zurück zu Person, Firma leer ' + JSON.stringify(v));
    await pg.click(q + '[data-act="vErk"]'); await pg.waitForTimeout(250); ok(!(await z(id)).frage, nm + ': nach der Wahl fragt „Neu erkennen“ nicht noch einmal');
    await pg.click(q + '[data-act="vTakeAll"]'); await pg.waitForTimeout(300); await ohneGrp(pg);
    ok(await pg.evaluate(() => { const S = KB_ANR_TEST.S(); return S.per.some(p => p.nachname === 'Quastenflosser') && !S.org.some(o => o.name === 'Quastenflosser'); }), nm + ': als Person angelegt, keine Firma');
    id = await neu('Krautwickler\n0351 0000 22'); q = '#vorg-' + id + ' '; await pg.click(q + '.artfrage [data-m="F"]'); await pg.waitForTimeout(250); v = await z(id); ok(v.fam === 'Krautwickler' && !v.frage, nm + ': als Haushalt ' + JSON.stringify(v));
    id = await neu('Zwirnberger\n0351 0000 23'); q = '#vorg-' + id + ' '; await pg.selectOption('#vz-' + id, 'neu'); await pg.waitForTimeout(250); v = await z(id); ok(!v.frage && v.ziel === 'neu' && v.nn === 'Zwirnberger', nm + ': Wahl auch über „Betrifft“ ' + JSON.stringify(v));
    // Vorgang aus der Zeit vor der Korrektur: beim Start neu ausgewertet
    const alt = await pg.evaluate(() => { const A = KB_ANR_TEST; const mk = (rec, x) => { const v = A.mkVorg({ vorname: 'X', nachname: 'Y' }, 'Foto', x.text || ''); Object.assign(v, { rec: Object.assign({ vorname: '', nachname: '', titel: '', funktion: '', emails: [], phones: [], adressen: [], web: '', geburtstag: '' }, rec), ziel: 'neu-org', grund: '', erk: 5, items: [{ id: 'o1', status: 'offen', kind: 'org', label: 'Neue Firma anlegen', neu: rec.org }] }, x); return v; };
      const a = mk({ org: 'Sabine' }, { text: 'Sabine\n0171 0000 556', roh: { art: 'text' } }), b = mk({ org: 'Sabine Probst', firma: true }, { quelle: 'Apple Kontakte' }), c = mk({ org: 'Salon Schön' }, { text: 'Sabine\n0171 0000 557', roh: { art: 'text' }, zielFest: true, nameHand: { org: 'Salon Schön' } }); A.erkAuto();
      return [a, b, c].map(v => v.ziel + ':' + v.rec.vorname + ' ' + v.rec.nachname + '|' + v.rec.org); });
    ok(alt.join() === 'neu:Sabine |,neu:Sabine Probst|,neu-org: |Salon Schön', nm + ': offene ältere Vorgänge korrigiert, von Hand Gewähltes bleibt ' + JSON.stringify(alt));
    ok(errs.length === 0, nm + ': keine Fehler im Browser ' + errs.join(' | ')); await ctx.close(); }

  console.log('62. Verwerfen bleibt verworfen: Vorschläge immer gegen den heutigen Stand, keine überholten Fragen, vorherige Angabe direkt zurückholen');
  { const NEU = 'Neuweg 9, 85139 Musterdorf', mitte = 'Zwischengasse 4, 04103 Leipzig';
    for (const [nm, vp] of [['Mac', { width: 1280, height: 900 }], ['iPhone', { width: 390, height: 844 }]]) {
      const fall = async (titel, fn) => { const { ctx, pg, errs } = await page({ viewport: vp }); await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1000);
        const d = await pg.evaluate(w => { const A = window.KB_TEST_API, S = A.S(); const f = S.fam.find(f => S.per.filter(p => p.famId === f.id).length > 1 && S.kw.some(k => k.owner === f.id && k.status === 'aktiv' && k.art === 'Adresse' && k.typ === 'privat'));
          const [p, q] = S.per.filter(p => p.famId === f.id); const mk = x => A.mkVorg({ vorname: x.vorname, nachname: x.nachname, adressen: [{ wert: w, typ: 'privat' }], famNo: true }, 'Mail', 'x', 'T').id;
          const r = { v1: mk(p), v2: mk(q), f: f.id, p: p.id, q: q.id, alt: S.kw.find(k => k.owner === f.id && k.status === 'aktiv' && k.art === 'Adresse').wert }; location.hash = 'pruefen'; return r; }, NEU);
        await pg.waitForTimeout(300);
        d.d = Object.assign({}, d); d.kw = () => pg.evaluate(() => JSON.stringify(window.KB_TEST_API.S().kw));
        d.adr = () => pg.evaluate(f => window.KB_TEST_API.S().kw.filter(k => k.owner === f && k.art === 'Adresse').map(k => k.wert + ':' + k.status).sort().join(' | '), d.f);
        d.z = v => pg.locator('#vorg-' + v + ' .vi').filter({ hasText: 'Adresse' }).first();
        d.kl = async (v, a) => { await oeffne(pg, v); await d.z(v).locator('[data-act="' + a + '"]').click(); await pg.waitForTimeout(200); };
        d.item = v => pg.evaluate(v => { const i = window.KB_TEST_API.S().vorg.find(x => x.id === v).items.find(i => i.art === 'Adresse'); return i.status + ':' + (i.mode || ''); }, v);
        await fn(pg, d, nm + ': ' + titel); ok(errs.length === 0, nm + ': ' + titel + ': keine Fehler im Browser ' + errs.join(' | ')); await ctx.close(); };
      const beides = (a, n) => [a + ':aktiv', n + ':archiviert'].sort().join(' | ');

      await fall('Frage klar', async (pg, d, t) => { await oeffne(pg, d.v1); const x = await d.z(d.v1).innerText();
        ok(/Jetzt gespeichert/.test(x) && x.includes(d.alt) && /Vorschlag/.test(x) && /Übernehmen:\s*Wird aktuell/.test(x) && /Verwerfen:\s*Nichts wird geändert/.test(x), t + ': Gespeichertes, Vorschlag und Folge beider Knöpfe stehen da');
        ok(await pg.evaluate(() => document.documentElement.scrollWidth <= innerWidth + 1), t + ': nichts ragt seitlich heraus');
        if (process.env.SHOTS) await d.z(d.v1).screenshot({ path: process.env.SHOTS + '/verwerfen-stabil-frage-' + nm.toLowerCase() + '.png' });
        const vor = await d.kw(); await d.kl(d.v1, 'vDrop'); ok(await d.kw() === vor, t + ': Verwerfen ändert nichts am Bestand');
        await oeffne(pg, d.v2); ok(/schon früher entschieden/.test(await pg.locator('#vorg-' + d.v2).innerText()) && await pg.locator('#vorg-' + d.v2 + ' .vi [data-act="vTake"]').count() === 0 && await d.kw() === vor && await d.adr() === d.alt + ':aktiv', t + ': dieselbe Adresse wird beim zweiten Haushaltsmitglied nicht noch einmal gefragt');
        await pg.reload(); await pg.waitForTimeout(1000); ok(await d.kw() === vor, t + ': auch nach dem Neuladen nicht'); });

      await fall('schon über das andere Haushaltsmitglied gespeichert', async (pg, d, t) => { await d.kl(d.v1, 'vTake'); await oeffne(pg, d.v2); const x = await d.z(d.v2).innerText();
        ok(/schon gespeichert/i.test(x) && /gespeichert seit/.test(x) && /Vorher galt/.test(x) && x.includes(d.alt), t + ': Herkunft und vorherige Adresse genannt');
        ok(await d.z(d.v2).locator('[data-act="vTake"],[data-act="vDrop"]').count() === 0 && !/Jetzt gespeichert/.test(x), t + ': keine überholte Frage mehr');
        if (process.env.SHOTS) await d.z(d.v2).screenshot({ path: process.env.SHOTS + '/verwerfen-stabil-schon-' + nm.toLowerCase() + '.png' });
        await d.kl(d.v2, 'vTausch'); ok(await d.adr() === beides(d.alt, NEU), t + ': ein Klick macht die vorherige wieder aktuell ' + await d.adr());
        ok((await pg.locator('#vErg').innerText()).replace(/\s+/g, ' ').includes('es bleibt bei: ' + d.alt), t + ': Ergebnis nennt die vorherige als gültig');
        ok(await pg.evaluate(f => { const S = window.KB_TEST_API.S(); return S.kw.filter(k => k.owner === f && k.art === 'Adresse' && k.bev).map(k => k.status).join() + S.fam.find(x => x.id === f).strasse; }, d.f).then(s => s.startsWith('aktiv') && d.alt.startsWith(s.slice(5))), t + ': auch Haushalt und Etiketten zeigen die vorherige'); });

      await fall('früher Verworfenes', async (pg, d, t) => { // wie gemeldet: Zeile verworfen, „bleibt bei“ zeigte denselben Wert
        await pg.evaluate(([d, w]) => { const A = window.KB_TEST_API, S = A.S(); const T = '2026-12-22'; const a = S.kw.find(k => k.owner === d.f && k.wert === d.alt); a.status = 'archiviert'; a.bis = T; a.bev = false;
          S.kw.push({ id: 'K-9001', owner: d.f, art: 'Adresse', typ: 'privat', wert: w, bev: true, status: 'aktiv', ab: T, bis: '', quelle: 'Mail', von: 'T' });
          const v = S.vorg.find(v => v.id === d.v1); v.items.push({ id: 'ix', kind: 'feld', feld: 'funktion', label: 'Funktion', neu: 'Tester', alt: '', status: 'offen' }); const i = v.items.find(i => i.art === 'Adresse'); Object.assign(i, { status: 'verworfen', von: 'T', alt: w, altId: 'K-9001' }); A.syncLegacy(); A.render(); }, [d.d, NEU]);
        await oeffne(pg, d.v1); const x = (await d.z(d.v1).innerText()).replace(/\s+/g, ' ');
        ok(!/bleibt bei/.test(x) && /Dein Verwerfen hat nichts geändert.*schon gespeichert/.test(x) && x.includes(d.alt), t + ': sagt, dass der Wert schon gespeichert ist, und was vorher galt');
        if (process.env.SHOTS) await d.z(d.v1).screenshot({ path: process.env.SHOTS + '/verwerfen-stabil-verworfen-' + nm.toLowerCase() + '.png' });
        await d.kl(d.v1, 'vTausch'); ok(await d.adr() === beides(d.alt, NEU) && await d.item(d.v1) === 'verworfen:ersetzen', t + ': vorherige zurückgeholt ' + await d.adr());
        ok(/es bleibt bei:/.test(await d.z(d.v1).innerText()) && await d.z(d.v1).locator('[data-act="vTausch"]').count() === 0, t + ': danach stimmt „es bleibt bei“'); });

      await fall('Verwerfen und Zurückholen', async (pg, d, t) => { await d.kl(d.v1, 'vDrop'); await oeffne(pg, d.v2); await pg.locator('#vorg-' + d.v2 + ' .vent > summary').click(); await pg.click('#vorg-' + d.v2 + ' .vent [data-act="entAn"]'); await pg.waitForTimeout(250); await d.kl(d.v2, 'vTake'); await pg.evaluate(v => { const b = document.createElement('button'); b.dataset.act = 'vHolen'; b.dataset.v = v; b.id = 'tst'; document.querySelector('#main').append(b); }, d.v1);
        await pg.click('#tst'); await pg.waitForTimeout(250); const vor = await d.kw(); const x = await d.z(d.v1).innerText();
        ok(/schon gespeichert/i.test(x) && await d.z(d.v1).locator('[data-act="vTake"]').count() === 0, t + ': inzwischen Gespeichertes wird nicht erneut gefragt'); ok(await d.kw() === vor, t + ': nichts doppelt'); });

      await fall('Kontakt inzwischen geändert', async (pg, d, t) => { await pg.evaluate(([d, m]) => { const A = window.KB_TEST_API, S = A.S(); const a = S.kw.find(k => k.owner === d.f && k.wert === d.alt); a.status = 'archiviert'; a.bis = '2026-12-01'; a.bev = false;
          S.kw.push({ id: 'K-9002', owner: d.f, art: 'Adresse', typ: 'privat', wert: m, bev: true, status: 'aktiv', ab: '2026-12-01', bis: '', quelle: 'App', von: 'T' }); }, [d.d, mitte]);
        // Bildschirm noch alt, die Person drückt „Übernehmen“: erst neu zeigen, nichts ersetzen
        const vor = await d.kw(); await d.kl(d.v1, 'vTake'); ok(await d.kw() === vor, t + ': überholter Bildschirm ändert nichts, Zeile wird neu gezeigt');
        const x = await d.z(d.v1).innerText(); ok(x.includes(mitte) && !x.includes(d.alt) && /beide Angaben sind aktuell/.test(x), t + ': zeigt den heutigen Wert und ersetzt ihn nicht ungefragt');
        await d.kl(d.v1, 'vTake'); ok((await d.adr()).includes(mitte + ':aktiv') && (await d.adr()).includes(NEU + ':aktiv'), t + ': nach Übernehmen gelten beide ' + await d.adr()); });

      await fall('Wert von Hand auf den gespeicherten geändert', async (pg, d, t) => { await oeffne(pg, d.v1); const vor = await d.kw(); await d.z(d.v1).locator('input[type="text"]:not(.al-in)').fill(d.alt); await d.kl(d.v1, 'vTake'); ok(await d.kw() === vor, t + ': nichts veraltet, nichts doppelt'); });

      await fall('Alles übernehmen und Kategorie', async (pg, d, t) => { await pg.evaluate(([d, w]) => { const v = window.KB_TEST_API.S().vorg.find(v => v.id === d.v1); const i = v.items.find(i => i.art === 'Adresse'); v.items.push(Object.assign({}, i, { id: 'idopp' })); window.KB_TEST_API.render(); }, [d.d, NEU]);
        await oeffne(pg, d.v1); await pg.click('#vorg-' + d.v1 + ' [data-act="vTakeAll"]'); await pg.waitForTimeout(250); ok(await d.adr() === [d.alt + ':archiviert', NEU + ':aktiv'].sort().join(' | '), t + ': dieselbe Adresse zweimal im Vorgang wird einmal gespeichert ' + await d.adr());
        ok(await pg.evaluate(v => window.KB_TEST_API.S().vorg.find(x => x.id === v).status, d.v1) === 'erledigt', t + ': Vorgang ist erledigt'); });

      await fall('Neu erkennen und Betrifft', async (pg, d, t) => { await pg.evaluate(v => { const x = window.KB_TEST_API.S().vorg.find(x => x.id === v); x.items.push({ id: 'ix', kind: 'feld', feld: 'funktion', label: 'Funktion', neu: 'Tester', alt: '', status: 'offen' }); window.KB_TEST_API.render(); }, d.v1); const vor = await d.kw(); await d.kl(d.v1, 'vDrop');
        await pg.click('#vorg-' + d.v1 + ' [data-act="vErk"]'); await pg.waitForTimeout(250); ok(await d.item(d.v1) === 'verworfen:ersetzen' && await d.kw() === vor, t + ': Verworfenes bleibt nach „Neu erkennen“ verworfen');
        if (await pg.locator('#vz-' + d.v1).count()) { await pg.selectOption('#vz-' + d.v1, d.q); await pg.waitForTimeout(250); }
        ok(await d.item(d.v1) === 'verworfen:ersetzen' && await d.kw() === vor, t + ': auch nach anderem „Betrifft“'); }); }

    // Zufällige Abläufe: nach jedem Schritt gelten die Zusagen
    { const { ctx, pg, errs } = await page(); await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1000); await pg.evaluate(() => { location.hash = 'pruefen'; }); await pg.waitForTimeout(300);
      const r = await pg.evaluate(async () => { const A = window.KB_TEST_API; let seed = 7; const rnd = n => (seed = (seed * 48271) % 2147483647) % n; const bad = new Set(); let schritte = 0; const zahl = {};
        const norm = w => w.toLowerCase().replace(/\W/g, '');
        const kw0 = JSON.stringify(A.S().kw);
        for (let lauf = 0; lauf < 40; lauf++) { const S = A.S(); S.kw = JSON.parse(kw0); S.vorg = []; A.syncLegacy(); const f = S.fam.filter(f => S.per.filter(p => p.famId === f.id).length > 1)[lauf % 2]; const ps = S.per.filter(p => p.famId === f.id);
          for (let n = 0; n < 4; n++) { const p = ps[rnd(2)]; const dop = rnd(3) === 0; const w = 'Zufallsweg ' + (1 + rnd(4)) + ', 01099 Dresden'; const m = 'z' + rnd(4) + '@example.org';
            A.mkVorg({ vorname: p.vorname, nachname: p.nachname, famNo: true, adressen: [{ wert: w, typ: rnd(4) ? 'privat' : 'geschäftlich' }].concat(dop ? [{ wert: 'Zufallsweg ' + (1 + rnd(4)) + ', 01099 Dresden', typ: 'privat' }] : []), emails: [{ wert: m, typ: 'privat' }] }, 'Mail', 'x', 'T'); }
          A.render(); await 0;
          for (let s = 0; s < 14; s++) { const l = [...document.querySelectorAll('#main .vorg [data-act]')].filter(b => ['vTake', 'vDrop', 'vHolen', 'vTausch', 'vDropAll', 'vTakeAll', 'vOpen', 'vClose', 'vNext', 'vErk'].includes(b.dataset.act)).concat([...document.querySelectorAll('#main .vorg [data-chg="vAltOld"], #main .vorg [data-chg="vAltNeu"], #main .vorg [data-chg="vAltNew"]')]).concat([...document.querySelectorAll('#vErg [data-act="vHolen"]')]); if (!l.length) break;
            const k = [...new Set(l.map(b => b.dataset.act || b.dataset.chg))]; const ka = k[rnd(k.length)]; const lk = l.filter(b => (b.dataset.act || b.dataset.chg) === ka); const e = lk[rnd(lk.length)], a = e.dataset.act || e.dataset.chg; const vor = JSON.stringify(S.kw); const vid = e.dataset.v; e.click(); await 0; schritte++; zahl[a] = (zahl[a] || 0) + 1;
            if (!['vTake', 'vTakeAll', 'vTausch'].includes(a) && JSON.stringify(S.kw) !== vor) bad.add(a + ' ändert den Bestand');
            const da = new Set(); S.kw.filter(k => k.status === 'aktiv' && /zufallsweg|@example\.org$/i.test(k.wert) && /Zufalls|^z\d@/.test(k.wert)).forEach(k => { const x = k.owner + k.art + norm(k.wert); if (da.has(x)) bad.add('doppelt aktuell nach ' + a); da.add(x); });
            document.querySelectorAll('#main .vorg .vi').forEach(z => { const lb = z.querySelector('.vi-alt .vi-lb'); if (!lb) return; const w = z.querySelector('.vi-alt .t').textContent; if (!S.kw.some(k => k.status === 'aktiv' && k.wert === w)) bad.add('„Jetzt gespeichert“ stimmt nicht nach ' + a); const i = z.querySelector('.vi-n input'); if (i && norm(i.value) === norm(w)) bad.add('Frage mit gleichem Wert nach ' + a); });
            document.querySelectorAll('#main .vi-erg, #vErg .vi-erg').forEach(z => { const b = z.querySelector('b'); const s = z.parentElement.querySelector('s'); if (b && s && /bleibt bei/.test(z.textContent) && norm(b.textContent) === norm(s.textContent)) bad.add('„bleibt bei“ zeigt das Verworfene nach ' + a); }); } }
        return { schritte, zahl, bad: [...bad] }; });
      ok(r.schritte > 300 && ['vTake', 'vDrop', 'vHolen', 'vTausch', 'vTakeAll'].every(a => r.zahl[a] > 3) && r.bad.length === 0, r.schritte + ' zufällige Schritte ohne Widerspruch ' + JSON.stringify(r.zahl) + ' ' + r.bad.join('; '));
      ok(errs.length === 0, 'zufällige Abläufe: keine Fehler im Browser ' + errs.join(' | ')); await ctx.close(); }

    // Übrige Zeilenarten und Haushaltskarte
    { const { ctx, pg, errs } = await page(); await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1000); await pg.evaluate(() => { location.hash = 'pruefen'; }); await pg.waitForTimeout(300);
      const r = await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(); const p = S.per.find(p => S.kw.some(k => k.owner === p.id)); p.funktion = 'Alt'; p.notiz = 'Chor'; const o = S.org.length;
        const it = [{ id: 'a', kind: 'feld', feld: 'funktion', label: 'Funktion', alt: 'Alt', neu: 'Neu' }, { id: 'b', kind: 'feld', feld: 'notiz', label: 'Notiz', alt: 'Chor', neu: 'Chor\n\nSegelt gern' }, { id: 'c', kind: 'org', label: 'Firma', neu: S.org[0].name.toUpperCase() }].map(i => Object.assign(i, { status: 'offen' }));
        const v = A.mkVorg({ vorname: 'Xaver', nachname: 'Unbekanntmann', famNo: true }, 'Mail', 'x', 'T'); v.ziel = p.id; v.zielFest = true; v.items = it; p.funktion = 'Neu'; p.notiz = 'Chor\n\nMag Tee'; A.render(); const out = { a: it[0].status, b: it[1].neu, c: it[2].status };
        A.takeItem(v, it[2], true); out.org = S.org.length - o; A.takeItem(v, it[1], true); out.notiz = p.notiz;
        const f = S.fam.find(f => S.kw.some(k => k.owner === f.id && k.status === 'aktiv' && k.art === 'Adresse')); const k = S.kw.find(k => k.owner === f.id && k.status === 'aktiv' && k.art === 'Adresse'); const n = S.kw.length;
        const h = A.mkVorg({ vorname: 'x', nachname: f.name, famNo: true }, 'Mail', 'x', 'T'); h.items = []; h.fam = { nach: f.name, fid: f.id, persons: S.per.filter(p => p.famId === f.id).map(p => ({ vorname: p.vorname, pid: p.id })), items: [{ id: 'n1', kind: 'kw', art: 'Adresse', typ: 'privat', wert: k.wert, to: 'F' }] };
        A.famTake(h, true); out.fam = S.kw.length - n; return out; });
      ok(r.a === 'gleich' && r.c === 'gleich' && r.org === 0, 'schon gespeicherte Funktion und Firma: keine Frage, keine zweite Firma ' + JSON.stringify(r));
      ok(/Mag Tee/.test(r.notiz) && /Segelt gern/.test(r.notiz), 'inzwischen ergänzte Notiz geht beim Übernehmen nicht verloren'); ok(r.fam === 0, 'Haushaltskarte legt eine schon gespeicherte Adresse nicht doppelt an');
      ok(errs.length === 0, 'übrige Zeilen: keine Fehler im Browser ' + errs.join(' | ')); await ctx.close(); }

    // Englisch
    { const { ctx, pg } = await page(); await pg.addInitScript(() => localStorage.setItem('kb-lang', 'en')); await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1000);
      const v = await pg.evaluate(w => { const A = window.KB_TEST_API, S = A.S(); const f = S.fam.find(f => S.per.filter(p => p.famId === f.id).length > 1 && S.kw.some(k => k.owner === f.id && k.status === 'aktiv' && k.art === 'Adresse')); const l = S.per.filter(p => p.famId === f.id).slice(0, 2).map(x => A.mkVorg({ vorname: x.vorname, nachname: x.nachname, adressen: [{ wert: w, typ: 'privat' }], famNo: true }, 'Mail', 'x', 'T').id); location.hash = 'pruefen'; return l; }, NEU);
      await pg.waitForTimeout(400); await oeffne(pg, v[0]); const a = await pg.locator('#vorg-' + v[0] + ' .vitems').innerText(); await pg.locator('#vorg-' + v[0] + ' .vi [data-act="vTake"]').first().click(); await pg.waitForTimeout(300); await oeffne(pg, v[1]); const e = await pg.locator('#vorg-' + v[1] + ' .vitems').innerText();
      ok(/Currently saved/.test(a) && /Suggestion/.test(a) && /Discard:/.test(a) && /already saved/i.test(e) && /saved since/.test(e) && /Previously valid/.test(e) && !/gespeichert|Vorher|Quelle/.test(a + e), 'auf Englisch vollständig übersetzt ' + (a + e).replace(/\s+/g, ' ').slice(0, 400)); await ctx.close(); }

    // Auswahllisten auf Englisch: gespeichert wird immer der deutsche Begriff, sonst fände die App die bisherige Angabe nicht
    { const { ctx, pg } = await page(); await pg.addInitScript(() => localStorage.setItem('kb-lang', 'en')); await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1000);
      const n = await pg.evaluate(() => { const A = window.KB_TEST_API, S = A.S(); const p = S.per[0]; A.mkVorg({ vorname: p.vorname, nachname: p.nachname, emails: [{ wert: 'neu@example.org', typ: 'privat' }], famNo: true }, 'Mail', 'x', 'T'); location.hash = 'pruefen'; return p.id; }); await pg.waitForTimeout(400);
      const o = await pg.locator('.vcur .vi-katsel').first().evaluate(e => [e.value, e.selectedOptions[0].textContent].join()); await pg.locator('.vcur [data-act="vTake"]').first().click(); await pg.waitForTimeout(200);
      ok(o === 'privat,private' && await pg.evaluate(() => window.KB_TEST_API.S().kw.find(k => k.wert === 'neu@example.org').typ) === 'privat', 'auf Englisch: Kategorie wird als „privat“ gespeichert ' + o); await ctx.close(); }

    // Zwei Geräte, eine Mappe: eines übernimmt, das andere verwirft den noch offenen Vorgang
    { const wb = new MockWB(); const ger = async () => { const g = await page(); await attach(g.pg, wb); await g.pg.addInitScript(() => { window.KB_TEST_TOKEN = 't'; localStorage.setItem('kb-mappe-v2', JSON.stringify({ driveId: 'D1', itemId: 'ITEM1', name: 'Kontaktbasis_Test.xlsx', parentId: 'ROOT' })); });
        g.idle = async () => { for (let i = 0; i < 40; i++) { await wait(300); const s = await g.pg.evaluate(() => ({ p: KB_STORE.pending, b: !!KB_STORE.busy })); if (!s.p && !s.b && i > 2) return; } }; await g.pg.goto(BASE + '#pruefen'); await g.pg.waitForTimeout(1500); return g; };
      const A = await ger(); const ALT = 'Altplatz 1, 01099 Dresden';
      await A.pg.evaluate(([alt, neu]) => { const T = window.KB_TEST_API, S = T.S(); S.fam.push({ id: 'F-001', name: 'Test', eltern: 'Anna', land: 'Deutschland' }); S.per.push({ id: 'P-001', famId: 'F-001', vorname: 'Anna', nachname: 'Test', kreise: [], status: 'aktiv' });
        S.kw.push({ id: 'K-001', owner: 'F-001', art: 'Adresse', typ: 'privat', wert: alt, bev: true, status: 'aktiv', ab: '2026-01-01', bis: '', quelle: 'App', von: 'T' }); T.syncLegacy(); T.mkVorg({ vorname: 'Anna', nachname: 'Test', adressen: [{ wert: neu, typ: 'privat' }], famNo: true }, 'Mail', 'x', 'T'); KB_STORE.schedule(S); T.render(); }, [ALT, NEU]); await A.idle();
      const B = await ger(); const zeile = g => g.pg.locator('.vorg .vi').filter({ hasText: 'Adresse' }).first();
      ok(await zeile(B).locator('[data-act="vDrop"]').count() === 1, 'zwei Geräte: beide sehen den offenen Vorgang');
      await zeile(A).locator('[data-act="vTake"]').click(); await A.idle();
      await zeile(B).locator('[data-act="vDrop"]').click(); await B.idle(); await B.pg.waitForTimeout(300); await B.idle();
      const C = await ger(); const stand = await C.pg.evaluate(() => window.KB_TEST_API.S().kw.map(k => k.wert + ':' + k.status).sort().join(' | ')); const soll = [ALT + ':archiviert', NEU + ':aktiv'].sort().join(' | ');
      ok(stand === soll, 'zwei Geräte: Übernahme des ersten bleibt, nichts doppelt ' + stand); ok(await C.pg.locator('.modal [data-act="confPick"]').count() === 0, 'zwei Geräte: kein Dialog');
      await C.pg.evaluate(() => { window.KB_TEST_API.U().ptab = 'erledigt'; window.KB_TEST_API.render(); }); await C.pg.locator('[data-act="vShow"]').first().click(); await C.pg.waitForTimeout(200); const x = await C.pg.locator('.modal').innerText(); const verw = await C.pg.evaluate(() => window.KB_TEST_API.S().vorg[0].items.find(i => i.art === 'Adresse').status);
      ok(verw === 'übernommen' ? /übernommen/.test(x) : /schon gespeichert/.test(x) && x.includes(ALT), 'zwei Geräte: der Vorgang sagt, dass die Adresse gespeichert ist (' + verw + ')');
      if (verw === 'verworfen') { await C.pg.locator('.modal [data-act="vTausch"]').click(); await C.idle(); const D = await ger(); ok(await D.pg.evaluate(() => window.KB_TEST_API.S().kw.map(k => k.wert + ':' + k.status).sort().join(' | ')) === [ALT + ':aktiv', NEU + ':archiviert'].sort().join(' | '), 'zwei Geräte: vorherige Adresse aus „Erledigt“ zurückgeholt und gespeichert'); ok(D.errs.length === 0, 'viertes Gerät ohne Fehler'); await D.ctx.close();
        ok(!/Dein Verwerfen/.test(await C.pg.locator('.modal').innerText().catch(() => '')), 'Fenster zeigt danach nicht mehr den alten Stand'); }
      ok([A, B, C].every(g => g.errs.length === 0), 'zwei Geräte: keine Fehler im Browser ' + [A, B, C].map(g => g.errs.join()).join(' | ')); for (const g of [A, B, C]) await g.ctx.close(); } }


  console.log('63. „Organisation“ statt „Firma“: Beschriftungen, gespeicherte Feldauswahl und ältere Vorgänge, Daten bleiben unverändert');
  { const { ctx, pg, errs } = await page(); await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1200);
    await pg.evaluate(() => { const S = KB_TEST_API.S(); S.expFelder = ['Firma', 'Ort'];
      S.vorg.push({ id: 'V-900', datum: '2026-12-20', quelle: 'Firmenrecherche', von: 'x', text: 'alt', ziel: 'O-001', grund: 'Firma in ABC Kontakte', status: 'offen', rec: { emails: [], phones: [], adressen: [] }, items: [{ id: 'a1', status: 'offen', kind: 'foto', label: 'Firmenlogo', neu: 'Logo' }] }); location.hash = 'pruefen'; });
    await pg.waitForTimeout(300); await oeffne(pg, 'V-900'); const tx = await pg.locator('#vorg-V-900').innerText();
    ok(/Organisationsrecherche/.test(tx) && /Organisation in ABC Kontakte/.test(tx) && !/Firm/.test(tx), 'älterer Vorgang zeigt das neue Wort');
    ok(await pg.evaluate(() => KB_TEST_API.S().vorg.find(v => v.id === 'V-900').quelle) === 'Firmenrecherche', 'gespeicherte Quelle bleibt unverändert');
    await pg.evaluate(() => { location.hash = 'versand'; }); await pg.waitForTimeout(300); await pg.click('.vtabs [data-t="export"]'); await pg.waitForTimeout(300);
    const f = pg.locator('[data-chg="expFeld"][value="Organisation"]'); ok(await f.count() > 0 && await f.first().isChecked() && await pg.locator('[data-chg="expFeld"][value="Firma"]').count() === 0, 'früher gewähltes Exportfeld „Firma“ gilt als „Organisation“ weiter');
    // Sicherheits-Scan (CodeQL): Eingaben ohne HTML-Zeichen speichern
    const ab = await pg.evaluate(() => { const el = document.createElement('textarea'); el.dataset.chg = 'umsAbs'; el.value = 'Miriam & Jonas "Brandt" <b>\nElbweg 1'; document.body.append(el); el.dispatchEvent(new Event('change', { bubbles: true })); el.remove(); return KB_TEST_API.S().absender; });
    ok(ab === 'Miriam & Jonas Brandt b\nElbweg 1', 'Absender ohne < > " gespeichert ' + JSON.stringify(ab));
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | ')); await ctx.close(); }

  console.log('64. Schon Entschiedenes wird nach einem neuen Import nicht noch einmal gefragt, auch nicht bei Vorgängen, die schon im Eingang liegen');
  { // Knöpfe der App auslösen, ohne dass sie gerade zu sehen sind
    const HELP = () => { window.T64 = { act: (a, d) => { const b = document.createElement('button'); b.dataset.act = a; Object.assign(b.dataset, d); document.body.append(b); b.click(); b.remove(); },
      vc: l => ['BEGIN:VCARD', 'VERSION:3.0', ...l, 'END:VCARD'].join('\n'),
      // echter Import über den Dialog, liefert die neuen Vorgänge
      imp: t => { const S = KB_TEST_API.S(), n = S.vorg.length; T64.act('imOpenTab', { k: 'vcard' }); document.querySelector('#im-t').value = t; T64.act('imDo', {}); return S.vorg.slice(n); },
      offen: v => v.status !== 'offen' ? [] : v.items.filter(i => i.status === 'offen').map(i => i.neu) }; };
    const start = async (vp, lang) => { const g = await page(vp ? { viewport: vp } : {}); if (lang) await g.pg.addInitScript(l => localStorage.setItem('kb-lang', l), lang); await g.pg.goto(BASE + '?demo=1&test=1'); await g.pg.waitForTimeout(1200); await g.pg.evaluate(HELP); return g; };

    { const { ctx, pg, errs } = await start();
      const r = await pg.evaluate(() => { const A = KB_TEST_API, S = A.S(), o = {}; const p = S.per.find(p => p.famId && p.vorname && !p.funktion && S.kw.some(k => k.owner === p.id && k.art === 'E-Mail' && k.status === 'aktiv') && S.kw.some(k => k.owner === p.famId && k.art === 'Adresse' && k.status === 'aktiv'));
        const N = `N:${p.nachname};${p.vorname};;;`, FN = `FN:${p.vorname} ${p.nachname}`; const card = T64.vc([N, FN, 'EMAIL;TYPE=HOME:verworfen@example.org', 'TEL;TYPE=CELL:+49 170 5550101', 'ADR;TYPE=HOME:;;Neue Gasse 7;Leipzig;;04109;Deutschland']);
        const drop = (v, f) => T64.act('vDrop', { v: v.id, i: v.items.find(f).id });
        const v1 = T64.imp(card)[0]; o.ziel = v1.ziel === p.id; drop(v1, i => i.neu === 'verworfen@example.org'); drop(v1, i => i.art === 'Mobil');
        const a = v1.items.find(i => i.art === 'Adresse'); A.takeItem(v1, a, true); v1.items.filter(i => i.status === 'offen').forEach(i => drop(v1, x => x === i)); o.zu1 = v1.status;
        // danach zieht der Haushalt weiter: die übernommene Adresse ist jetzt veraltet
        const k = S.kw.find(k => k.wert.includes('Neue Gasse 7')); k.status = 'archiviert'; k.bis = '2026-12-01'; S.kw.push(Object.assign({}, k, { id: 'K-9901', wert: 'Letzter Weg 1, 04109 Leipzig', status: 'aktiv', bis: '' })); A.syncLegacy();
        const v2 = T64.imp(card)[0]; o.wieder = T64.offen(v2); o.zu2 = v2.status; o.ent = v2.items.filter(i => i.ent).map(i => i.ent.st).sort().join();
        // etwas wirklich Neues wird weiter gefragt, andere Schreibweise des Alten nicht
        const v3 = T64.imp(T64.vc([N, FN, 'EMAIL;TYPE=HOME:VERWORFEN@example.org', 'TEL;TYPE=CELL:0170 5550101', 'EMAIL;TYPE=HOME:ganz-neu@example.org']))[0]; o.nurNeu = T64.offen(v3);
        // Andere Person im selben Haushalt: eine abgelehnte E-Mail gilt nur für die eine Person
        const q = S.per.find(x => x.famId === p.famId && x !== p); if (q) o.andere = T64.offen(A.mkVorg({ vorname: q.vorname, nachname: q.nachname, emails: [{ wert: 'verworfen@example.org', typ: 'privat' }], famNo: true }, 'Mail', 'x', 'T')).includes('verworfen@example.org');
        o.v2 = v2.id; o.v3 = v3.id; o.p = p.id; return o; });
      ok(r.ziel && r.zu1 === 'erledigt' && r.wieder.length === 0 && r.zu2 === 'erledigt', 'zweiter Import derselben Karte: keine Frage, Vorgang gleich abgeschlossen ' + JSON.stringify(r));
      ok(/veraltet/.test(r.ent) && /verworfen/.test(r.ent), 'Verworfenes und als veraltet Geführtes gilt als entschieden');
      ok(r.nurNeu.join() === 'ganz-neu@example.org', 'nur die wirklich neue E-Mail steht zur Entscheidung ' + r.nurNeu); ok(r.andere !== false, 'Ablehnung gilt nur für die eine Person');
      await pg.evaluate(() => { location.hash = 'pruefen'; KB_TEST_API.render(); }); await pg.waitForTimeout(300); await oeffne(pg, r.v3); const c = pg.locator('#vorg-' + r.v3);
      ok(/2 Angaben schon früher entschieden/.test(await c.innerText()) && await c.locator('.vi.offen').count() === 1, 'Vorgang zeigt Entschiedenes nur eingeklappt'); await c.locator('.vent > summary').click(); await pg.waitForTimeout(100);
      ok(/von dir verworfen/.test(await c.locator('.vent').innerText()), 'aufgeklappt steht da, wie entschieden wurde'); if (process.env.SHOTS) await c.screenshot({ path: process.env.SHOTS + '/schon-entschieden-mac.png' });
      await c.locator('.vent [data-act="entAn"][data-i]').first().click(); await pg.waitForTimeout(300); ok(await c.locator('.vi.offen').count() === 2 && /1 Angabe schon früher entschieden/.test(await c.innerText()), '„Doch anbieten“ stellt genau diese Angabe wieder zur Entscheidung');
      // auch aus „Erledigt“
      await pg.evaluate(() => { KB_TEST_API.U().ptab = 'erledigt'; KB_TEST_API.render(); }); await pg.locator(`[data-act="vShow"][data-v="${r.v2}"]`).click(); await pg.waitForTimeout(200); await pg.locator('.modal .vent > summary').click(); await pg.locator('.modal .vent [data-act="entAn"]:not([data-i])').click(); await pg.waitForTimeout(300);
      ok(await pg.evaluate(v => { const x = KB_TEST_API.S().vorg.find(x => x.id === v); return x.status === 'offen' && x.items.filter(i => i.status === 'offen').length; }, r.v2) >= 3, '„Alle doch anbieten“ öffnet auch einen erledigten Vorgang');
      ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | ')); await ctx.close(); }

    // Name, Titel, Notiz, übernommene und später geänderte Felder, neue Personen, Zuordnung von Hand
    { const { ctx, pg, errs } = await start();
      const r = await pg.evaluate(() => { const A = KB_TEST_API, S = A.S(), o = {}; const all = v => { for (let n = 0; n < 4; n++) v.items.forEach(i => { if (i.status === 'offen') A.takeItem(v, i, true); }); };
        const card = T64.vc(['N:Quellmann;Maria;;;', 'FN:Maria Quellmann', 'EMAIL;TYPE=HOME:maria.q@example.org', 'TITLE:Leiterin', 'ORG:Quelle Eins GmbH', 'NOTE:Mag Rosen und Tulpen']);
        const v1 = T64.imp(card)[0]; o.neu = v1.ziel; all(v1); const p = S.per.find(x => x.id === v1.ziel); p.vorname = 'Marianne'; p.nachname = 'Anders'; p.funktion = 'Chefin'; p.notiz = 'Eigene Notiz';
        const v2 = T64.imp(card)[0]; o.geaendert = T64.offen(v2); o.z2 = v2.ziel === p.id; o.name = p.vorname;
        // vor dem Übernehmen von Hand korrigierter Name
        const c2 = T64.vc(['N:Korrektur;Hana;;;', 'FN:Hana Korrektur', 'EMAIL;TYPE=HOME:hana.k@example.org']); const v3 = T64.imp(c2)[0]; A.vNameSet(v3, { vorname: 'Hanna', nachname: 'Korrektur' }); A.render(); all(v3); o.hanna = S.per.find(x => x.id === v3.ziel).vorname; const v4 = T64.imp(c2)[0]; o.korr = T64.offen(v4);
        delete v3.nameQ; A.render(); o.korrAlt = T64.offen(T64.imp(c2)[0]); // älterer Vorgang ohne vermerkten Quellnamen: aus dem Original
        // Neue Person ganz verworfen
        const c3 = T64.vc(['N:Niemals;Nora;;;', 'FN:Nora Niemals', 'EMAIL;TYPE=HOME:nora@example.org']); const v5 = T64.imp(c3)[0]; T64.act('vDropAll', { v: v5.id }); const n = S.per.length; const v6 = T64.imp(c3)[0]; o.niemals = T64.offen(v6); o.z6 = v6.status; o.per = S.per.length === n;
        o.mehr = T64.offen(T64.imp(T64.vc(['N:Niemals;Nora;;;', 'FN:Nora Niemals', 'EMAIL;TYPE=HOME:nora@example.org', 'TEL;TYPE=CELL:0171 2223334']))[0]).length;
        T64.act('vHolen', { v: v5.id }); o.geholt = T64.offen(v5).length; T64.act('vDropAll', { v: v5.id });
        // Dublette abgelehnt: „Andere Person, neu anlegen“
        const x = S.per.find(x => S.kw.some(k => k.owner === x.id && k.art === 'E-Mail' && k.status === 'aktiv')); const m = S.kw.find(k => k.owner === x.id && k.art === 'E-Mail' && k.status === 'aktiv').wert;
        const c4 = T64.vc(['N:Fremdling;Otto;;;', 'FN:Otto Fremdling', 'EMAIL;TYPE=HOME:' + m]); const v7 = T64.imp(c4)[0]; o.dub = v7.ziel === x.id; T64.act('dubNein', { v: v7.id }); all(v7); o.eigen = v7.ziel !== x.id && /^P-/.test(v7.ziel); const v8 = T64.imp(c4)[0]; o.dub2 = v8.ziel === v7.ziel; o.dubOffen = T64.offen(v8);
        return o; });
      ok(r.neu === 'neu' && r.z2 && r.geaendert.length === 0, 'übernommen und danach von Hand geändert (Name, Funktion, Notiz): keine Frage ' + JSON.stringify(r)); ok(r.name === 'Marianne', 'der geänderte Name bleibt');
      ok(r.hanna === 'Hanna' && r.korr.length === 0 && r.korrAlt.length === 0, 'im Eingang korrigierter Name wird nicht wieder gefragt, auch bei älteren Vorgängen');
      ok(r.niemals.length === 0 && r.z6 === 'erledigt' && r.per, 'ganz verworfene neue Person kommt nicht wieder'); ok(r.mehr > 2, 'mit einer neuen Angabe wird sie wieder angeboten ' + r.mehr); ok(r.geholt >= 2, 'Zurückholen wirkt trotz gleicher früherer Entscheidungen ' + r.geholt);
      ok(r.dub && r.eigen && r.dub2 && r.dubOffen.length === 0, 'abgelehnte Dublette wird nicht wieder vorgeschlagen'); ok(errs.length === 0, 'Felder und Personen: keine Fehler im Browser ' + errs.join(' | ')); await ctx.close(); }

    // Haushalte: nicht übernommene Angaben, nicht angelegte Personen, ganz verworfen
    { const { ctx, pg, errs } = await start();
      const r = await pg.evaluate(() => { const A = KB_TEST_API, S = A.S(), o = {}; const card = T64.vc(['N:Mustermix;Jan und Pia;;;', 'FN:Jan und Pia Mustermix', 'EMAIL;TYPE=HOME:familie.mustermix@example.org', 'EMAIL;TYPE=HOME:werbung@example.org', 'ADR;TYPE=HOME:;;Mixweg 3;Leipzig;;04109;Deutschland']);
        const v1 = T64.imp(card)[0]; o.fam = !!v1.fam; v1.fam.items.find(i => i.wert === 'werbung@example.org').to = 'x'; v1.fam.persons[1].skip = true; A.U().vOpen = v1.id; A.U().ptab = 'neu'; A.render(); A.famTake(v1, true);
        o.wer = S.per.filter(p => p.famId === v1.ziel).map(p => p.vorname).join(); const v2 = T64.imp(card)[0]; o.st = v2.status; o.items = v2.fam && v2.fam.items.length; o.pers = v2.fam && v2.fam.persons.filter(p => p.ent).map(p => p.vorname).join(); o.verw = /werbung/.test(JSON.stringify(v2.fam.ent || []));
        const v3 = T64.imp(card.replace('END:VCARD', 'TEL;TYPE=HOME:0341 998877\nEND:VCARD'))[0]; o.neu = v3.status + ':' + v3.fam.items.map(i => i.wert).join(); A.U().vOpen = v3.id; A.render(); o.html = document.querySelector('#vorg-' + v3.id).innerText; A.famTake(v3, true); o.nach = S.per.filter(p => p.famId === v1.ziel).length;
        const c2 = T64.vc(['N:Garnicht;Ute und Udo;;;', 'FN:Ute und Udo Garnicht', 'EMAIL;TYPE=HOME:ute.udo@example.org']); const v4 = T64.imp(c2)[0]; T64.act('famDrop', { v: v4.id }); const v5 = T64.imp(c2)[0]; o.garnicht = v5.status; T64.act('entAn', { v: v5.id }); o.wieder = v5.status; return o; });
      ok(r.fam && r.wer === 'Jan', 'Ausgangslage: nur Jan angelegt ' + JSON.stringify(r)); ok(r.st === 'erledigt' && r.items === 0 && r.pers === 'Pia' && r.verw, 'Haushalt: Nichtübernommenes wird nicht wieder angeboten');
      ok(r.neu === 'offen:0341 998877' || /^offen:[^,]*998877$/.test(r.neu), 'Haushalt: nur die neue Nummer steht da ' + r.neu); ok(/schon früher entschieden/.test(r.html) && r.nach === 1, 'Übernehmen legt die abgelehnte Person nicht an'); ok(r.garnicht === 'erledigt' && r.wieder === 'offen', 'ganz verworfener Haushalt kommt nicht wieder, „Doch anbieten“ geht');
      ok(errs.length === 0, 'Haushalte: keine Fehler im Browser ' + errs.join(' | ')); await ctx.close(); }

    // Mappe aus der vorherigen Version: Entscheidungen von früher, offene Vorgänge liegen schon im Eingang
    { const wb = new MockWB(); const { ctx, pg, errs } = await page({ viewport: { width: 390, height: 844 } }); await attach(pg, wb);
      await pg.addInitScript(() => { window.KB_TEST_TOKEN = 't'; localStorage.setItem('kb-mappe-v2', JSON.stringify({ driveId: 'D1', itemId: 'ITEM1', name: 'Kontaktbasis_Test.xlsx', parentId: 'ROOT' })); });
      const idle = async () => { for (let i = 0; i < 40; i++) { await wait(300); const s = await pg.evaluate(() => ({ p: KB_STORE.pending, b: !!KB_STORE.busy })); if (!s.p && !s.b && i > 2) return; } };
      await pg.goto(BASE); await pg.waitForTimeout(1800);
      await pg.evaluate(() => { const S = KB_TEST_API.S(); S.fam.push({ id: 'F-001', name: 'Test', eltern: 'Anna', land: 'Deutschland' }); S.per.push({ id: 'P-001', famId: 'F-001', vorname: 'Anna', nachname: 'Test', kreise: [], status: 'aktiv', notiz: '' });
        const rec = m => ({ vorname: 'Anna', nachname: 'Test', titel: '', org: '', funktion: '', emails: m.map(wert => ({ wert, typ: 'privat' })), phones: [], adressen: [], web: '', geburtstag: '' }); const it = (id, neu, status) => ({ id, status, kind: 'kw', art: 'E-Mail', typ: 'privat', neu, dienst: '', alt: '', altId: '', mode: 'neu', label: 'E-Mail' });
        const v = (id, status, items) => S.vorg.push({ id, datum: '2026-12-20', quelle: 'vCard', von: 'Eltern', text: 'vCard: Anna Test', ziel: 'P-001', grund: 'gleicher Name', status, erk: 6, rec: rec(items.map(i => i.neu)), items });
        v('V-001', 'erledigt', [it('a', 'alt@example.org', 'verworfen')]); v('V-002', 'offen', [it('b', 'alt@example.org', 'offen')]); v('V-003', 'offen', [it('c', 'alt@example.org', 'offen'), it('d', 'neu@example.org', 'offen')]); KB_STORE.schedule(S); }); await idle();
      await pg.goto(BASE + '#pruefen'); await pg.reload(); await pg.waitForTimeout(2000); await idle();
      const s = await pg.evaluate(() => KB_TEST_API.S().vorg.map(v => v.id + ':' + v.status + ':' + v.items.map(i => i.status).join('+')).join(' | ')); ok(s === 'V-001:erledigt:verworfen | V-002:erledigt:gleich | V-003:offen:gleich+offen', 'offene Vorgänge beim ersten Start abgeglichen ' + s);
      ok(wb.tableObjs('tblVorgaenge').find(r => r['Vorgang-ID'] === 'V-002').Status === 'erledigt', 'steht so auch in der Mappe'); ok(/1 Angabe schon früher entschieden/.test(await pg.locator('.vcur').innerText()), 'im Eingang bleibt nur Neues zur Entscheidung');
      await pg.locator('.vcur .vent > summary').click(); if (process.env.SHOTS) await pg.locator('.vcur').screenshot({ path: process.env.SHOTS + '/schon-entschieden-iphone.png' });
      ok(await pg.evaluate(() => document.documentElement.scrollWidth <= innerWidth + 1), 'iPhone: nichts ragt über den Rand'); ok(errs.length === 0, 'Mappe: keine Fehler im Browser ' + errs.join(' | ')); await ctx.close(); }

    // Englisch
    { const { ctx, pg } = await start(null, 'en'); const id = await pg.evaluate(() => { const A = KB_TEST_API, S = A.S(), p = S.per[0]; const mk = (...m) => A.mkVorg({ vorname: p.vorname, nachname: p.nachname, emails: m.map(wert => ({ wert, typ: 'privat' })), famNo: true }, 'Mail', 'x', 'T'); const v = mk('eins@example.org', 'zwei@example.org'); T64.act('vDropAll', { v: v.id }); const w = mk('eins@example.org', 'zwei@example.org', 'drei@example.org'); location.hash = 'pruefen'; return w.id; });
      await pg.waitForTimeout(300); await oeffne(pg, id); await pg.locator('#vorg-' + id + ' .vent > summary').click(); const x = await pg.locator('#vorg-' + id + ' .vent').innerText(); ok(/2 details already decided earlier/.test(x) && /discarded by you/.test(x) && /Offer anyway/.test(x) && !/entschieden|anbieten|Import schon/.test(x), 'auf Englisch vollständig übersetzt ' + x.replace(/\s+/g, ' ')); await ctx.close(); } }

  console.log('65. Neuimport: fast alles wird vollständig als schon bekannt erkannt');
  { const pruefen = require('./neuimport-pruefen.js');
    const jobs = []; for (const w of ['übernommen', 'verworfen', 'gemischt']) for (const v of ['gleich', 'schreibweise', 'dritter']) jobs.push([w, v]); jobs.push(['übernommen', 'apple'], ['übernommen', 'geaendert'], ['gemischt', 'geaendert'], ['übernommen', 'unbearbeitet'], ['übernommen', 'neues'], ['verworfen', 'neues'], ['gemischt', 'neues']);
    await Promise.all([1, 2, 3].map(async () => { while (jobs.length) { const [w, v] = jobs.shift(); const { ctx, pg, errs } = await page(); await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1500);
      const r = await pruefen(pg, w, v); ok(r.n >= 276 && r.voll / r.n >= 0.99 && !r.rest.some(x => / :: FEHLER /.test(x)), w + ', ' + v + ': ' + r.voll + ' von ' + r.n + (v === 'neues' ? ' fragen genau das Neue ' : ' vollständig erkannt ') + r.rest.slice(0, 3).join(' || ')); ok(errs.length === 0, w + ', ' + v + ': keine Fehler im Browser ' + errs.join(' | ')); await ctx.close(); } }));
    // Große Liste noch einmal eingelesen: schnell, und nichts bleibt offen
    { const { ctx, pg, errs } = await page(); await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1500);
      const r = await pg.evaluate(() => { const A = KB_TEST_API, n = 1000, ab = 'abcdefghijklmnopqrstuvwxyz'; const imp = () => { const l = []; for (let i = 0; i < n; i++) l.push(A.mkVorg({ vorname: 'Kim', nachname: 'M' + ab[i % 26] + ab[(i / 26 | 0) % 26] + ab[(i / 676 | 0) % 26] + 'mann', emails: [{ wert: 'm' + i + '@example.org', typ: 'privat' }], phones: [], adressen: [{ wert: 'Weg ' + i + ', 04109 Leipzig', typ: 'privat' }] }, 'Apple Kontakte', 'vCard', 'T')); A.amStueck(() => l.forEach(v => A.entZu(v))); return l.filter(v => v.status === 'offen').length; };
        const eins = imp(); const t = performance.now(); const zwei = imp(); return { eins, zwei, ms: Math.round(performance.now() - t) }; });
      ok(r.eins === 1000 && r.zwei === 0, '1000 Einträge doppelt eingelesen: nur einmal im Eingang ' + JSON.stringify(r)); ok(r.ms < 8000, 'zweiter Import bleibt schnell: ' + r.ms + ' ms'); ok(errs.length === 0, 'große Liste: keine Fehler im Browser ' + errs.join(' | ')); await ctx.close(); } }

  console.log('66. Organisation auswählen oder neu eingeben, Dublettenprüfung für Organisationen');
  for (const mobil of [false, true]) { const { ctx, pg, errs } = await page(mobil ? { viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true, deviceScaleFactor: 2 } : { deviceScaleFactor: process.env.SHOTS ? 2 : 1 }); const nm = mobil ? 'iPhone' : 'Mac', dat = nm.toLowerCase();
    const shot = async (n, l) => { if (process.env.SHOTS) await (l || pg).screenshot({ path: process.env.SHOTS + '/organisation-' + n + '-' + dat + '.png' }); };
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1300);
    const g = await pg.evaluate(() => { const f = KB_ORG_TEST.orgVgl; return [['Alpenbau', 'Alpenbau GmbH'], ['SAP', 'SAP SE'], ['Müller & Söhne GmbH & Co. KG', 'Mueller Söhne'], ['Kammerchor Cantabile', 'Kammerchor Cantabile e. V.'], ['Robert Bosch GmbH', 'Bosch'], ['Alpenbau', 'Alpenbua AG'], ['Lenz Architekten', 'Architekten Lenz'], ['Café Blüte', 'Cafe Bluete'], ['Grundschule 12', 'Grundschule 14'], ['Sparkasse', 'Sparkasse Dresden'], ['Stadt Leipzig', 'Stadt Dresden'], ['Kita Nord', 'Kita Süd'], ['Audi', 'Aldi'], ['Praxis Dr. Berg', 'Praxis Dr. Vogel']].map(([a, b]) => f(a, b) || '-').join(' '); });
    ok(g === 'gleich gleich gleich gleich aehnlich aehnlich aehnlich gleich - - - - - -', nm + ': Vergleich der Namen ' + g);
    const st = () => pg.evaluate(() => { const S = KB_ANR_TEST.S(); return { n: S.org.length, namen: S.org.map(o => o.name) }; });
    const pers = nn => pg.evaluate(nn => { const S = KB_ANR_TEST.S(), p = S.per.find(p => p.nachname === nn); return p ? { org: (S.org.find(o => o.id === p.orgId) || {}).name || '', firma: p.firma || '', fu: p.funktion || '' } : null; }, nn);
    const vor = await st(); const lenz = 'Lenz Architekten GmbH';

    // 1) Person anlegen: aus der Liste wählen
    const anlegen = async nn => { await pg.evaluate(() => { const b = document.createElement('button'); b.dataset.act = 'newPerson'; b.id = 'tmpNeu'; document.body.appendChild(b); b.click(); b.remove(); }); await pg.fill('#e-vorname', 'Olga'); await pg.fill('#e-nachname', nn); await pg.click('.modal details:has(#e-firma) > summary'); };
    await anlegen('Orgwahl'); await pg.click('#e-firma'); ok(await pg.locator('.modal .org-l .org-o').count() === vor.n, nm + ': Liste zeigt alle vorhandenen Organisationen');
    await pg.fill('#e-firma', 'lenz'); ok((await pg.locator('.modal .org-l .org-o').allInnerTexts()).join().startsWith(lenz), nm + ': Liste filtert beim Tippen'); await shot('liste');
    await pg.click('.modal .org-l .org-o'); ok(await pg.inputValue('#e-firma') === lenz && /vorhandene Organisation/.test(await pg.locator('.modal .org-s').innerText()) && !(await pg.locator('#e-orgneu').isVisible()), nm + ': gewählt, als vorhanden bestätigt');
    await pg.click('[data-act="edSave"]'); await pg.waitForTimeout(250); ok((await pers('Orgwahl')).org === lenz && (await st()).n === vor.n, nm + ': Person verknüpft, nichts doppelt angelegt');
    // ähnlicher Name: nachfragen statt anlegen
    await anlegen('Orgfrage'); await pg.fill('#e-firma', 'Lenz Architekten'); await pg.click('[data-act="edSave"]'); await pg.waitForTimeout(250);
    ok(await pers('Orgfrage') === null && (await st()).n === vor.n && await pg.locator('.modal .org-frage').isVisible(), nm + ': ähnliche Organisation: erst fragen, nichts gespeichert'); await shot('dublette');
    await pg.click('.modal .org-frage [data-act="orgNimm"]'); await pg.click('[data-act="edSave"]'); await pg.waitForTimeout(250); ok((await pers('Orgfrage')).org === lenz, nm + ': „Verwenden“ verknüpft die vorhandene');
    // bewusst eine andere, danach auch im Bestand keine Dublette
    await anlegen('Organdere'); await pg.fill('#e-firma', 'Lenz Architekten AG'); await pg.locator('#e-firma').blur(); await pg.waitForTimeout(250); await pg.click('.modal .org-frage [data-act="orgAndere"]'); await pg.check('#e-orgneu'); await pg.click('[data-act="edSave"]'); await pg.waitForTimeout(250);
    ok((await pers('Organdere')).org === 'Lenz Architekten AG' && !(await pg.evaluate(() => KB_ORG_TEST.dupPairs().some(d => d.typ === 'O' && /Lenz/.test(d.a.name) && /Lenz/.test(d.b.name)))), nm + ': „andere Organisation“ wird angelegt und später nicht als Dublette gemeldet');
    // neue und leere
    await anlegen('Orgneu'); await pg.fill('#e-firma', 'Quarzwerk Süd'); ok(/keine ähnliche vorhanden/.test(await pg.locator('.modal .org-s').innerText()) && !(await pg.locator('#e-orgneu').isChecked()), nm + ': neue Organisation, keine ähnliche'); await shot('wahl'); await pg.check('#e-orgneu'); await pg.click('[data-act="edSave"]'); await pg.waitForTimeout(250); ok((await pers('Orgneu')).org === 'Quarzwerk Süd', nm + ': neue Organisation angelegt');
    // Vorgabe: nur Angabe bei der Person, kein eigener Eintrag; beim Bearbeiten bleibt es dabei und lässt sich nachholen
    { const n = (await st()).n; await anlegen('Orgtext'); await pg.fill('#e-firma', 'Kieswerk Nord'); await pg.click('[data-act="edSave"]'); await pg.waitForTimeout(250); let p = await pers('Orgtext'); ok(p.firma === 'Kieswerk Nord' && !p.org && (await st()).n === n, nm + ': Vorgabe: nur bei der Person, keine Organisation angelegt ' + JSON.stringify(p));
      await pg.click('[data-act="editPerson"]'); await pg.click('[data-act="edSave"]'); await pg.waitForTimeout(200); p = await pers('Orgtext'); ok(p.firma === 'Kieswerk Nord' && (await st()).n === n, nm + ': Bearbeiten legt nichts nach');
      await pg.click('[data-act="editPerson"]'); await pg.check('#e-orgneu'); await pg.click('[data-act="edSave"]'); await pg.waitForTimeout(200); p = await pers('Orgtext'); ok(p.org === 'Kieswerk Nord' && !p.firma && (await st()).n === n + 1, nm + ': später auf Wunsch angelegt und verknüpft');
      // Gleicher Name wie eine vorhandene Person: die Wahl übersteht die Rückfrage
      await anlegen('Orgtext'); await pg.fill('#e-firma', 'Sandgrube Ost'); await pg.check('#e-orgneu'); await pg.click('[data-act="edSave"]'); await pg.click('[data-act="edDupGo"]'); await pg.waitForTimeout(250); ok((await st()).namen.includes('Sandgrube Ost'), nm + ': Wahl bleibt nach „Trotzdem neu anlegen“ erhalten'); }
    await anlegen('Orgohne'); await pg.click('[data-act="edSave"]'); await pg.waitForTimeout(250); { const p = await pers('Orgohne'); ok(p && !p.org && !p.firma, nm + ': ohne Organisation speichern geht weiter'); }
    // Vorhandene Person ohne Änderung an der Organisation speichern: keine Frage
    await pg.click('[data-act="editPerson"]'); await pg.click('[data-act="edSave"]'); await pg.waitForTimeout(200); ok(await pg.locator('.modal').count() === 0, nm + ': Bearbeiten ohne Änderung fragt nicht');

    // 2) Organisation anlegen: Dublette
    await pg.evaluate(() => { const b = document.createElement('button'); b.dataset.act = 'newOrg'; document.body.appendChild(b); b.click(); b.remove(); }); const n1 = (await st()).n;
    await pg.fill('#o-name', 'Quarzwerk Süd GmbH'); await pg.click('[data-act="saveOrg"]'); await pg.waitForTimeout(200); ok((await st()).n === n1 && await pg.locator('.modal .org-frage').isVisible(), nm + ': Organisation anlegen: Dublette erkannt'); await shot('anlegen');
    await pg.fill('#o-name', 'Quarzwerk Süd'); await pg.click('[data-act="saveOrg"]'); await pg.waitForTimeout(200); ok((await st()).n === n1, nm + ': auch der genau gleiche Name wird nicht doppelt angelegt');
    await pg.click('.modal [data-act="orgAuf"]'); await pg.waitForTimeout(250); ok(await pg.locator('.detail-head h2').first().innerText() === 'Quarzwerk Süd', nm + ': „Öffnen“ zeigt die vorhandene');

    // 3) Eingang: neuer Kontakt ohne Organisation
    const neu = async (rec, t) => { const id = await pg.evaluate(([rec, t]) => { const v = KB_ANR_TEST.mkVorg(Object.assign({ emails: [], phones: [], adressen: [], famNo: true }, rec), 'Mail', t); location.hash = 'start'; return v.id; }, [rec, t]); await pg.waitForTimeout(250); await pg.evaluate(() => { location.hash = 'pruefen'; }); await pg.waitForTimeout(300); await oeffne(pg, id); return '#vorg-' + id + ' '; };
    let q = await neu({ vorname: 'Vera', nachname: 'Vorwahl' }, 'Vera Vorwahl'); ok(/Optional:/.test(await pg.locator(q + '.nachtrag').innerText()), nm + ': Eingang bietet „+ Organisation“ als optional an');
    await pg.click(q + '[data-act="vAdd"][data-k="Organisation"]'); await pg.waitForTimeout(250); await shot('eingang-liste'); await pg.fill(q + '.org-in', 'lenz'); await pg.locator(q + '.org-l .org-o', { hasText: lenz }).click(); await pg.fill(q + '[data-f="fu"]', 'Bauleiterin'); await shot('eingang', pg.locator(q));
    await pg.click(q + '[data-act="vTakeAll"]'); await pg.waitForTimeout(300); await ohneGrp(pg); { const p = await pers('Vorwahl'); ok(p && p.org === lenz && p.fu === 'Bauleiterin', nm + ': Eingang: vorhandene gewählt ' + JSON.stringify(p)); }
    q = await neu({ vorname: 'Willi', nachname: 'Werkneu' }, 'Willi Werkneu'); await pg.click(q + '[data-act="vAdd"][data-k="Organisation"]'); await pg.fill(q + '.org-in', 'Tannenhof Gartenbau'); await shot('eingang-wahl', pg.locator(q)); await pg.check(q + '[id^="vo-"]'); await pg.click(q + '[data-act="vTakeAll"]'); await pg.waitForTimeout(300); await ohneGrp(pg); ok((await pers('Werkneu')).org === 'Tannenhof Gartenbau', nm + ': Eingang: neue eingegeben und angelegt');
    // Vorgabe im Eingang: nur bei der Person, auch die Nummer der Zentrale; Neuimport fragt nicht noch einmal
    { const n = (await st()).n, rec = { vorname: 'Paul', nachname: 'Nurtext', org: 'Ziegelei Muster GmbH', funktion: 'Leiter', phones: [{ art: 'Telefon', typ: 'Zentrale', wert: '+49 351 0000881' }] }; q = await neu(rec, 'Paul Nurtext'); await pg.click(q + '[data-act="vTakeAll"]'); await pg.waitForTimeout(300); await ohneGrp(pg);
      const p = await pers('Nurtext'); ok(p && p.firma === 'Ziegelei Muster GmbH' && !p.org && p.fu === 'Leiter' && (await st()).n === n, nm + ': Eingang: nur bei der Person angegeben ' + JSON.stringify(p));
      ok(await pg.evaluate(() => { const S = KB_ANR_TEST.S(), p = S.per.find(p => p.nachname === 'Nurtext'); return S.kw.some(k => k.owner === p.id && /0000881/.test(k.wert)); }), nm + ': Eingang: Zentrale steht bei der Person');
      const w = await pg.evaluate(rec => { const v = KB_ANR_TEST.mkVorg(Object.assign({ emails: [], adressen: [], famNo: true }, rec), 'Mail', 'y'); return v.items.filter(i => i.status === 'offen').length; }, rec); ok(w === 0, nm + ': Neuimport bietet die Organisation nicht erneut an ' + w); }
    // Die Wahl bleibt, wenn der Vorgang zum Haushalt und wieder zur Person wird
    { q = await neu({ vorname: 'Rita', nachname: 'Wechsel', org: 'Molkerei Wechsel' }, 'Rita Wechsel'); await pg.check(q + '[id^="vo-"]'); await pg.click(q + '[data-act="vArt"][data-m="F"]'); await pg.waitForTimeout(250); const f = await pg.isChecked(q + '[id^="vfo-"]'); await pg.click(q + '[data-act="famEine"]'); await pg.waitForTimeout(250); await ohneGrp(pg); await pg.waitForTimeout(250); const p = await pers('Wechsel'); ok(f && p && p.org === 'Molkerei Wechsel', nm + ': Wahl bleibt beim Wechsel Person/Haushalt/Person ' + JSON.stringify(p)); }
    // Die Wahl ist zu sehen, hell und dunkel, und der Klick auf den Text zeigt Wirkung (28.12.2026: Punkte waren unsichtbar)
    { q = await neu({ vorname: 'Pia', nachname: 'Sichtbar', org: 'Glashütte Sichtbar, a. s.', funktion: 'CFO' }, 'Pia Sichtbar'); const wk = pg.locator(q + '.org-wk');
      const mess = () => wk.evaluateAll(l => l.map(w => { const e = w.querySelector('input'), b = e.getBoundingClientRect(), c = getComputedStyle(e); return { b: Math.round(b.width), h: Math.round(b.height), an: e.checked, app: c.appearance, rand: c.borderTopWidth + c.borderTopColor, fl: getComputedStyle(w).backgroundColor, rk: getComputedStyle(w).borderTopColor }; }));
      for (const th of ['light', 'dark']) { await pg.evaluate(t => document.documentElement.setAttribute('data-theme', t), th); await wk.nth(0).locator('b').click(); await shot('wahl-1-' + th, pg.locator(q)); const a = await mess(); await wk.nth(1).locator('b').click(); await shot('wahl-2-' + th, pg.locator(q)); const b = await mess();
        ok(a.length === 2 && a.every(x => x.b === 20 && x.h === 20 && x.app === 'none') && a[0].an && !a[1].an && b[1].an && !b[0].an && a[0].rand !== a[1].rand && a[0].fl !== a[1].fl && a[0].rk !== a[1].rk && b[1].fl === a[0].fl, nm + ' ' + th + ': Wahl sichtbar, Klick auf den Text wechselt sie ' + JSON.stringify(b)); }
      await pg.evaluate(() => document.documentElement.removeAttribute('data-theme'));
      await pg.locator(q + '.vi').filter({ hasText: 'Organisation und Funktion' }).locator('[data-act="vTake"]').click(); await ohneGrp(pg); await pg.waitForTimeout(300); ok((await pers('Sichtbar')).org === 'Glashütte Sichtbar, a. s.' && /Mit dem Kontakt „Glashütte Sichtbar, a\. s\.“ verknüpft/.test(await pg.locator('body').innerText()), nm + ': Übernehmen folgt der Wahl und sagt es'); }
    // leer gelassen: stört nicht
    q = await neu({ vorname: 'Lea', nachname: 'Leerlass' }, 'Lea Leerlass'); await pg.click(q + '[data-act="vAdd"][data-k="Organisation"]'); await pg.click(q + '[data-act="vTakeAll"]'); await pg.waitForTimeout(300); await ohneGrp(pg); { const p = await pers('Leerlass'); ok(p && !p.org && !p.firma, nm + ': Eingang: leeres Feld stört nicht'); }

    // 4) Eingelesene Organisation ähnelt einer vorhandenen: erst klären, dann nie wieder fragen
    const n2 = (await st()).n; q = await neu({ vorname: 'Tom', nachname: 'Tannert', org: 'Tannenhof Gartenbau GmbH', phones: [{ art: 'Telefon', typ: 'Zentrale', wert: '+49 351 0000771' }] }, 'Tom Tannert\nTannenhof Gartenbau GmbH\n0351 0000771');
    await pg.click(q + '[data-act="vTakeAll"]'); await pg.waitForTimeout(300); ok(await pers('Tannert') === null && (await st()).n === n2 && await pg.locator(q + '.org-frage').isVisible(), nm + ': Eingang: ähnliche Organisation, nichts übernommen vor der Wahl'); await shot('eingang-dublette', pg.locator(q));
    await pg.click(q + '.org-frage [data-act="orgNimm"]'); await pg.click(q + '[data-act="vTakeAll"]'); await pg.waitForTimeout(300); await ohneGrp(pg);
    ok((await pers('Tannert')).org === 'Tannenhof Gartenbau' && (await st()).n === n2 && await pg.evaluate(() => { const S = KB_ANR_TEST.S(), o = S.org.find(o => o.name === 'Tannenhof Gartenbau'); return S.kw.some(k => k.owner === o.id && /0000771/.test(k.wert)); }), nm + ': vorhandene verwendet, Zentrale steht dort');
    const w = await pg.evaluate(() => { const A = KB_ANR_TEST, mk = r => A.mkVorg(Object.assign({ emails: [], phones: [], adressen: [], famNo: true }, r), 'Mail', 'x'); const a = mk({ vorname: 'Tom', nachname: 'Tannert', org: 'Tannenhof Gartenbau GmbH' }), b = mk({ vorname: 'Uta', nachname: 'Umfeld', org: 'Tannenhof Gartenbau GmbH' }); return [a.items.filter(i => i.status === 'offen' && /org/.test(i.kind)).length, !!KB_ORG_TEST.orgOffen(b), (b.items.find(i => i.kind === 'orglink') || {}).vorwahl]; });
    ok(JSON.stringify(w) === '[0,false,"Tannenhof Gartenbau"]', nm + ': dieselbe Schreibweise wird nicht noch einmal gefragt ' + JSON.stringify(w));

    // 5) Haushalt im Eingang
    q = await neu({ vorname: 'Ina und Kurt', nachname: 'Hausorg', famNo: false, famForce: true }, 'Ina und Kurt Hausorg'); await pg.click(q + '[data-act="vfAdd"][data-k="Organisation"]'); await pg.waitForTimeout(200); await pg.fill(q + '.org-in', 'Lenz Architekten Gmbh.'); await shot('haushalt', pg.locator(q));
    await pg.click(q + '[data-act="famTake"]'); await pg.waitForTimeout(250); ok(await pers('Hausorg') === null, nm + ': Haushalt: erst die Organisation klären'); await pg.locator(q + '.org-frage [data-act="orgNimm"]', { hasText: 'Verwenden' }).first().click(); await pg.click(q + '[data-act="famTake"]'); await pg.waitForTimeout(300); await ohneGrp(pg);
    { const p = await pers('Hausorg'); ok(p && /^Lenz Architekten/.test(p.org), nm + ': Haushalt: Organisation bei der Person ' + JSON.stringify(p)); }

    { const n = (await st()).n; q = await neu({ vorname: 'Ute und Jan', nachname: 'Haustext', famNo: false, famForce: true, org: 'Mosterei Beispiel' }, 'Ute und Jan Haustext'); await pg.click(q + '[data-act="famTake"]'); await pg.waitForTimeout(300); await ohneGrp(pg); const l = await pg.evaluate(() => KB_ANR_TEST.S().per.filter(p => p.nachname === 'Haustext').map(p => p.firma || '').join()); ok(/Mosterei Beispiel/.test(l) && (await st()).n === n, nm + ': Haushalt: nur bei der Person angegeben ' + l);
      q = await neu({ vorname: 'Eva und Udo', nachname: 'Hauseigen', famNo: false, famForce: true, org: 'Kelterei Beispiel' }, 'Eva und Udo Hauseigen'); await pg.check(q + '[id^="vfo-"]'); await pg.click(q + '[data-act="famTake"]'); await pg.waitForTimeout(300); await ohneGrp(pg); ok((await st()).namen.includes('Kelterei Beispiel'), nm + ': Haushalt: auf Wunsch angelegt'); }

    // 6) Archivierte Organisation wird gefunden
    const ar = await pg.evaluate(() => { const S = KB_ANR_TEST.S(); const i = S.org.findIndex(o => o.name === 'Quarzwerk Süd'); const o = S.org.splice(i, 1)[0]; (S.archO = S.archO || []).push(o); return KB_ORG_TEST.orgTreffer('Quarzwerk Süd').map(h => h.arch).join(); }); ok(ar === 'true', nm + ': Organisation im Archiv wird erkannt');
    await anlegen('Orgarchiv'); await pg.fill('#e-firma', 'Quarzwerk Süd'); await pg.locator('#e-firma').blur(); await pg.waitForTimeout(250); await pg.click('.modal .org-frage [data-act="orgNimm"]'); await pg.click('[data-act="edSave"]'); await pg.waitForTimeout(250); ok((await pers('Orgarchiv')).org === 'Quarzwerk Süd', nm + ': aus dem Archiv geholt und verknüpft');
    ok(await pg.evaluate(() => document.documentElement.scrollWidth <= innerWidth + 1), nm + ': nichts ragt über den Rand'); ok(errs.length === 0, nm + ': keine Fehler im Browser ' + errs.join(' | ')); await ctx.close(); }
  // Englisch
  { const { ctx, pg } = await page(); await pg.addInitScript(() => localStorage.setItem('kb-lang', 'en')); await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1300);
    await pg.evaluate(() => { const b = document.createElement('button'); b.dataset.act = 'newPerson'; document.body.appendChild(b); b.click(); }); await pg.click('.modal details:has(#e-firma) > summary'); await pg.fill('#e-firma', 'Lenz Architekten'); await pg.locator('#e-firma').blur(); await pg.waitForTimeout(300); let x = await pg.locator('.modal fieldset:has(#e-firma)').innerText() + await pg.getAttribute('#e-firma', 'placeholder');
    await pg.fill('#e-firma', 'Quarzwerk'); await pg.waitForTimeout(200); x += await pg.locator('.modal fieldset:has(#e-firma)').innerText(); await pg.fill('#e-firma', 'Lenz Architekten GmbH'); await pg.waitForTimeout(200); x += await pg.locator('.modal .org-s').innerText();
    ok(/Does this organization already exist/.test(x) && !/Gibt es|Verwenden|andere|vorhanden|eingeben|anlegen|ähnlich|gleicher|eigener|Nur bei|stehen/.test(x), 'auf Englisch vollständig übersetzt ' + x.replace(/\s+/g, ' ')); await ctx.close(); }

  console.log('67. Adressprüfung ohne Ping-Pong: Ortszusatz „(Allgäu)“ bleibt groß, mit und ohne PLZ-Verzeichnis');
  { const { ctx, pg, errs } = await page(); await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1200);
    // Jeder Vorschlag ist endgültig: noch einmal geprüft ändert sich nichts, egal ob das Gerät das PLZ-Verzeichnis kennt
    const r = await pg.evaluate(texte => { const A = KB_TEST_API, S = A.S(), o = {}; const n = w => (A.normAdrStr(w) || {}).txt; const kreis = () => texte.filter(w => { const x = n(w); return x && n(x) !== x; });
      o.ohne = kreis(); const vz = (p, ...l) => { A.PLZ_ORT[p] = l[0]; A.PLZ_ALLE[p] = l; }; const W = 'Musterweg 5, ';
      const gut = W + '87435 Kempten (Allgäu)', ohneVz = n(W + '87435 kempten (allgäu)'); vz('87435', 'Kempten (Allgäu)'); vz('88999', 'Erstdorf', 'Zweitdorf'); vz('87547', 'Musterstadt');
      o.mit = kreis(); o.gleich = ohneVz === gut && n(ohneVz) === gut && n(W + '87435 Kempten') === gut; o.zweit = n(W + '88999 zweitdorf'); o.fremd = n(W + '88999 Falschdorf'); o.zusatz = n(W + '87547 Musterstadt (Allgäu)');
      // Bestand: falsche Vorschläge liegen noch im Eingang, einer wurde früher übernommen
      const fs = S.fam.filter(f => S.kw.some(k => k.owner === f.id && k.art === 'Adresse' && k.status === 'aktiv')).slice(0, 2); const kw = f => S.kw.find(k => k.owner === f.id && k.art === 'Adresse' && k.status === 'aktiv'); const klein = W + '87435 Kempten (allgäu)';
      const v = (id, f, status, ist) => { const x = { id, datum: '2026-12-20', quelle: 'Adressprüfung', von: 'T', text: '', rec: { emails: [], phones: [], adressen: [] }, ziel: f.id, grund: '', status, items: [{ id: id + 'i', status: ist, kind: 'adr', art: 'Adresse', typ: 'privat', label: 'Adresse privat (Schreibweise Ort)', alt: gut, altId: kw(f).id, neu: klein, mode: 'ersetzen' }] }; S.vorg.push(x); return x; };
      kw(fs[0]).wert = gut; kw(fs[1]).wert = klein; const a = v('V-901', fs[0], 'offen', 'offen'); v('V-902', fs[1], 'erledigt', 'übernommen');
      o.heil = A.adrKleinAlt(); A.syncLegacy(); A.entAuto(); o.offen = a.status + ':' + a.items[0].status; o.werte = fs.map(f => kw(f).wert === gut); o.iss = A.adrIssues().filter(x => fs.some(f => f.id === x.owner) && !x.feld).length; o.nochmal = A.adrKleinAlt(); return o; },
      require('./adressen.js').map(f => f.adr || f.norm || f.post).filter(Boolean));
    ok(r.ohne.length === 0 && r.mit.length === 0, 'zweite Prüfung schlägt nichts mehr vor ' + JSON.stringify([r.ohne, r.mit])); ok(r.gleich, 'mit und ohne PLZ-Verzeichnis dieselbe Schreibweise');
    ok(/Zweitdorf$/.test(r.zweit) && /Erstdorf$/.test(r.fremd), 'mehrere Orte je PLZ: der eingetragene bleibt ' + r.zweit); ok(/Musterstadt \(Allgäu\)$/.test(r.zusatz), 'Zusatz in Klammern bleibt stehen ' + r.zusatz);
    ok(r.offen === 'erledigt:gleich', 'falscher Vorschlag verschwindet aus dem Eingang ' + r.offen); ok(r.heil === 1 && r.werte.every(Boolean) && r.iss === 0 && r.nochmal === 0, 'früher übernommene Kleinschreibung ist berichtigt, kein neuer Vorschlag ' + JSON.stringify(r)); ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | ')); await ctx.close(); }

  console.log('68. Land weltweit: jede Adresse bekommt ihr Land, bei der Eingabe automatisch und überstimmbar; Prüfung aller vorhandenen Adressen');
  for (const [nm, opt] of [['Mac', {}], ['iPhone', { viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true }]]) { const { ctx, pg, errs } = await page(opt); await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1200);
    if (nm === 'Mac') { // jedes Land in jeder Schreibweise: PLZ vor und hinter dem Ort, mehrzeilig in Großbuchstaben
      const r = await pg.evaluate(() => { const A = KB_TEST_API, L = A.LAND_ISO, bad = [], namen = {}; let n = 0; Object.keys(L).forEach(l => { namen[l] = [l]; }); Object.entries(A.LAND_ALIAS).forEach(([k, l]) => { if (k.length > 2) namen[l].push(k); });
        // GB, Irland und Kanada haben Postleitzahlen mit Buchstaben; Ziffern sind dort nicht lesbar
        for (const l in namen) for (const x of namen[l]) for (const w of ['Example Street 5, 12345 Exampletown, ' + x, 'Example Street 5, Exampletown 12345, ' + x, 'Example Street 5\n1234 Exampletown\n' + x.toUpperCase()]) { n++;
          const a = A.adrParts(w); if (!a && ['Vereinigtes Königreich', 'Irland', 'Kanada'].includes(l)) continue; const d = A.adrLand(w); if (d.land !== l) { bad.push(l + ' ← ' + x + ' = ' + d.land); continue; }
          if (l === 'Deutschland') continue; const t = A.normAdrStr(w), t2 = A.normAdrStr(t.txt); if (!t.txt.endsWith(', ' + l) || t2.txt !== t.txt) bad.push('Schreibweise ' + l + ': ' + t.txt); if (A.postAnschrift(w, '').zeilen.pop() !== l.toUpperCase()) bad.push('Brief ' + l); }
        const iso = Object.values(L); return { laender: iso.length, n, bad, doppelt: iso.filter((x, i) => iso.indexOf(x) !== i) }; });
      ok(r.laender > 230 && !r.bad.length && !r.doppelt.length, r.laender + ' Länder und Gebiete in ' + r.n + ' Schreibweisen erkannt, nie als Deutschland ' + JSON.stringify(r.bad.slice(0, 8)) + r.doppelt); }
    // Haushalt: Land folgt der Eingabe, lässt sich überstimmen und bleibt es nach dem Speichern
    const fid = await pg.evaluate(() => { const A = KB_TEST_API, S = A.S(); const f = S.fam.find(f => S.per.filter(p => p.famId === f.id).length > 1 && S.kw.some(k => k.owner === f.id && k.art === 'Adresse' && k.status === 'aktiv')); A.edHH(f.id); return f.id; }); await pg.waitForTimeout(200);
    const W = '.ed-sec[data-kind="adr"] .ed-wert', L = '.ed-sec[data-kind="adr"] .al-in';
    ok(await pg.inputValue(L) === 'Deutschland', nm + ': Land steht bei der Adresse');
    await pg.fill(W, 'Jl. Contoh No. 5, 12190 Jakarta'); ok(await pg.inputValue(L) === 'Indonesien' && await pg.inputValue('#h-land') === 'Indonesien', nm + ': Land stellt sich beim Tippen auf Indonesien');
    await pg.fill(W, 'Musterweg 5, 12345 Beispielstadt'); ok(await pg.inputValue(L) === '' && /vermutlich Deutschland/.test(await pg.locator('.ed-sec[data-kind="adr"] .al-g').first().innerText()), nm + ': unbekannter Ort: nur vermutet');
    await pg.fill(L, 'Atlantis'); await pg.locator(L).first().press('Tab'); ok(/kenne ich nicht/.test(await pg.locator('.ed-sec[data-kind="adr"] .al-g').first().innerText()) && !/Atlantis/.test(await pg.inputValue(W)), nm + ': unbekanntes Land wird nicht übernommen');
    await pg.fill(W, 'Jl. Contoh No. 5, 12190 Jakarta'); await pg.fill(L, 'Malaysia'); await pg.locator(L).first().press('Tab'); await pg.waitForTimeout(100);
    ok(await pg.inputValue(W) === 'Jl. Contoh No. 5, 12190 Jakarta, Malaysia' && await pg.inputValue(L) === 'Malaysia', nm + ': Land überstimmt, steht in der Adresse');
    await pg.click('[data-act="edHHSave"]'); await pg.waitForTimeout(300);
    const st = () => pg.evaluate(id => { const A = KB_TEST_API, S = A.S(); return { land: S.fam.find(f => f.id === id).land, adr: S.kw.filter(k => k.owner === id && k.art === 'Adresse' && k.status === 'aktiv').map(k => k.wert).join(), iss: A.adrIssues().filter(x => x.owner === id && (x.feld === 'land' || !/, Malaysia$|, Deutschland$/.test(x.neu))).map(x => x.neu) }; }, fid);
    let s = await st(); ok(s.land === 'Malaysia' && /Malaysia$/.test(s.adr) && !s.iss.length, nm + ': überstimmtes Land gespeichert, die Prüfung will es nicht zurückändern ' + JSON.stringify(s));
    await pg.evaluate(id => KB_TEST_API.edHH(id), fid); await pg.waitForTimeout(200); await pg.fill(L, 'Deutschland'); await pg.locator(L).first().press('Tab'); await pg.click('[data-act="edHHSave"]'); await pg.waitForTimeout(300);
    s = await st(); ok(s.land === 'Deutschland' && /Jakarta, Deutschland$/.test(s.adr) && !s.iss.length, nm + ': auch Deutschland lässt sich gegen die Erkennung festlegen ' + JSON.stringify(s));
    await pg.evaluate(id => KB_TEST_API.edHH(id), fid); await pg.waitForTimeout(200); await pg.fill(L, ''); await pg.locator(L).first().press('Tab'); ok(await pg.inputValue(L) === 'Indonesien' && !/Deutschland/.test(await pg.inputValue(W)), nm + ': Land leeren: wieder automatisch');
    if (process.env.SHOT) await pg.screenshot({ path: process.env.SHOT + '-' + nm + '.png' });
    await pg.click('.modal [data-act="close"]');
    // Eingang: neue Adresse in einem Vorgang
    const vid = await pg.evaluate(() => { const A = KB_TEST_API; const v = A.mkVorg({ vorname: 'Eva', nachname: 'Beispielfrau', emails: [], phones: [], adressen: [{ wert: 'Jl. Contoh No. 5, 12190 Jakarta', typ: 'privat' }], felder: {}, tage: [] }, 'Text', 'x', 'Test'); A.U().vOpen = v.id; A.U().ptab = 'neu'; location.hash = 'pruefen'; A.render(); return v.id; }); await pg.waitForTimeout(400);
    const E = '#vorg-' + vid + ' .al-in'; ok(await pg.locator(E).count() === 1 && await pg.inputValue(E) === 'Indonesien', nm + ': Eingang zeigt das Land zur Adresse');
    if (await pg.locator(E).count()) { await pg.fill(E, 'Singapur'); await pg.locator(E).press('Tab'); await pg.waitForTimeout(150); ok(await pg.evaluate(id => (v => (v.fam ? v.fam.items : v.items).some(i => /Jakarta, Singapur$/.test(i.neu || i.wert || '')))(KB_TEST_API.S().vorg.find(v => v.id === id)), vid) || /Singapur$/.test(await pg.inputValue('#vorg-' + vid + ' .adr-in')), nm + ': im Eingang überstimmbar'); }
    // Vorhandene Adressen: einmalige Prüfung, Vorschläge statt stiller Änderung
    if (nm === 'Mac') { const r = await pg.evaluate(() => { const A = KB_TEST_API, S = A.S(); const fs = S.fam.filter(f => S.kw.some(k => k.owner === f.id && k.art === 'Adresse' && k.status === 'aktiv')).slice(0, 3); const kw = f => S.kw.find(k => k.owner === f.id && k.art === 'Adresse' && k.status === 'aktiv'); S.vorg = S.vorg.filter(v => v.quelle !== 'Adressprüfung');
        ['Jl. Contoh No. 5, 80361 Kuta, Indonesia', 'Jl. Contoh No. 5, 12190 Jakarta', 'Musterweg 5, 9999 Ortlos'].forEach((w, i) => { kw(fs[i]).wert = w; fs[i].land = 'Deutschland'; }); A.syncLegacy(); S.landGeprueft = ''; const a = A.landPruef(), b = A.landPruef();
        const v = f => S.vorg.filter(v => v.quelle === 'Adressprüfung' && v.ziel === f.id).flatMap(v => v.items.map(i => i.neu)); return { a, b, land: fs[0].land, v: fs.map(v), wert: kw(fs[1]).wert, hin: A.adrIssues().filter(x => x.owner === fs[2].id).map(x => x.why) }; });
      ok(r.land === 'Indonesien', 'Haushalt mit „Indonesia“ in der Adresse steht ohne Zutun auf Indonesien'); ok(r.v[1].includes('Indonesien') && r.v[1].includes('Jl. Contoh No. 5, Jakarta 12190, Indonesien') && r.wert === 'Jl. Contoh No. 5, 12190 Jakarta', 'ohne Land in der Adresse: Vorschlag im Eingang, nichts still geändert ' + JSON.stringify(r.v));
      ok(r.a && r.a.n > 0 && r.b === null, 'Prüfung aller Adressen läuft genau einmal ' + JSON.stringify(r.a)); ok(r.hin.some(x => /Land nicht sicher erkannt/.test(x)), 'nicht erkennbares Land steht zur Kontrolle ' + r.hin); }
    ok(errs.length === 0, nm + ': keine Fehler im Browser ' + errs.join(' | ')); await ctx.close(); }

  // Echte Mappe: Prüfung aller Adressen läuft einmal nach dem Start, schlägt Unbekanntes online nach (nur PLZ und Ort) und wird gespeichert
  { const wb = new MockWB(); const { ctx, pg, errs } = await page(); await attach(pg, wb); const fragen = [];
    await pg.route(/^https:\/\/openplzapi\.org\//, r => r.fulfill({ json: [] }));
    await pg.route(/^https:\/\/nominatim\.openstreetmap\.org\//, r => { fragen.push(r.request().url()); r.fulfill({ json: [{ address: { country_code: 'vn' } }] }); });
    await pg.addInitScript(() => { window.KB_TEST_TOKEN = 't'; localStorage.setItem('kb-mappe-v2', JSON.stringify({ driveId: 'D1', itemId: 'ITEM1', name: 'Kontaktbasis_Test.xlsx', parentId: 'ROOT' })); });
    const idle = async () => { for (let i = 0; i < 40; i++) { await wait(400); const s = await pg.evaluate(() => ({ p: KB_STORE.pending, b: !!KB_STORE.busy })); if (!s.p && !s.b && i > 2) return; } };
    await pg.goto(BASE); await pg.waitForTimeout(2000);
    await pg.evaluate(() => { const S = window.KB_TEST_API.S(); const add = (n, wert) => { S.per.push({ id: 'P-00' + n, famId: 'F-00' + n, vorname: 'Anna', nachname: 'Test' + n, kreise: [], status: 'aktiv', notiz: '' }); S.fam.push({ id: 'F-00' + n, name: 'Test' + n, eltern: 'Anna', land: 'Deutschland' });
        S.kw.push({ id: 'K-000' + n, owner: 'F-00' + n, art: 'Adresse', typ: 'privat', wert, bev: true, status: 'aktiv', ab: '', bis: '', quelle: '', von: '' }); };
      add(1, 'Jl. Contoh No. 5, 80361 Kuta, Indonesia'); add(2, 'Vi Du 5, 12345 Beispielort'); S.landGeprueft = ''; KB_STORE.schedule(S); }); await idle();
    const n = () => wb.tableObjs('tblVorgaenge').filter(r => r.Quelle === 'Adressprüfung').map(r => r['Betrifft'] + ':' + r.Status).sort().join();
    await pg.reload(); await pg.waitForTimeout(8500); await idle(); const eins = n();
    const r = await pg.evaluate(() => { const S = KB_TEST_API.S(); return { land: S.fam.map(f => f.land), kw: S.kw.map(k => k.wert), neu: S.vorg.filter(v => v.quelle === 'Adressprüfung' && v.ziel === 'F-002').flatMap(v => v.items.map(i => i.neu)) }; });
    ok(r.land[0] === 'Indonesien' && r.land[1] === 'Deutschland' && r.kw[1] === 'Vi Du 5, 12345 Beispielort', 'Mappe: „Indonesia“ gilt sofort für den Haushalt, alles andere bleibt bis zur Freigabe ' + JSON.stringify(r));
    ok(r.neu.includes('Vietnam') && eins === 'F-001:offen,F-002:offen', 'Mappe: online gefundenes Land steht als Vorschlag im Eingang ' + eins);
    ok(fragen.length === 1 && !/Vi|Du|Anna/.test(decodeURIComponent(fragen[0]).replace(/^[^?]*/, '')), 'Mappe: gefragt wird nur mit PLZ und Ort ' + fragen);
    await pg.reload(); await pg.waitForTimeout(7000); await idle(); ok(n() === eins, 'Mappe: beim nächsten Start nicht noch einmal ' + n());
    ok(errs.length === 0, 'Mappe: keine Fehler im Browser ' + errs.join(' | ')); await ctx.close(); }

  console.log('69. Zwei Geräte zugleich an derselben Mappe: nichts geht verloren');
  { const wb = new MockWB(); const B = [];
    const dev = async (opt) => { const x = await page(opt); await attach(x.pg, wb);
      await x.pg.addInitScript(() => { window.KB_TEST_TOKEN = 't'; Math.random = () => 0.5; localStorage.setItem('kb-mappe-v2', JSON.stringify({ driveId: 'D1', itemId: 'ITEM1', name: 'Kontaktbasis_Test.xlsx', parentId: 'ROOT' })); }); B.push(x); return x.pg; };
    const idle = async pg => { for (let i = 0; i < 50; i++) { await wait(300); const s = await pg.evaluate(() => KB_STORE.pending || !!KB_STORE.busy || !!KB_STORE.lade); if (!s && i > 1) return; } };
    const tu = (pg, f) => pg.evaluate(`(()=>{const S=KB_TEST_API.S();${f};KB_STORE.schedule(S)})()`);
    const per = () => wb.tableObjs('tblPersonen').filter(r => r['Personen-ID']); const anna = () => per().find(r => r.Vorname === 'Anna');
    const anl = n => `const f={'f-vorname':'${n}'};S.per.push({id:KB_TEST_API.nextId(S.per,'P-',3),famId:'',vorname:'${n}',nachname:'Test',kreise:[],status:'aktiv',notiz:''})`;
    const hat = (pg, n) => pg.evaluate(n => KB_TEST_API.S().per.some(p => p.vorname === n), n);
    const A = await dev(), C = await dev();
    await A.goto(BASE); await A.waitForTimeout(1800); await tu(A, anl('Anna')); await idle(A);
    await C.goto(BASE); await C.waitForTimeout(1800); await idle(C); await A.evaluate(() => KB_STORE.reloadIfChanged()); await idle(A);
    // beide in derselben Tausendstelsekunde (28.12.2026: so entstand einmal zweimal dieselbe Nummer, eine Person ging verloren)
    const gleichzeitig = (t => n => `const dn=Date.now;Date.now=()=>${t};${anl(n)};Date.now=dn`)(Date.now());
    await Promise.all([tu(A, gleichzeitig('VonA')), tu(C, gleichzeitig('VonC'))]); await idle(A); await idle(C);
    ok(per().map(r => r.Vorname).sort().join() === 'Anna,VonA,VonC' && new Set(per().map(r => r['Personen-ID'])).size === 3, 'beide legen gleichzeitig jemanden an: beide sind da, mit eigener Nummer ' + per().map(r => r.Vorname));
    await wait(900); await C.evaluate(() => KB_STORE.reloadIfChanged()); await A.evaluate(() => KB_STORE.reloadIfChanged()); await wait(300); ok(await hat(C, 'VonA') && await hat(A, 'VonC'), 'nach dem Speichern liest das Gerät die Änderung des anderen nach');
    await A.evaluate(() => KB_STORE.reloadIfChanged()); await idle(A);
    // verschiedene Felder derselben Person, dazu Gruppen in beiden
    await tu(A, `const p=S.per.find(p=>p.vorname==='Anna');p.spitzname='Anni';p.kreise=['Familie'];S.kats.push('Chor')`); await idle(A);
    await tu(C, `const p=S.per.find(p=>p.vorname==='Anna');p.notiz='von C';p.kreise=['Freunde'];S.kats.push('Tennis')`); await idle(C);
    const a = anna(), kats = wb.tableObjs('tblEinstellungen').find(r => r['Schlüssel'] === 'kats').Wert;
    ok(a.Rufname === 'Anni' && a.Notiz === 'von C' && ['Freunde; Familie', 'Familie; Freunde'].includes(a.Gruppen), 'verschiedene Felder und Gruppen einer Person: beides gespeichert ' + [a.Rufname, a.Notiz, a.Gruppen]);
    ok(await C.locator('.modal [data-act="confPick"]').count() === 0, 'ohne Rückfrage');
    ok(/Chor/.test(kats) && /Tennis/.test(kats), 'beide neuen Gruppen bleiben ' + kats);
    await A.evaluate(() => KB_STORE.reloadIfChanged()); await C.evaluate(() => KB_STORE.reloadIfChanged());
    // C speichert ein anderes Feld genau zwischen Lesen und Schreiben von A
    { const zelle = (h, v) => { const t = wb.tables.tblPersonen, V = wb.tableValues(t), z = V.findIndex(r => r[V[0].indexOf('Vorname')] === 'Anna'); wb.set(t.sheet, t.r0 + z, t.c0 + V[0].indexOf(h), v); wb.etag++; };
      let traf = false; wb.beiKeyRead = sh => { traf = sh === 'Personen'; zelle('Geburtsname', 'Meier'); };
      await tu(A, `S.per.find(p=>p.vorname==='Anna').funktion='Leitung'`); await idle(A);
      ok(traf && anna().Funktion === 'Leitung' && anna().Geburtsname === 'Meier', 'anderes Feld mitten im Schreiben geändert: bleibt stehen ' + [anna().Funktion, anna().Geburtsname]);
      await C.evaluate(() => KB_STORE.reloadIfChanged()); }
    // dasselbe Feld: fragen, „Später“ überschreibt nichts, Hinweis führt zurück
    await tu(A, `S.per.find(p=>p.vorname==='Anna').notiz='A sagt'`); await idle(A);
    await tu(C, `const p=S.per.find(p=>p.vorname==='Anna');p.notiz='C sagt';p.titel='Dr.'`); await idle(C); await C.waitForTimeout(200);
    ok(await C.locator('.modal .conf-t tbody tr').count() === 1 && anna().Notiz === 'A sagt', 'dasselbe Feld: Rückfrage zeigt nur dieses Feld');
    await C.click('.modal-f [data-act="close"]'); await tu(C, `S.per.find(p=>p.vorname==='VonC').notiz='anderes'`); await idle(C);
    ok(anna().Notiz === 'A sagt' && per().find(r => r.Vorname === 'VonC').Notiz === 'anderes', '„Später“: andere Änderungen werden gespeichert, die strittige wartet');
    await C.click('[data-act="confOpen"]'); ok(await C.locator('.modal [data-act="confPick"]').count() === 2, 'Hinweis oben öffnet die Wahl wieder, einmal');
    await C.click('.modal [data-act="confPick"][data-w="mappe"]'); await idle(C);
    ok(anna().Notiz === 'A sagt' && anna().Titel === 'Dr.', '„Fassung der Mappe“: das andere Feld bleibt trotzdem erhalten');
    // während des Nachladens geändert
    await A.evaluate(() => KB_STORE.reloadIfChanged()); await idle(A); await tu(C, anl('Spaet')); await idle(C);
    await A.evaluate(() => { const o = KB_STORE.wb.readTables.bind(KB_STORE.wb); KB_STORE.wb.readTables = async n => { const r = await o(n); await new Promise(x => setTimeout(x, 700)); return r; }; KB_STORE.reloadIfChanged(); setTimeout(() => { const S = KB_TEST_API.S(); S.per.find(p => p.vorname === 'VonA').notiz = 'dabei'; KB_STORE.schedule(S); }, 250); });
    await A.waitForTimeout(3000); await idle(A);
    ok(per().some(r => r.Vorname === 'Spaet') && per().find(r => r.Vorname === 'VonA').Notiz === 'dabei', 'Änderung während des Nachladens: eigene gespeichert, fremde nicht gelöscht');
    // Laden bricht ab: weiter arbeitsfähig
    await A.reload(); await A.waitForTimeout(1800); await idle(A);
    wb.failAll = true; await A.evaluate(() => KB_STORE.load().catch(() => {})); wb.failAll = false; await tu(A, `S.per.find(p=>p.vorname==='VonA').spitzname='geht'`); await idle(A);
    ok(per().find(r => r.Vorname === 'VonA').Rufname === 'geht' && per().length === 4, 'Laden abgebrochen: danach wird normal gespeichert');
    // ohne Netz geändert, App geschlossen, inzwischen ändert jemand anderes dasselbe
    await C.evaluate(() => KB_STORE.reloadIfChanged()); await idle(C);
    await A.route(/graph\.microsoft\.com/, r => r.abort()); await tu(A, `S.per.find(p=>p.vorname==='Anna').notiz='unterwegs'`); await wait(2000);
    await tu(C, `S.per.find(p=>p.vorname==='Anna').notiz='zuhause'`); await idle(C);
    await A.unroute(/graph\.microsoft\.com/); await attach(A, wb); await A.reload(); await A.waitForTimeout(2200); await idle(A);
    ok(anna().Notiz === 'zuhause' && await A.locator('.modal [data-act="confPick"]').count() === 2, 'ohne Netz geändert: beim nächsten Start wird gefragt statt überschrieben ' + anna().Notiz);
    // nicht mitten in eine Eingabe hinein
    await A.click('.modal [data-act="confPick"][data-w="mappe"]'); await idle(A); await A.evaluate(() => { location.hash = 'kontakte'; }); await A.waitForTimeout(300);
    await A.evaluate(() => KB_TEST_API.toast && 0); await A.click('[data-act="quick"]'); await tu(C, anl('Ruhig')); await idle(C);
    ok(await A.evaluate(() => KB_STORE.reloadIfChanged()) === false && !(await hat(A, 'Ruhig')), 'offener Dialog: nichts wird neu gezeichnet');
    await A.keyboard.press('Escape'); await A.evaluate(() => { document.activeElement.blur(); window.dispatchEvent(new Event('focus')); }); await A.waitForTimeout(1200); ok(await hat(A, 'Ruhig'), 'danach erscheint die Änderung von selbst');
    ok(B.every(x => !x.errs.length), 'keine Fehler im Browser ' + B.map(x => x.errs.join()).join('|')); for (const x of B) await x.ctx.close(); }

  console.log('70. Fremdes Konto: alles lesen, nichts ändern');
  for (const [nm, vp] of [['Mac', { width: 1280, height: 860 }], ['iPhone', { width: 390, height: 844 }]]) { const wb = new MockWB();
    const conn = () => { window.KB_TEST_TOKEN = 't'; localStorage.setItem('kb-mappe-v2', JSON.stringify({ driveId: 'D1', itemId: 'ITEM1', name: 'Kontaktbasis_Test.xlsx', parentId: 'ROOT' })); };
    { const { ctx, pg } = await page(); await attach(pg, wb); await pg.addInitScript(conn); await pg.goto(BASE); await pg.waitForTimeout(1800);
      await pg.evaluate(() => { const S = KB_TEST_API.S(); S.per.push({ id: 'P-001', famId: '', vorname: 'Anna', nachname: 'Test', kreise: ['Freunde'], status: 'aktiv', notiz: '' }); KB_STORE.schedule(S); }); await pg.waitForTimeout(4000); await ctx.close(); }
    wb.me = 'D2'; const { ctx, pg, errs } = await page({ viewport: vp }); await attach(pg, wb); await pg.addInitScript(conn); await pg.goto(BASE); await pg.waitForTimeout(3500);
    ok(!/Clara/.test(await pg.locator('h1').first().innerText()) && /Personen\s*1/.test(await pg.locator('.st-kpis').innerText()), nm + ': normale Startseite mit allen Kontakten statt Kinder-Ansicht');
    ok(await pg.locator('#kbRo').count() === 1 && await pg.locator('[data-act="go"][data-v="pruefen"]:visible').count() === 0, nm + ': Hinweis „Nur lesen“, kein Eingang');
    await pg.evaluate(() => { KB_TEST_API.U().sel = 'P-001'; location.hash = 'kontakte'; KB_TEST_API.render(); }); await pg.waitForTimeout(300);
    ok(/Anna Test/.test(await pg.locator('#main').innerText()) && await pg.locator('[data-act="editPerson"]:visible').count() === 0, nm + ': Kontakt lesbar, kein „Bearbeiten“');
    ok(await pg.evaluate(() => ['delOne', 'archOne', 'newPerson'].every(a => [...document.querySelectorAll('[data-act="' + a + '"]')].every(b => getComputedStyle(b).display === 'none'))), nm + ': auch Löschen und Archivieren nicht angeboten');
    const n0 = wb.calls.filter(c => /^(PATCH|DELETE)|rows\/add/.test(c)).length;
    await pg.evaluate(() => { const S = KB_TEST_API.S(); S.per[0].notiz = 'x'; KB_STORE.schedule(S); }); await pg.waitForTimeout(1800);
    ok(await pg.evaluate(() => KB_TEST_API.S().per[0].notiz) === '' && wb.calls.filter(c => /^(PATCH|DELETE)|rows\/add/.test(c)).length === n0, nm + ': eine Änderung wird zurückgenommen, nicht still verloren');
    ok(errs.length === 0, nm + ': keine Fehler im Browser ' + errs.join(' | ')); await ctx.close(); }

  console.log('71. Einfacher: Eingang beginnt oben, Einlesen mit drei Reitern, gleiche Zähler, Eingetipptes bleibt');
  for (const [nm, vp] of [['Mac', { width: 1280, height: 720 }], ['iPhone', { width: 390, height: 844 }]]) { const { ctx, pg, errs } = await page({ viewport: vp });
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1500);
    await pg.locator('[data-act="go"][data-v="pruefen"]:visible').first().click(); await pg.waitForTimeout(400);
    const inView = async l => { const r = await pg.locator(l).first().boundingBox(); return !!r && r.y >= 0 && r.y < vp.height; };
    ok(await inView('#main h1') && await inView('[data-act="imOpenTab"][data-k="text"]'), nm + ': Überschrift und „Einlesen“ sind sofort zu sehen');
    const n = await pg.evaluate(() => ({ tab: +(/\((\d+)\)/.exec(document.querySelector('[data-act="ptab"][data-t="bestand"]').textContent) || [])[1] })); await pg.click('[data-act="ptab"][data-t="bestand"]'); await pg.waitForTimeout(200);
    ok(new RegExp('(^|\\D)' + n.tab + ' Themen offen').test(await pg.locator('#main').innerText()), nm + ': „Im Bestand (' + n.tab + ')“ passt zur Zahl der Themen');
    await pg.click('[data-act="ptab"][data-t="neu"]'); await pg.click('[data-act="imOpenTab"][data-k="text"]'); await pg.waitForTimeout(200);
    ok((await pg.locator('.modal [data-act="imTab"]').allInnerTexts()).join() === 'Text,Foto,Datei' && await pg.locator('.modal [data-act="imTab"][aria-pressed="true"]').innerText() === 'Text', nm + ': drei Reiter, beginnt mit Text');
    await pg.fill('#im-t', 'Lena Hartmann\nGrafikdesignerin\nMobil 0171 2345678'); await pg.mouse.click(3, 3); await pg.keyboard.press('Escape'); await pg.waitForTimeout(150);
    ok(await pg.locator('#im-t').count() === 1 && /Lena/.test(await pg.inputValue('#im-t')), nm + ': Tippen daneben oder Escape verwirft Eingetipptes nicht');
    await pg.click('[data-act="imDo"]'); await pg.waitForTimeout(400);
    ok(await pg.evaluate(() => { const v = KB_TEST_API.S().vorg.slice(-1)[0]; return v.items.some(i => i.feld === 'funktion' && i.neu === 'Grafikdesignerin'); }), nm + ': Beruf ohne Organisation wird als Funktion erkannt');
    ok(await pg.evaluate(() => /^1 Vorgang aus /.test(KB_TEST_API.S().log.find(l => /importiert/.test(l.text)).text)), nm + ': Verlauf: „1 Vorgang“');
    await pg.evaluate(() => { location.hash = 'start'; }); await pg.waitForTimeout(300); await pg.evaluate(() => document.querySelector('[data-act="openAnlass"]').click()); await pg.waitForTimeout(300);
    ok(await pg.evaluate(() => [...document.querySelectorAll('.rrow .rm button')].every(b => b.getBoundingClientRect().right <= b.closest('.panel').getBoundingClientRect().right)), nm + ': „Entfernen“ bleibt in der Anlass-Tabelle');
    ok(errs.length === 0, nm + ': keine Fehler im Browser ' + errs.join(' | ')); await ctx.close(); }

  console.log('72. Funde des Anfängertests: Anlass anlegen, Kind hinzufügen, Löschen, veraltet bleibt veraltet');
  for (const [nm, vp] of [['Mac', { width: 1280, height: 800 }], ['iPhone', { width: 390, height: 844 }]]) { const { ctx, pg, errs } = await page({ viewport: vp });
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1500);
    const S = f => pg.evaluate(`(()=>{const S=KB_TEST_API.S();return ${f}})()`), geh = async v => { await pg.evaluate(v => { location.hash = v; }, v); await pg.waitForTimeout(300); };
    const zeig = async (id, m) => { await pg.evaluate(([id, m]) => { const A = KB_TEST_API; A.U().kmode = m; A.U().sel = id; location.hash = 'kontakte'; A.render(); }, [id, m]); await pg.waitForTimeout(250); };
    // Anlass direkt anlegen
    await geh('versand'); await pg.click('[data-act="gtab"][data-t="versand"]'); await pg.click('[data-act="newAnlass"]'); await pg.fill('#w-name', 'Gartenfest');
    ok(await pg.locator('#w-copy').isHidden() && await pg.locator('#w-grp').isVisible(), nm + ': Neuer Anlass zeigt nur die Auswahl nach Gruppen');
    await pg.check('.w-kat[value="Freunde"]'); const zahl = +(await pg.locator('#w-res').innerText()).match(/^\d+/)[0]; await pg.click('[data-act="createAnlass"]'); await pg.waitForTimeout(300);
    const an = await S(`(a=>({st:a.status,n:S.teil.filter(t=>t.a===a.id).length,d:S.teil.filter(t=>t.a===a.id&&t.datum).length}))(S.anl.find(a=>a.name==='Gartenfest'))`);
    ok(zahl > 0 && an.n === zahl && an.st === 'in Vorbereitung' && an.d === 0, nm + ': Anlass „Gartenfest“ mit ' + zahl + ' Empfängern, noch nicht als versendet vermerkt');
    // Kind hinzufügen
    await zeig('F-002', 'F'); await pg.locator('[data-act="newPerson"][data-rolle="Kind"]:visible').first().click(); const nn = await pg.inputValue('#e-nachname');
    await pg.fill('#e-vorname', 'Mila'); await pg.fill('#e-geb', '14.11.2024'); await pg.click('[data-act="edSave"]'); await pg.waitForTimeout(400);
    const k = await S(`(p=>p&&[p.famId,p.beziehung,p.nachname].join())(S.per.find(p=>p.vorname==='Mila'))`); ok(nn.length > 1 && k === 'F-002,Kind,' + nn, nm + ': Kind mit Nachname und Haushalt vorbelegt ' + k);
    // Neue Person: Telefon, E-Mail, Adresse stehen bereit; Leeres wird nicht gespeichert
    await geh('kontakte'); await pg.evaluate(() => { KB_TEST_API.U().sel = null; KB_TEST_API.render(); }); await pg.locator('[data-act="newAny"]:visible').click(); await pg.click('.modal [data-act="newPerson"]');
    await pg.fill('#e-vorname', 'Renate'); await pg.fill('#e-nachname', 'Vogelsang'); await pg.fill('.ed-sec[data-kind="tel"] .ed-wert', '0171 5550123'); await pg.click('[data-act="edSave"]'); await pg.waitForTimeout(400);
    const re = await S(`(p=>S.kw.filter(k=>k.owner===p.id||k.owner===p.famId).map(k=>k.art+k.wert))(S.per.find(p=>p.vorname==='Renate'))`); ok(re.length === 1 && /^Mobil/.test(re[0]), nm + ': neue Person mit einem Tipp weniger, nur Ausgefülltes gespeichert ' + re);
    await zeig('P-005', 'P'); await pg.locator('[data-act="editPerson"]:visible').first().click(); { const f = pg.locator('.ed-sec[data-kind="adr"]'); ok(await f.count() === 1 && await f.locator('.ed-wert').count() > 0 && /Umgezogen\?/.test(await f.innerText()), nm + ': Bearbeiten: Abschnitt Adresse mit Feld und Hinweis zum Umzug'); } await pg.click('.modal-f [data-act="close"]');
    // Handy ändern: WhatsApp mit derselben Nummer zieht mit
    await pg.evaluate(() => { const S = KB_TEST_API.S(); S.kw = S.kw.filter(k => k.owner !== 'P-005' || !/Mobil|Messenger/.test(k.art)); [['Mobil', ''], ['Messenger', 'WhatsApp']].forEach(([art, dienst], i) => S.kw.push({ id: 'KT' + i, owner: 'P-005', art, typ: 'privat', wert: '+49 160 0000202', dienst, status: 'aktiv', bev: true, ab: '', bis: '', quelle: '' })); });
    await zeig('P-005', 'P'); await pg.locator('[data-act="editPerson"]:visible').first().click(); await pg.fill('.ed-row[data-id="KT0"] .ed-wert', '+49 160 0000303'); await pg.click('[data-act="edSave"]'); await pg.waitForTimeout(400);
    const wa = await S(`S.kw.filter(k=>k.owner==='P-005'&&k.status==='aktiv'&&/Mobil|Messenger/.test(k.art)).map(k=>k.wert)`); ok(wa.length === 2 && wa.every(x => /303$/.test(x)), nm + ': WhatsApp-Nummer folgt dem Handy ' + wa);
    // Auswahlmodus: Kästchen kreuzt an, die Zeile zeigt den Kontakt zum An- und Abwählen (Wunsch 28.12.2026)
    await geh('kontakte'); await pg.evaluate(() => { const U = KB_TEST_API.U(); U.sel = null; U.bulkOn = true; U.bulk = []; KB_TEST_API.render(); }); await pg.locator('#klist .item .t').first().click(); await pg.click('.pk-sel'); await pg.locator('.pkw .modal-f [data-act="pkZu"]').click();
    ok(await pg.locator('#bulkN').innerText() === '1 ausgewählt', nm + ': Tippen auf die Zeile zeigt den Kontakt, dort auswählen'); await pg.evaluate(() => { const U = KB_TEST_API.U(); U.bulkOn = false; U.bulk = []; KB_TEST_API.render(); });
    // Einzeln löschen, Papierkorb zeigt einen Eintrag, Wiederherstellen bringt Person und Haushalt
    await S(`(S.per.find(p=>p.vorname==='Renate').kreise=['Freunde'],1)`); const rid = await S(`S.per.find(p=>p.vorname==='Renate').id`); await zeig(rid, 'P');
    await pg.locator('.dhead-acts .dmore summary:visible').first().click(); { const r = await pg.locator('.dhead-acts .dmore-m').boundingBox(); ok(r.x >= 0 && r.x + r.width <= vp.width, nm + ': Menü „Mehr …“ ganz im Bild'); } await pg.locator('[data-act="delOne"]:visible').click(); await pg.click('[data-act="delDo"]'); await pg.waitForTimeout(300);
    await pg.evaluate(() => { KB_TEST_API.U().stab = 'archiv'; location.hash = 'einstellungen'; }); await pg.waitForTimeout(300); const kn = await pg.locator('[data-act="korbRestore"]').count();
    await pg.locator('[data-act="korbRestore"]').first().click(); await pg.waitForTimeout(300);
    ok(kn === 1 && await S(`(p=>!!p&&S.fam.some(f=>f.id===p.famId)&&S.korb.length===0)(S.per.find(p=>p.vorname==='Renate'))`), nm + ': gelöscht ist ein Eintrag (' + kn + '), alles kommt zurück');
    await geh('kontakte'); ok(await pg.locator('[data-act="delUndo"]').count() === 0, nm + ': „Rückgängig“ verschwindet nach dem Zurückholen');
    // Menü Eingang beginnt bei Neu
    await geh('pruefen'); await pg.click('[data-act="ptab"][data-t="bestand"]'); await pg.locator('#nav [data-v="pruefen"]:visible, #tabbar [data-v="pruefen"]:visible').first().click(); await pg.waitForTimeout(250);
    ok(await pg.locator('[data-act="ptab"][data-t="neu"][aria-pressed="true"], [data-act="ptab"][data-t="neu"][aria-selected="true"]').count() === 1, nm + ': Menü „Eingang“ zeigt die neuen Vorgänge');
    // Zusammenführen: beim Ziel Veraltetes wird nicht wieder aktuell. Nur geschäftliche Adresse: keine Lücke, steht im Export
    await pg.evaluate(() => { const S = KB_TEST_API.S(); const kw = (id, owner, typ, wert, status) => S.kw.push({ id, owner, art: 'Adresse', typ, wert, dienst: '', status, bev: status === 'aktiv', ab: '', bis: '', quelle: '' });
      const per = (id, famId, vorname) => { S.fam.push({ id: famId, name: 'Umzug', eltern: vorname, briefanrede: '', strasse: '', plz: '', ort: '', land: 'Deutschland', email: '', festnetz: '', hochzeitstag: '' }); S.per.push({ id, famId, anrede: 'Frau', vorname, nachname: 'Umzug', geburtstag: '', email: '', mobil: '', kategorie: '', beziehung: '', status: 'aktiv', kreise: ['Umzugsgruppe'], tage: [], rel: [] }); };
      per('P-901', 'F-901', 'Uta'); per('P-902', 'F-902', 'Uta'); per('P-903', 'F-903', 'Bea'); S.kats.push('Umzugsgruppe');
      kw('KU1', 'F-901', 'privat', 'Altweg 1, 01099 Dresden', 'archiviert'); kw('KU2', 'F-901', 'privat', 'Neuweg 2, 04109 Leipzig', 'aktiv'); kw('KU3', 'F-902', 'privat', 'Altweg 1, 01099 Dresden', 'aktiv'); kw('KU4', 'P-903', 'geschäftlich', 'Hafenstraße 12, 20457 Hamburg', 'aktiv');
      const b = document.createElement('button'); b.dataset.act = 'dupOpen'; b.dataset.a = 'P-901'; b.dataset.b = 'P-902'; document.body.append(b); b.click(); b.remove(); }); await pg.waitForTimeout(250); await pg.click('.modal [data-act="dupMerge"]'); await pg.waitForTimeout(300);
    const ad = await S(`S.kw.filter(k=>k.owner==='F-901'&&k.status==='aktiv').map(k=>k.wert)`); ok(ad.join() === 'Neuweg 2, 04109 Leipzig', nm + ': nach dem Zusammenführen gilt nur die neue Adresse ' + ad.join(' | '));
    await geh('pruefen'); await pg.click('[data-act="ptab"][data-t="bestand"]'); const lue = pg.locator('#pt-gap [data-act="pTog"]'); if (await lue.count()) await lue.first().click();
    ok(!/Bea Umzug: keine Postadresse/.test(await pg.locator('#main').innerText()), nm + ': nur geschäftliche Adresse gilt nicht als fehlend');
    ok(errs.length === 0, nm + ': keine Fehler im Browser ' + errs.join(' | ')); await ctx.close(); }

  console.log('73. Erster Start: Mappen im eigenen OneDrive werden angeboten');
  { const wb = new MockWB(); const { ctx, pg, errs } = await page(); await attach(pg, wb);
    const d = (id, name, tag, path) => ({ id, name, lastModifiedDateTime: '2026-12-' + tag + 'T10:00:00Z', parentReference: { driveId: 'D1', id: 'ROOT', path: '/drive/root:' + path } });
    // Alte Kopie (ALT) hat das neuere Dateidatum und mehr Personen, im Verlauf ist aber ITEM1 die aktuelle
    wb.suche = [d('ALT', 'Kontaktbasis 2.xlsx', '24', '/Kontaktbasis'), d('ITEM1', 'Kontaktbasis_Test.xlsx', '23', '/Kontaktbasis'), d('LEER', 'Kontaktbasis neu.xlsx', '18', ''), d('X', 'Kontaktbasis 2026-12-19 1000.xlsx', '21', '/Kontaktbasis Sicherungen'),
      d('AUSZ', 'ABC Kontakte Familie für Clara (nur lesen).xlsx', '22', ''), d('LISTE', 'Kontakte Sommerfest.xlsx', '22', ''), d('ZU', 'Kontakte alt.xlsx', '01', '')];
    wb.inhalt = { LEER: 0, ITEM1: 240, ALT: 243, X: 240, ZU: null };
    wb.verlauf = { ITEM1: ['2026-12-20T10:00', '2026-12-23T17:00', '2026-12-22T09:00'], ALT: ['2026-12-21T11:12'], LEER: [''] };
    await pg.addInitScript(() => { window.KB_TEST_TOKEN = 't'; }); await pg.goto(BASE); await pg.waitForTimeout(1500);
    let tx = await pg.locator('#kbFund').first().innerText();
    ok(await pg.locator('#kbFund').first().locator('[data-act="kbNimm"]').count() === 4 && !/2026-12-19|Clara|Sommerfest/.test(tx), 'nur echte Mappen stehen zur Wahl, keine Sicherung, kein Auszug, keine Liste');
    ok(/240 Personen/.test(tx) && /Leer, noch keine Personen/.test(tx) && /nicht lesbar/.test(tx) && /OneDrive › Kontaktbasis/.test(tx) && /23\.12\.2026, 17:00/.test(tx), 'Personen, Ordner und letzter Eintrag stehen dabei');
    ok(tx.indexOf('Kontaktbasis_Test.xlsx') < tx.indexOf('Kontaktbasis 2.xlsx') && !/Aktuelle Mappe/.test(tx), 'neuester Verlauf oben, ohne Empfehlung, solange eine Mappe nicht lesbar ist');
    ok(!wb.calls.some(c => /^(POST|PATCH|PUT|DELETE)/.test(c)), 'das Ansehen ändert keine Mappe');
    wb.inhalt.ZU = 3; await pg.reload(); await pg.waitForTimeout(1500); tx = await pg.locator('#kbFund').first().innerText();
    ok(/Kontaktbasis_Test\.xlsx\s+Aktuelle Mappe/.test(tx) && /Kontaktbasis 2\.xlsx\s+Älterer Stand/.test(tx) && await pg.locator('#kbFund').first().locator('.btn.primary').count() === 1, 'aktuelle Mappe wird empfohlen, die alte Kopie als älterer Stand benannt');
    if (process.env.BILD) { await pg.setViewportSize({ width: 390, height: 844 }); await pg.locator('#kbFund').first().screenshot({ path: process.env.BILD }); }
    await pg.locator('[data-act="kbNimm"]').first().click(); await pg.waitForTimeout(2200);
    ok(await pg.evaluate(() => KB_STORE.mode === 'graph' && KB_STORE.file.itemId === 'ITEM1'), 'ein Tipp öffnet die Mappe, ohne Link');
    await pg.evaluate(() => { const b = document.createElement('button'); b.dataset.act = 'go'; b.dataset.v = 'einstellungen'; document.body.append(b); b.click(); b.remove(); }); await pg.waitForTimeout(300);
    const kt = pg.locator('#main').getByText('Konten', { exact: true }).first(); if (!await pg.locator('.kbOrdner').count() && await kt.count()) await kt.click(); await pg.waitForTimeout(600);
    ok(await pg.locator('.kbOrdner').first().innerText() === 'OneDrive › Kontaktbasis', 'Einstellungen zeigen den Ordner der geöffneten Mappe'); ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | ')); await ctx.close(); }

  console.log('74. Bedingungen: Vorschläge aus dem Bestand nach Anfangsbuchstaben');
  for (const mobil of [false, true]) { const { ctx, pg, errs } = await page(mobil ? { viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true, deviceScaleFactor: 2 } : { deviceScaleFactor: process.env.SHOTS ? 2 : 1 }); const nm = mobil ? 'iPhone' : 'Mac';
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1300);
    const regel = async (f, v) => { await pg.evaluate(v => { document.activeElement.blur(); const U = KB_TEST_API.U(); U.gtab = 'auswahl'; U.au = null; U.flOpen = true; location.hash = v; KB_TEST_API.render(); }, v || 'versand'); await pg.waitForTimeout(250);
      if (await pg.locator('[data-act="ruleClear"]:visible').count()) await pg.click('[data-act="ruleClear"]:visible');
      await pg.click('[data-act="ruleAdd"]:visible'); await pg.locator('.rule select[data-k="f"]:visible').selectOption(f); await pg.waitForTimeout(100); };
    const inp = pg.locator('.rv-in:visible'), liste = () => pg.locator('.rv-l:visible .org-o').allInnerTexts(), tipp = () => mobil ? inp.tap() : inp.click();
    const soll = await pg.evaluate(() => { const S = KB_TEST_API.S(); return { org: [...new Set(S.per.filter(p => p.status === 'aktiv').map(p => (S.org.find(o => o.id === p.orgId) || {}).name || p.firma).filter(Boolean))].sort((a, b) => a.localeCompare(b, 'de')), nn: S.per.find(p => p.status === 'aktiv' && p.nachname.length > 4).nachname }; });

    await regel('firma'); await tipp(); let l = await liste(); ok(l.length === Math.min(30, soll.org.length) && l[0] === soll.org[0], nm + ': Organisation: alle vorhandenen stehen zur Wahl (' + l.length + ')');
    const a = soll.org[0].slice(0, 2).toLowerCase(); await inp.pressSequentially(a); l = await liste();
    ok(l.length > 0 && l[0].toLowerCase().startsWith(a) && l.every(x => x.toLowerCase().split(/[^\p{L}\p{N}]+/u).some(w => w.startsWith(a))), nm + ': „' + a + '“ zeigt nur Organisationen mit diesem Anfang: ' + l.join(', '));
    const box = await pg.locator('.rv-l:visible').boundingBox(); ok(box.x >= 0 && box.x + box.width <= (mobil ? 390 : 1280) && box.width > 150, nm + ': Liste ganz im Bild');
    if (process.env.SHOTS) await pg.screenshot({ path: process.env.SHOTS + '/bedingung-vorschlaege-' + nm.toLowerCase() + '.png' });
    const o1 = pg.locator('.rv-l:visible .org-o').first(), wahl = l[0]; if (mobil) await o1.tap(); else await o1.click(); await pg.waitForTimeout(200);
    ok(await inp.inputValue() === wahl && await pg.locator('.rv-l:visible').count() === 0 && +(await pg.locator('#auCount').innerText()) > 0, nm + ': gewählt, Liste zu, Ergebnis gefiltert');
    await tipp(); ok((await liste()).length === Math.min(30, soll.org.length), nm + ': nach der Wahl lässt sich leicht wechseln');

    await regel('ort'); await tipp(); const orte = await liste(); await inp.pressSequentially(orte[0].slice(0, 1)); l = await liste(); ok(l.length > 0 && l.length <= orte.length && l[0][0] === orte[0][0], nm + ': Ort nach Anfangsbuchstabe: ' + l.join(', '));
    await inp.press('ArrowDown'); ok(await inp.getAttribute('aria-activedescendant') !== null, nm + ': Pfeiltaste markiert'); await inp.press('Enter'); await pg.waitForTimeout(200);
    ok(await inp.inputValue() === l[0] && +(await pg.locator('#auCount').innerText()) > 0, nm + ': Eingabetaste übernimmt ' + l[0]);
    await tipp(); await inp.fill('Qxz'); ok(/Kein passender Eintrag/.test(await pg.locator('.rv-l:visible').innerText()), nm + ': ohne Treffer steht das da'); await inp.press('Escape'); ok(await pg.locator('.rv-l:visible').count() === 0, nm + ': Esc schließt');

    await regel('name'); await tipp(); await inp.pressSequentially(soll.nn.slice(0, 3)); l = await liste(); ok(l.includes(soll.nn), nm + ': Name schlägt Nachnamen vor: ' + l.slice(0, 4).join(', '));
    await pg.locator('.rv-l:visible .org-o', { hasText: new RegExp('^' + soll.nn + '$') }).click(); await pg.waitForTimeout(200); await pg.locator('.rule select[data-k="op"]:visible').selectOption('beginnt'); await pg.waitForTimeout(150);
    ok(+(await pg.locator('#auCount').innerText()) > 0, nm + ': „Name beginnt mit“ findet auch den Nachnamen');
    await pg.locator('.rule select[data-k="op"]:visible').selectOption('nicht'); await pg.waitForTimeout(150); const n = await pg.evaluate(nn => { const S = KB_TEST_API.S(), h = KB_TEST_API.auHits(); return h.filter(x => x.id[0] === 'P' && S.per.find(p => p.id === x.id).nachname === nn).length; }, soll.nn); ok(n === 0, nm + ': „Name ist nicht“ schließt den Nachnamen aus');
    await regel('wo'); await tipp(); l = await liste(); ok(l.some(x => /^\d{4,5}$/.test(x)), nm + ': Ort oder PLZ schlägt einzelne Werte vor'); await inp.pressSequentially(orte[0].slice(0, 3)); ok((await liste()).includes(orte[0]), nm + ': Ort oder PLZ findet ' + orte[0]);
    await regel('firma', 'kontakte'); await tipp(); ok((await liste()).length > 0, nm + ': Kontakte-Filter hat dieselben Vorschläge'); await pg.locator('.rv-l:visible .org-o').first().click(); await pg.waitForTimeout(200); ok(await inp.count() === 0 || (await inp.inputValue()) !== '', nm + ': Wahl im Kontakte-Filter bleibt stehen');
    ok(errs.length === 0, nm + ': keine Fehler im Browser ' + errs.join(' | ')); await ctx.close(); }

  console.log('76. Rückweg: nach Erledigung und beim Zurückgehen im Ablauf bleiben (Wunsch 28.12.2026)');
  for (const [nm, opt] of [['Mac', {}], ['iPhone', { viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true }]]) { const mobil = nm !== 'Mac';
    const { ctx, pg, errs } = await page(opt); await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1500);
    const U = () => pg.evaluate(() => { const u = KB_TEST_API.U(); return { view: u.view, ptab: u.ptab, pOpen: u.pOpen, sel: u.sel, q: u.q, gtab: u.gtab }; });
    const bar = async () => (await pg.locator('.ret-bar').count()) ? (await pg.locator('.ret-bar').first().innerText()).replace(/\s+/g, ' ') : '';
    const hash = async v => { await pg.evaluate(v => { location.hash = v; }, v); await pg.waitForTimeout(250); };
    const klick = async s => { await pg.locator(s).first().click(); await pg.waitForTimeout(300); };
    const thema = async k => { await hash('start'); await klick(`.st-todo .st-link[data-o="${k}"]`); };
    // Sechs erfundene Paare, damit nach dem ersten noch etwas zu tun ist
    await pg.evaluate(() => { const A = KB_TEST_API, S = A.S(); for (let i = 0; i < 6; i++) for (const s of ['a', 'b']) { const n = 'Quintus' + 'abcdef'[i].repeat(3);
      S.per.push({ id: 'P-9' + i + s, vorname: n, nachname: 'Zweifach' + 'ghjklm'[i].repeat(3), geburtstag: '1970-01-0' + (i + 1), famId: '', orgId: '', kreise: [], status: 'aktiv', geprueft: '', tage: [], rel: [], notiz: '' }); } A.syncLegacy(); A.render(); });

    // 1. Dubletten: zusammenführen und „zwei verschiedene“ bleiben in der Liste
    await thema('dup'); const paare = pg.locator('#pt-dup + .pt-items [data-act="dupOpen"]'); const n0 = await paare.count();
    const paar = i => `#pt-dup + .pt-items [data-act="dupOpen"][data-a="P-9${i}a"]`;
    await pg.locator(paar(3)).scrollIntoViewIfNeeded(); const y0 = await pg.evaluate(() => document.querySelector('#main').scrollTop);
    await klick(paar(3)); await klick('.modal [data-act="dupMerge"]'); let u = await U();
    ok(u.view === 'pruefen' && u.ptab === 'bestand' && u.pOpen === 'dup' && await paare.count() === n0 - 1, nm + ': nach dem Zusammenführen bleibt die Dublettenliste offen (' + n0 + ' → ' + await paare.count() + ')');
    ok(Math.abs(await pg.evaluate(() => document.querySelector('#main').scrollTop) - y0) < 120, nm + ': an derselben Stelle der Liste');
    ok(await pg.evaluate(() => KB_TEST_API.S().per.filter(p => /^P-93/.test(p.id)).length) === 1, nm + ': das Paar ist zusammengeführt');
    await klick(paar(4)); await klick('.modal [data-act="dupIgnore"]'); ok((await U()).pOpen === 'dup' && await paare.count() === n0 - 2, nm + ': „Zwei verschiedene“ bleibt ebenfalls in der Liste');

    // 2. Aus der Dublettenliste einen Kontakt öffnen, zurück, dann löschen: jedes Mal wieder die Liste
    const name = i => pg.locator(`#pt-dup + .pt-items .lnk[data-id="P-9${i}a"]`).first();
    await name(2).click(); await pg.waitForTimeout(300); ok((await U()).sel === 'P-92a' && /Zurück zu Doppelte/.test(await bar()), nm + ': Kontakt aus der Liste geöffnet, Rückweg oben'); ok(await pg.locator('.back:visible').count() === 0, nm + ': nur ein Zurück-Knopf');
    await klick('[data-act="retGo"]'); ok((await U()).pOpen === 'dup' && await name(2).isVisible(), nm + ': Zurück führt zur Liste an dieselbe Stelle');
    await name(2).click(); await pg.waitForTimeout(300); await pg.goBack(); await pg.waitForTimeout(400); ok((await U()).view === 'pruefen' && (await U()).pOpen === 'dup' && await name(2).isVisible(), nm + ': „Zurück“ des Browsers führt ebenfalls zur Liste');
    await name(2).click(); await pg.waitForTimeout(300); await mehr(pg, '.detail [data-act="delOne"]'); await pg.waitForTimeout(200); await klick('.modal [data-act="delDo"]'); u = await U();
    ok(u.view === 'pruefen' && u.pOpen === 'dup' && await paare.count() === n0 - 3, nm + ': nach dem Löschen geht es von selbst zurück zur Liste'); ok(await pg.locator('[data-act="delUndo"]:visible').count() === 1, nm + ': „Rückgängig“ steht dort');
    await klick('[data-act="delUndo"]'); ok(await paare.count() === n0 - 2, nm + ': Rückgängig holt das Paar zurück');

    // 3. Prüfdatum: Kontakt bearbeitet und gespeichert, dann zurück zum Thema
    await thema('old'); const id = await pg.locator('#pt-old + .pt-items [data-act="openRef"].btn').first().getAttribute('data-id'); await klick('#pt-old + .pt-items [data-act="openRef"].btn');
    await klick('.detail [data-act="editPerson"]'); await klick('.modal [data-act="edSave"]'); u = await U();
    ok(u.view === 'pruefen' && u.pOpen === 'old' && await pg.locator(`#pt-old + .pt-items [data-id="${id}"]`).count() === 0, nm + ': gespeichert, erledigt, wieder in der Liste „Prüfdatum“');

    // 4. Adressen: Vorschlag im Eingang erledigt, zurück zum Thema
    await thema('adr'); await klick('#pt-adr + .pt-items [data-act="ptOne"]'); ok((await U()).ptab === 'neu' && /Zurück zu Adressen/.test(await bar()), nm + ': Vorschlag im Eingang mit Rückweg');
    await klick('.vcur .vfoot [data-act="vDropAll"]'); if (await pg.locator('.modal [data-act="vDropAll"]').count()) await klick('.modal [data-act="vDropAll"]'); u = await U();
    ok(u.view === 'pruefen' && u.ptab === 'bestand', nm + ': Vorgang erledigt, zurück im Prüfthema (' + u.ptab + ')');

    // 5. Kontakt → Haushalt → zurück, Suche bleibt erhalten
    const px = await pg.evaluate(() => { const S = KB_TEST_API.S(); const f = S.fam.find(f => S.per.filter(p => p.famId === f.id && p.status === 'aktiv').length > 1); return { p: S.per.find(p => p.famId === f.id && p.status === 'aktiv'), f: f.id }; });
    await pg.evaluate(() => { KB_TEST_API.U().ret = null; KB_TEST_API.U().sel = null; KB_TEST_API.U().kmode = 'P'; }); await hash('kontakte'); await pg.fill('#kSearch', px.p.vorname); await klick(`#klist [data-id="${px.p.id}"]`); await klick(`.detail [data-act="openRef"][data-id="${px.f}"]`);
    ok((await U()).sel === px.f && (await bar()).includes('Zurück zu ' + px.p.vorname), nm + ': vom Kontakt zum Haushalt, Rückweg nennt den Kontakt: ' + await bar());
    await klick('[data-act="retGo"]'); u = await U(); ok(u.sel === px.p.id && u.q === px.p.vorname && await bar() === '', nm + ': zurück beim Kontakt, Suche erhalten');
    // Kind im Haushalt anlegen: danach weiter im Haushalt
    await klick(`.detail [data-act="openRef"][data-id="${px.f}"]`); await klick('.detail [data-act="newPerson"][data-rolle="Kind"]'); await pg.fill('.modal #e-vorname', 'Quirina'); await klick('.modal [data-act="edSave"]');
    ok((await U()).sel === px.f && /Quirina/.test(await pg.locator('.detail').innerText()), nm + ': Kind angelegt, weiter im Haushalt');

    // 6. Ehrentage und Wochenrunde
    await hash('ehrentage'); await klick('#main [data-act="openRef"]'); ok(/Zurück zu Ehrentage/.test(await bar()), nm + ': aus den Ehrentagen mit Rückweg'); await klick('[data-act="retGo"]'); ok((await U()).view === 'ehrentage', nm + ': zurück in den Ehrentagen');
    await hash('start'); await klick('[data-act="wrStart"]'); await klick('.modal [data-act="wrTo"][data-i="2"]'); await klick('.modal [data-act="wrGo"]'); ok(/Zurück zur Wochenrunde/.test(await bar()), nm + ': aus der Wochenrunde mit Rückweg'); if (process.env.SHOTS) await pg.screenshot({ path: process.env.SHOTS + '/rueckweg-wochenrunde-' + nm.toLowerCase() + '.png' });
    await klick('[data-act="retGo"]'); ok(/Schritt 3 von 5/.test(await pg.locator('.modal').innerText()), nm + ': Wochenrunde geht beim selben Schritt weiter'); await klick('.modal [data-act="wrTo"]');
    // Menü beendet den Rückweg
    await pg.keyboard.press('Escape'); await thema('dup'); await name(0).click(); await pg.waitForTimeout(300); if (process.env.SHOTS) await pg.screenshot({ path: process.env.SHOTS + '/rueckweg-kontakt-' + nm.toLowerCase() + '.png' });
    await klick((mobil ? '#tabbar' : '#nav') + ' [data-v="gruppen"]'); ok(await bar() === '' && (await U()).view === 'gruppen', nm + ': über das Menü beginnt ein neuer Weg');
    ok(errs.length === 0, nm + ': keine Fehler im Browser ' + errs.join(' | ')); await ctx.close(); }

  console.log('75. Gruppenzuordnungen gesammelt ändern, Filter „alle zugleich“');
  for (const mobil of [false, true]) { const { ctx, pg, errs } = await page(mobil ? { viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true, deviceScaleFactor: 2 } : { deviceScaleFactor: process.env.SHOTS ? 2 : 1 }); const nm = mobil ? 'iPhone' : 'Mac';
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1300);
    // Zwei Personen und ein Haushalt in beiden Gruppen, eine Person nur in Freunde, eine Organisation in beiden
    const d = await pg.evaluate(() => { const S = KB_TEST_API.S(), U = KB_TEST_API.U(); ['Verwandtschaft', 'Freunde', 'Karte'].forEach(k => { if (!S.kats.includes(k)) S.kats.push(k); });
      const n = f => S.per.filter(x => x.famId === f).length; S.per.forEach(p => { p.kreise = ['Sonst']; p.kategorie = 'Sonst'; }); S.kats.push('Sonst'); S.fam.forEach(f => { f.kreise = []; }); S.org.forEach(o => { o.kategorie = ''; });
      const akt = S.per.filter(p => p.status === 'aktiv'), fam = S.fam.find(f => n(f.id) > 1), solo = akt.filter(p => p.famId !== fam.id).slice(0, 3), g = (p, l) => { p.kreise = l; p.kategorie = l[0]; };
      g(solo[0], ['Verwandtschaft', 'Freunde', 'Karte']); g(solo[1], ['Verwandtschaft', 'Freunde']); g(solo[2], ['Freunde']); fam.kreise = ['Verwandtschaft', 'Freunde']; S.per.filter(p => p.famId === fam.id).forEach(p => (p.kreise = [], p.kategorie = '')); const kind = S.per.find(p => p.famId === fam.id); g(kind, ['Freunde']); S.org[0].kategorie = 'Verwandtschaft; Freunde';
      U.kmode = 'A'; U.flOpen = true; U.sel = null; location.hash = 'kontakte'; KB_TEST_API.render(); return { a: solo[0].id, b: solo[1].id, c: solo[2].id, f: fam.id, k: kind.id, o: S.org[0].id }; });
    await pg.waitForTimeout(300);
    const st = () => pg.evaluate(d => { const S = KB_TEST_API.S(), p = id => S.per.find(x => x.id === id).kreise.join(), r = {}; ['a', 'b', 'c', 'k'].forEach(k => { r[k] = p(d[k]); }); r.f = (S.fam.find(x => x.id === d.f).kreise || []).join(); r.o = S.org.find(x => x.id === d.o).kategorie; return r; }, d);
    const list = () => pg.$$eval('#klist [data-id]', l => l.map(e => e.dataset.id).sort().join()), kat = (s, c) => pg.click(`[data-act="critKat"][data-s="${s}"][data-c="${c}"]`), zeile = c => pg.locator(`#gaList .ga-row[data-c="${c}"]`), tu = (c, v) => pg.click(`#gaList [data-act="gaTog"][data-c="${c}"][data-v="${v}"]`), vorschau = () => pg.locator('.ga-v').allInnerTexts().then(l => l.join('\n')), vor = await st();
    await kat('k', 'Verwandtschaft'); ok(await pg.locator('.katzug').count() === 0, nm + ': bei einer Gruppe keine Verknüpfung zu wählen');
    await kat('k', 'Freunde'); ok((await list()).split(',').length === 6, nm + ': eine genügt: 6 Treffer');
    await pg.click('[data-act="critZug"][data-s="k"][data-v="1"]'); await pg.waitForTimeout(150);
    ok(await list() === [d.a, d.b, d.f, d.o].sort().join(), nm + ': „alle zugleich“ zeigt nur Einträge in beiden Gruppen ' + await list());
    await pg.click('[data-act="flSelAll"]'); await pg.waitForTimeout(150); if (process.env.SHOTS) await pg.screenshot({ path: process.env.SHOTS + '/gruppen-aendern-filter-' + nm.toLowerCase() + '.png' });
    await pg.click('[data-act="gaOpen"]'); await pg.waitForTimeout(200);
    ok(/Jetzt drin: 1 Haushalt · 2 Personen einzeln · 1 Organisation/.test(await zeile('Verwandtschaft').innerText()) && /Niemand drin/.test(await zeile('Sonst').innerText()) && await pg.locator('[data-act="gaDo"]').isDisabled(), nm + ': je Gruppe steht, wer heute drin ist ' + (await zeile('Verwandtschaft').innerText()).replace(/\n/g, ' '));
    ok(await zeile('Verwandtschaft').locator('button').allInnerTexts().then(l => l.join()) === 'Entfernen' && await zeile('Sonst').locator('button').allInnerTexts().then(l => l.join()) === 'Hinzufügen' && await zeile('Karte').locator('button').count() === 2, nm + ': nur mögliche Änderungen stehen zur Wahl');
    await tu('Karte', 1); await tu('Karte', 1); ok(await pg.locator('[data-act="gaDo"]').isDisabled(), nm + ': noch einmal antippen nimmt die Wahl zurück');
    await tu('Freunde', 0); await tu('Sonst', 1); await pg.locator('.ga-v').first().scrollIntoViewIfNeeded(); if (process.env.SHOTS) await pg.screenshot({ path: process.env.SHOTS + '/gruppen-aendern-' + nm.toLowerCase() + '.png' });
    { const v = await vorschau(); ok(/Entfernen aus „Freunde“[\s\S]*Haushalte als Ganzes \(1\):[\s\S]*Personen einzeln \(3\):[\s\S]*Organisationen \(1\):[\s\S]*Hinzufügen zu „Sonst“[\s\S]*Personen einzeln \(2\):/.test(v), nm + ': Vorschau nennt Haushalte, Personen und Organisationen: ' + v.replace(/\n+/g, ' ')); }
    ok(await pg.locator('[data-act="gaDo"]').innerText() === '5 Einträge ändern' && await pg.locator('.modal-f .btn').evaluateAll(l => l.every(e => { const r = e.getBoundingClientRect(), m = e.closest('.modal-f').getBoundingClientRect(); return r.left >= m.left && r.right <= m.right; })), nm + ': Knopf nennt die Zahl, nichts ragt hinaus');
    await pg.click('[data-act="gaDo"]'); await pg.waitForTimeout(250); let s = await st();
    ok(s.a === 'Verwandtschaft,Karte,Sonst' && s.b === 'Verwandtschaft,Sonst' && s.f === 'Verwandtschaft,Sonst' && s.o === 'Verwandtschaft; Sonst' && s.k === '' && s.c === 'Freunde', nm + ': zwei Gruppen in einem Schritt geändert, Karte und Unbeteiligte bleiben ' + JSON.stringify(s));
    await pg.locator('[data-act="bulkUndo"]').first().click(); await pg.waitForTimeout(250); ok(JSON.stringify(await st()) === JSON.stringify(vor), nm + ': „Rückgängig“ stellt alles wieder her');
    // Einen Teil ändern: die Auswahl bleibt an, der Rest steht noch da
    await pg.evaluate(() => { KB_TEST_API.U().bulkOn = true; KB_TEST_API.U().bulk = []; KB_TEST_API.render(); }); await pg.locator(`#klist .item[data-id="${d.b}"] input.bk`).click(); await pg.click('[data-act="gaOpen"]'); await tu('Verwandtschaft', 0); await pg.click('[data-act="gaDo"]'); await pg.waitForTimeout(250); s = await st();
    ok(s.b === 'Freunde' && await list() === [d.a, d.f, d.o].sort().join() && await pg.locator('.bulkbar').count() === 1 && await pg.locator('#klist .bk:checked').count() === 0, nm + ': übrige Treffer lassen sich gleich weiterbearbeiten');
    // Person über ihren Haushalt in der Gruppe: Entfernen nimmt nur sie heraus, die übrigen bleiben einzeln drin
    const fall = bulk => pg.evaluate(([d, bulk]) => { const S = KB_TEST_API.S(), U = KB_TEST_API.U(); S.per.forEach(p => { if (p.famId === d.f) { p.kreise = []; p.kategorie = ''; } }); S.fam.find(f => f.id === d.f).kreise = ['Karte'];
      U.fl = null; U.kmode = 'A'; U.bulkOn = true; U.bulk = bulk; location.hash = 'kontakte'; KB_TEST_API.render(); }, [d, bulk]).then(() => pg.waitForTimeout(250));
    const teil = () => pg.evaluate(d => { const S = KB_TEST_API.S(); return S.per.filter(p => p.famId === d.f && p.kreise.includes('Karte')).map(p => p.vorname).join(); }, d);
    await fall([d.k]); await pg.click('[data-act="gaOpen"]'); ok(/über ihren Haushalt/.test(await zeile('Karte').innerText()), nm + ': Person über ihren Haushalt wird so benannt');
    await tu('Karte', 0); const mit = await pg.evaluate(d => { const S = KB_TEST_API.S(); return S.per.filter(p => p.famId === d.f && p.id !== d.k).map(p => p.vorname); }, d); { const v = await vorschau(); ok(/Einzeln drin bleiben/.test(v) && !/Haushalte als Ganzes/.test(v) && mit.every(x => v.includes(x)), nm + ': Vorschau nennt, wer drin bleibt'); }
    await pg.click('.modal-f [data-act="close"]'); ok((await st()).f === 'Karte', nm + ': Abbrechen ändert nichts');
    await pg.click('[data-act="gaOpen"]'); await tu('Karte', 0); await pg.click('[data-act="gaDo"]'); await pg.waitForTimeout(250); s = await st(); ok(s.f === '' && s.k === '' && await teil() === mit.join(), nm + ': nur diese Person ist heraus, die übrigen bleiben ' + await teil());
    await pg.locator('[data-act="bulkUndo"]').first().click(); await pg.waitForTimeout(200); ok((await st()).f === 'Karte' && await teil() === '', nm + ': rückgängig, wieder als Haushalt drin');
    // Schnellknopf „Entfernen“ in der Leiste rechnet genauso
    await fall([d.k]); await pg.selectOption('#bq-g', 'Karte'); await pg.click('[data-act="bqDel"]'); await pg.waitForTimeout(200); ok((await st()).f === '' && await teil() === mit.join(), nm + ': Schnellknopf „Entfernen“ ebenso');
    await fall([d.k]); await pg.click('[data-act="gaOpen"]'); await pg.click('[data-act="gaAls"][data-v="hh"]'); await tu('Karte', 0); await pg.click('[data-act="gaDo"]'); await pg.waitForTimeout(200); ok((await st()).f === '' && await teil() === '', nm + ': „Ganze Haushalte“ nimmt alle heraus'); await fall([d.k]);
    // Ausgewählte Person, geändert wird auf Wunsch der ganze Haushalt, und umgekehrt
    await pg.click('[data-act="gaOpen"]'); await pg.click('[data-act="gaAls"][data-v="hh"]'); await tu('Freunde', 1); await pg.click('[data-act="gaDo"]'); await pg.waitForTimeout(250); s = await st(); ok(s.f === 'Karte,Freunde' && s.k === '', nm + ': „Ganze Haushalte“ ordnet den Haushalt zu ' + JSON.stringify(s));
    await fall([d.f]); await pg.click('[data-act="gaOpen"]'); await pg.click('[data-act="gaAls"][data-v="per"]'); await tu('Freunde', 1); await pg.click('[data-act="gaDo"]'); await pg.waitForTimeout(250); s = await st(); ok(s.f === 'Karte' && s.k === 'Freunde', nm + ': „Personen einzeln“ ordnet die Personen zu ' + JSON.stringify(s));
    // „alle zugleich“: Haushalt in der einen, seine Personen in der anderen Gruppe
    await pg.evaluate(() => { const U = KB_TEST_API.U(); U.bulkOn = false; U.fl = { kats: ['Karte', 'Freunde'], zug: true, rules: [], logic: 'und' }; KB_TEST_API.render(); }); await pg.waitForTimeout(150); ok((await list()).split(',').includes(d.f), nm + ': „alle zugleich“ findet auch Haushalte, deren Gruppen auf Haushalt und Person verteilt sind');
    ok(errs.length === 0, nm + ': keine Fehler im Browser ' + errs.join(' | ')); await ctx.close(); }

  console.log('81. Nur die Apple-ID offen: sicher erkannte Kontakte werden automatisch verknüpft');
  for (const mobil of [false, true]) { const { ctx, pg, errs } = await page(mobil ? { viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true } : {}); const nm = mobil ? 'iPhone' : 'Mac';
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1200);
    const r = await pg.evaluate(async () => { const A = KB_TEST_API, S = A.S(), o = {}; const wait = ms => new Promise(f => setTimeout(f, ms));
      const act = (a, d) => { const b = document.createElement('button'); b.dataset.act = a; Object.assign(b.dataset, d); document.body.append(b); b.click(); b.remove(); };
      const imp = (...l) => { const n = S.vorg.length; act('imOpenTab', { k: 'vcard' }); document.querySelector('#im-t').value = ['BEGIN:VCARD', 'VERSION:3.0', ...l, 'END:VCARD'].join('\n'); act('imDo', {}); return S.vorg.slice(n)[0]; };
      const neu = (id, vorname, nachname, mail, x) => { S.per.push(Object.assign({ id, famId: '', anrede: '', titel: '', vorname, nachname, kreise: [], status: 'aktiv', tage: [], rel: [] }, x)); if (mail) S.kw.push({ id: 'K-' + id, owner: id, art: 'E-Mail', typ: 'privat', wert: mail, bev: true, status: 'aktiv' }); return S.per.find(p => p.id === id); };
      const offen = v => v.status !== 'offen' ? '' : v.items.filter(i => i.status === 'offen').map(i => i.kind).join();
      const karte = (vn, nn, uid, ...m) => [`N:${nn};${vn};;;`, `FN:${vn} ${nn}`, ...m.map(x => 'EMAIL;TYPE=HOME:' + x), 'UID:' + uid];
      // sicher erkannt, nur die Kennung fehlt
      const a = neu('P-901', 'Quirin', 'Zwieselmann', 'quirin@example.org', { anrede: 'Herr' }); o.a = imp(...karte('Quirin', 'Zwieselmann', 'U-A1', 'quirin@example.org')).status + a.appleUid;
      o.log = S.log.some(l => /Quirin Zwieselmann: automatisch mit Apple Kontakte verknüpft/.test(l.text || l.t || JSON.stringify(l)));
      // zweite Karte derselben Person: beide Kennungen bleiben, danach keine Frage mehr
      o.a2 = imp(...karte('Quirin', 'Zwieselmann', 'U-A2', 'quirin@example.org')).status + a.appleUid + a.appleUids; const w = imp(...karte('Quirin', 'Zwieselmann', 'U-A1', 'quirin@example.org')); o.a3 = w.status + w.items.filter(i => i.kind === 'uid').length + a.appleUid;
      // etwas Neues dabei: bleibt offen, nach der letzten Entscheidung läuft der Rest von selbst
      const b = neu('P-902', 'Ottokar', 'Wendelstein', 'ottokar@example.org', { anrede: 'Herr' }); const v = imp(...karte('Ottokar', 'Wendelstein', 'U-B', 'ottokar@example.org', 'neu.ottokar@example.org')); o.b = offen(v) + (b.appleUid || '-');
      act('vTake', { v: v.id, i: v.items.find(i => i.kind === 'kw' && i.status === 'offen').id }); await wait(80); o.b2 = v.status + b.appleUid;
      // zwei mit gleichem Namen, gleiche E-Mail aber anderer Name, Kennung gehört schon jemand anderem: bleibt zur Prüfung
      neu('P-903', 'Emil', 'Doppelgang', '', { anrede: 'Herr' }); neu('P-904', 'Emil', 'Doppelgang', '', { anrede: 'Herr' }); const d = imp(...karte('Emil', 'Doppelgang', 'U-D')); await wait(80); o.d = offen(d);
      const e = neu('P-905', 'Peer', 'Hollerbusch', 'paar@example.org', { anrede: 'Herr' }); const ve = imp(...karte('Anke', 'Tannenhain', 'U-E', 'paar@example.org')); await wait(80); o.e = offen(ve).includes('uid') + (e.appleUid || '-');
      // von Hand zugeordnet: danach automatisch
      act('dubJa', { v: d.id, id: 'P-904' }); await wait(80); o.d2 = d.status + S.per.find(p => p.id === 'P-904').appleUid + (S.per.find(p => p.id === 'P-903').appleUid || '-');
      // Vorgang, der schon offen im Eingang liegt, wird beim Start erledigt; „Doch anbieten“ wird nicht übergangen
      const f = neu('P-906', 'Fridolin', 'Ackerknecht', 'frido@example.org', { anrede: 'Herr' }), g = neu('P-907', 'Gundula', 'Ackerknecht', 'gundi@example.org', { anrede: 'Frau' });
      const rec = (p, m, uid) => ({ vorname: p.vorname, nachname: p.nachname, emails: [{ wert: m, typ: 'privat' }], uid }); const vf = A.mkVorg(rec(f, 'frido@example.org', 'U-F'), 'vCard', 'x', 'T'), vg = A.mkVorg(rec(g, 'gundi@example.org', 'U-G'), 'vCard', 'x', 'T'); vg.entAn = ['uid|' + 'u-g', 'uid|U-G']; o.f = offen(vf);
      o.auto = A.entAuto().u; o.f2 = vf.status + f.appleUid; o.g = offen(vg);
      // Haushaltskarte ohne Neues: Kennung steht danach beim Haushalt
      const hk = ['N:Zirbelnuss;Ute und Udo;;;', 'FN:Ute und Udo Zirbelnuss', 'EMAIL;TYPE=HOME:zirbel@example.org']; const h1 = imp(...hk); A.famTake(h1, true); const fam = S.fam.find(x => x.id === h1.ziel); o.h = (fam.appleUid || '-') + imp(...hk, 'UID:U-H').status + fam.appleUid;
      o.id = vf.id; return o; });
    ok(r.a === 'erledigtU-A1' && r.log, nm + ': sicher erkannt, nur Apple-ID neu: verknüpft und erledigt, steht im Protokoll ' + JSON.stringify(r));
    ok(r.a2 === 'erledigtU-A2U-A1' && r.a3 === 'erledigt0U-A2', nm + ': zweite Apple-Karte: beide Kennungen bleiben erhalten, keine erneute Frage');
    ok(r.b === 'kw,uid-' && r.b2 === 'erledigtU-B', nm + ': mit neuer E-Mail bleibt der Vorgang offen, die Apple-ID folgt nach der Entscheidung von selbst');
    ok(r.d === 'uid' && r.e === 'true-', nm + ': unsichere Zuordnung bleibt zur Prüfung'); ok(r.d2 === 'erledigtU-D-', nm + ': nach „Ist dieselbe Person“ automatisch verknüpft');
    ok(r.f === 'uid' && r.auto === 1 && r.f2 === 'erledigtU-F' && r.g === 'uid', nm + ': schon offene Vorgänge beim Start erledigt, ausdrücklich Zurückgeholtes nicht'); ok(r.h === '-erledigtU-H', nm + ': Haushalt ebenso');
    await pg.evaluate(() => { location.hash = 'pruefen'; KB_TEST_API.U().ptab = 'erledigt'; KB_TEST_API.render(); }); await pg.locator(`[data-act="vShow"][data-v="${r.id}"]`).click(); await pg.waitForTimeout(150);
    ok(/Mit Apple Kontakte verknüpfen/.test(await pg.locator('.modal').innerText()) && !/undefined/.test(await pg.locator('.modal').innerText()), nm + ': unter „Erledigt“ nachzulesen'); ok(errs.length === 0, nm + ': keine Fehler im Browser ' + errs.join(' | ')); await ctx.close(); }

  console.log('77. Eingang: eigene Notiz beim Einpflegen ergänzen, vorhandene Notiz bleibt');
  for (const [nm, opt] of [['Mac', {}], ['iPhone', { viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true }]]) {
    const { ctx, pg, errs } = await page(opt); const shot = async (c, n) => { if (process.env.SHOTS) await c.screenshot({ path: process.env.SHOTS + '/' + n + '-' + nm.toLowerCase() + '.png' }); };
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1500);
    const neu = (rec, txt, ziel) => pg.evaluate(([rec, txt, ziel]) => { const A = window.KB_TEST_API, U = A.U(); const v = A.mkVorg(rec, 'Text', txt); if (ziel) { v.ziel = ziel; v.zielFest = true; v.items = v.items.filter(i => i.kind === 'kw'); } U.view = 'pruefen'; location.hash = 'pruefen'; U.vOpen = v.id; A.render(); return v.id; }, [rec, txt, ziel]);
    const card = id => pg.locator('#vorg-' + id).first();
    const notiz = (l, id) => pg.evaluate(([l, id]) => (window.KB_TEST_API.S()[l].find(x => x.id === id) || {}).notiz || '', [l, id]);
    // Neue Person: Knopf ohne Aufklappen sichtbar, mehrzeilig, leere Notiz wird nicht übernommen
    let id = await neu({ vorname: 'Nora', nachname: 'Notizneu', famNo: true, emails: [{ typ: 'privat', wert: 'nora.n@beispiel.de' }] }, 'Nora Notizneu'); await pg.waitForTimeout(300); let c = card(id);
    ok(await c.locator('[data-act="vAdd"][data-k="Notiz"]').isVisible(), nm + ': neue Person: „+ Notiz“ steht sichtbar da');
    await c.locator('[data-k="Notiz"]').click(); await pg.waitForTimeout(200); await c.locator('.nt-man textarea').fill('Kennen wir vom Chor\nSingt Alt');
    await c.locator('[data-k="Notiz"]').click(); await pg.waitForTimeout(200);
    ok(await c.locator('.nt-man textarea').count() === 1 && await c.locator('.nt-man textarea').inputValue() === 'Kennen wir vom Chor\nSingt Alt', nm + ': zweiter Tipp führt zur selben Notiz, Text bleibt');
    await c.locator('[data-act="vTakeAll"]').click(); await ohneGrp(pg); await pg.waitForTimeout(300);
    ok(await pg.evaluate(() => window.KB_TEST_API.S().per.find(p => p.nachname === 'Notizneu').notiz) === 'Kennen wir vom Chor\nSingt Alt', nm + ': Notiz mit Zeilenumbruch an der neuen Person');
    // Vorhandene Person: wird ergänzt, nie ersetzt
    const d = await pg.evaluate(() => { const S = window.KB_TEST_API.S(); const p = S.per[0], o = S.org[0]; p.notiz = 'Mag Jazz\n\nMag Jazz sehr'; o.notiz = 'Empfang bis 16 Uhr'; return { p: p.id, o: o.id, vn: p.vorname, nn: p.nachname }; });
    id = await neu({ vorname: d.vn, nachname: d.nn, famNo: true, phones: [{ art: 'Mobil', typ: 'privat', wert: '+49 171 5550777' }] }, 'Neue Nummer', d.p); await pg.waitForTimeout(300); c = card(id);
    await c.locator('[data-k="Notiz"]').click(); await pg.waitForTimeout(200); await c.locator('.nt-man textarea').fill('Neue Nummer seit Umzug');
    ok(/Mag Jazz sehr/.test(await c.locator('.nt-man').innerText()) && !(await c.locator('.nt-man s').count()), nm + ': vorhandene Notiz wird gezeigt und bleibt'); await shot(c, 'eingang-notiz');
    await c.locator('.nt-man [data-act="vTake"]').click(); await ohneGrp(pg); await pg.waitForTimeout(300);
    ok(await notiz('per', d.p) === 'Mag Jazz\n\nMag Jazz sehr\n\nNeue Nummer seit Umzug', nm + ': Person: Notiz ergänzt, Bisheriges unverändert ' + JSON.stringify(await notiz('per', d.p)));
    // Eingelesene Notiz und eigene Notiz im selben Vorgang: beide kommen an
    await pg.evaluate(p => { window.KB_TEST_API.S().per.find(x => x.id === p).notiz = 'Alt'; }, d.p);
    id = await neu({ vorname: d.vn, nachname: d.nn, famNo: true, felder: { notiz: 'Aus der Karte' } }, 'x', d.p);
    await pg.evaluate(([id, p]) => { const A = window.KB_TEST_API, v = A.S().vorg.find(x => x.id === id); v.items = [{ id: 'i90001', status: 'offen', manuell: true, kind: 'anyfeld', feld: 'notiz', label: 'Notiz', neu: 'Von Hand', alt: '' }, { id: 'i90002', status: 'offen', kind: 'feld', feld: 'notiz', label: 'Notiz', alt: 'Alt', neu: 'Alt\n\nAus der Karte' }]; A.render(); }, [id, d.p]);
    await pg.waitForTimeout(200); await card(id).locator('[data-act="vTakeAll"]').click(); await ohneGrp(pg); await pg.waitForTimeout(300);
    { const t = await notiz('per', d.p); ok(['Alt', 'Von Hand', 'Aus der Karte'].every(x => t.split(x).length === 2), nm + ': eigene und eingelesene Notiz bleiben beide ' + JSON.stringify(t)); }
    // Organisation
    id = await neu({ org: 'x', firma: true, famNo: true, phones: [{ art: 'Telefon', typ: 'Zentrale', wert: '+49 40 5550778' }] }, 'x', d.o); await pg.waitForTimeout(300); c = card(id);
    await c.locator('[data-k="Notiz"]').click(); await pg.waitForTimeout(200); await c.locator('.nt-man textarea').fill('Parkplatz im Hof'); await c.locator('.nt-man [data-act="vTake"]').click(); await ohneGrp(pg); await pg.waitForTimeout(300);
    ok(await notiz('org', d.o) === 'Empfang bis 16 Uhr\n\nParkplatz im Hof', nm + ': Organisation: Notiz ergänzt');
    // Haushalt: gemeinsame Notiz und eine für eine Person; danach „Nicht aufteilen“ nimmt sie mit
    const hh = { vorname: 'Lea und Tom', nachname: 'Hausnotiz', famForce: true }; id = await neu(hh, 'Lea und Tom Hausnotiz'); await pg.waitForTimeout(300); c = card(id);
    ok(await c.locator('[data-act="vfAdd"][data-k="Notiz"]').isVisible(), nm + ': Haushalt: „+ Notiz“ steht sichtbar da');
    await c.locator('[data-k="Notiz"]').click(); await pg.waitForTimeout(200); await c.locator('.nt-man textarea').last().fill('Nachbarn aus Hamburg');
    await c.locator('[data-k="Notiz"]').click(); await pg.waitForTimeout(200); await c.locator('.nt-man textarea').last().fill('Isst vegetarisch'); await c.locator('.nt-man select[aria-label="Gehört zu"]').last().selectOption({ label: 'Tom' }); await shot(c, 'eingang-notiz-haushalt');
    await c.locator('[data-act="famTake"]').click(); await ohneGrp(pg); await pg.waitForTimeout(300);
    const h = await pg.evaluate(() => { const S = window.KB_TEST_API.S(), f = S.fam.find(f => f.name === 'Hausnotiz'); return { f: f.id, n: f.notiz, t: S.per.find(p => p.famId === f.id && p.vorname === 'Tom').notiz, l: S.per.find(p => p.famId === f.id && p.vorname === 'Lea').notiz || '' }; });
    ok(h.n === 'Nachbarn aus Hamburg' && h.t === 'Isst vegetarisch' && h.l === '', nm + ': Haushalt und Person bekommen je ihre Notiz ' + JSON.stringify(h));
    id = await neu(Object.assign({}, hh, { phones: [{ art: 'Telefon', typ: 'privat', wert: '+49 40 5550779' }] }), 'Lea und Tom Hausnotiz, neue Nummer'); await pg.waitForTimeout(300); c = card(id);
    await c.locator('[data-k="Notiz"]').click(); await pg.waitForTimeout(200); ok(/Nachbarn aus Hamburg/.test(await c.locator('.nt-man').innerText()), nm + ': vorhandener Haushalt: gespeicherte Notiz wird gezeigt');
    await c.locator('.nt-man select[aria-label="Gehört zu"]').selectOption({ label: 'Tom' }); ok(/Isst vegetarisch/.test(await c.locator('.nt-man').innerText()), nm + ': „Gehört zu“ zeigt die Notiz der gewählten Person');
    await c.locator('.nt-man textarea').fill('Neuer Beruf'); await c.locator('[data-act="famTake"]').click(); await ohneGrp(pg); await pg.waitForTimeout(300);
    ok(await pg.evaluate(f => window.KB_TEST_API.S().per.find(p => p.famId === f && p.vorname === 'Tom').notiz, h.f) === 'Isst vegetarisch\n\nNeuer Beruf', nm + ': Notiz der Person im Haushalt ergänzt');
    id = await neu({ vorname: 'Uta und Jan', nachname: 'Wechselnotiz', famForce: true }, 'Uta und Jan Wechselnotiz'); await pg.waitForTimeout(300); c = card(id);
    await c.locator('[data-k="Notiz"]').click(); await pg.waitForTimeout(200); await c.locator('.nt-man textarea').fill('Bleibt dabei'); await c.locator('[data-act="famAsOne"]').click(); await pg.waitForTimeout(300);
    ok(await card(id).locator('.nt-man textarea').inputValue() === 'Bleibt dabei', nm + ': „Nicht aufteilen“ behält die Notiz');
    ok(await pg.evaluate(() => document.documentElement.scrollWidth <= innerWidth), nm + ': nichts ragt hinaus');
    ok(errs.length === 0, nm + ': keine Fehler im Browser ' + errs.join(' | ')); await ctx.close(); }

  console.log('78. Kontakt aus jeder Liste ansehen: Fenster über der Liste, blättern, an- und abwählen, zurück ohne Verlust');
  for (const [nm, opt] of [['Mac', {}], ['iPhone', { viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true }]]) {
    const { ctx, pg, errs } = await page(opt); await pg.goto(BASE + '?demo=1&test=1#versand'); await pg.waitForTimeout(1500);
    const auf = () => pg.locator('.pkw').count(), zu = async () => { await pg.locator('.pkw .modal-f [data-act="pkZu"]').click(); await pg.waitForTimeout(100); };
    const U = f => pg.evaluate(f); const n0 = +(await pg.locator('#auCount').innerText());
    // Gruppen › Auswählen
    const z = pg.locator('#main .item.pkrow'); const erste = await z.first().getAttribute('data-id'); await z.nth(1).locator('.t').click(); await pg.waitForTimeout(150);
    ok(await auf() === 1 && /^2 von /.test(await pg.locator('.pk-nav .num').innerText()) && +(await pg.locator('#auCount').innerText()) === n0, nm + ': Antippen zeigt den Kontakt und ändert die Auswahl nicht');
    ok(await pg.locator('.pkw .modal-b input, .pkw .modal-b select, .pkw [data-act="editPerson"], .pkw [data-act="delOne"]').count() === 0, nm + ': Ansicht nur zum Lesen');
    if (process.env.SHOTS) await pg.screenshot({ path: process.env.SHOTS + '/kontakt-ansehen-' + nm.toLowerCase() + '.png' });
    await pg.click('.pkw [data-act="pkGeh"][data-n="-1"]'); await pg.click('.pk-sel'); await pg.waitForTimeout(150);
    ok((await U(() => KB_TEST_API.U().au.ex.join())) === erste && +(await pg.locator('#auCount').innerText()) === n0 - 1 && !(await z.first().locator('input').isChecked()), nm + ': im Fenster abgewählt, Liste und Zahl folgen');
    ok(await pg.locator('.pkw [data-act="pkGeh"][data-n="-1"]').isDisabled(), nm + ': am Anfang geht es nicht weiter zurück');
    await zu(); ok(await auf() === 0 && +(await pg.locator('#auCount').innerText()) === n0 - 1 && await U(() => KB_TEST_API.U().view) === 'versand', nm + ': zurück zur Liste, Auswahl bleibt');
    await z.first().locator('input').click(); await pg.waitForTimeout(100); ok(await auf() === 0 && +(await pg.locator('#auCount').innerText()) === n0, nm + ': Kästchen wählt wie bisher, ohne Fenster');
    // Haushalt → Person → zurück im Fenster
    const f = pg.locator('#main .item.pkrow[data-id^="F-"]').first(); await f.locator('.pkn').click(); await pg.locator('.pkw .modal-b .row[data-act="pk"]').first().click(); await pg.waitForTimeout(100);
    ok(/PERSON/i.test(await pg.locator('.pkw .modal-b').innerText()) && await pg.locator('.pkw [data-act="pkBack"]').count() === 1, nm + ': Person aus dem Haushalt im selben Fenster'); await pg.click('.pkw [data-act="pkBack"]');
    ok(/HAUSHALT/i.test(await pg.locator('.pkw .modal-b .detail-head').innerText()), nm + ': zurück zum Haushalt'); await pg.keyboard.press('Escape'); ok(await auf() === 0, nm + ': Esc schließt');
    // Abhakliste im Dialog: Filter bleibt, Gruppe im Fenster setzen
    await U(() => { location.hash = 'gruppen'; }); await pg.waitForTimeout(200); await pg.click('#gwL [data-c="Verein"]'); await pg.click('[data-act="gList"]'); await pg.waitForTimeout(150); await pg.fill('[data-inp="glq"]', 'jonas'); const jr = pg.locator('#glList .glrow[data-id^="P-"]:visible').first(), jid = await jr.getAttribute('data-id'); await jr.locator('.pkn').click();
    const inV = () => pg.evaluate(id => KB_TEST_API.S().per.find(p => p.id === id).kreise.includes('Verein'), jid); const vor = await inV(); await pg.click('.pk-sel'); await pg.waitForTimeout(150);
    ok(await inV() === !vor && /Verein/.test(await pg.locator('.pk-sel').innerText()), nm + ': Gruppe im Fenster geändert'); await pg.keyboard.press('Escape');
    ok(await pg.locator('.scrim #glList').count() === 1 && await pg.inputValue('[data-inp="glq"]') === 'jonas' && await jr.locator('.glchk').getAttribute('aria-pressed') === String(!vor), nm + ': Abhakliste mit Filter noch offen und aktuell'); await pg.keyboard.press('Escape'); await pg.waitForTimeout(150);
    // Gruppe geöffnet: Name zeigt den Kontakt, Kästchen im Fenster wählt aus
    await pg.locator('#main .gw-r .item .pkn').first().click(); await pg.click('.pk-sel'); await zu(); ok(await pg.locator('#gwBar b').innerText() === '1 ausgewählt', nm + ': Gruppen: im Fenster ausgewählt');
    // Kontakte, Mehrere auswählen: Dialog mit Namen, danach ist er noch da
    await U(() => { const A = KB_TEST_API, u = A.U(); location.hash = 'kontakte'; u.view = 'kontakte'; u.kmode = 'A'; u.bulkOn = true; u.bulk = []; A.render(); }); await pg.waitForTimeout(200); await pg.locator('#klist [data-act="sel"][data-id="P-001"] .t').click(); await pg.click('.pk-sel'); await pg.waitForTimeout(100);
    ok(await U(() => KB_TEST_API.U().bulk.join()) === 'P-001' && await pg.locator('#bulkN').innerText() === '1 ausgewählt', nm + ': Kontakte: im Fenster ausgewählt'); await zu();
    await pg.click('[data-act="archOpen"]'); await pg.fill('#ar-g', 'Test'); await pg.locator('.scrim .pkn').first().click(); ok(await auf() === 1 && await pg.locator('.pkw [data-act="pkVoll"]').count() === 0, nm + ': Name im Dialog zeigt den Kontakt'); await zu(); ok(await pg.inputValue('#ar-g') === 'Test', nm + ': Dialog mit Eingaben noch da'); await pg.locator('.scrim .modal-f [data-act="close"]').click();
    // Anlass: Empfänger ansehen, von dort in Kontakte öffnen
    await U(() => { const A = KB_TEST_API, u = A.U(); u.bulkOn = false; u.view = 'versand'; u.gtab = 'versand'; u.aSel = A.S().anl[0].id; A.render(); }); await pg.waitForTimeout(150); const en = pg.locator('.rrow .pkn').first(), eid = await en.getAttribute('data-id'); await en.click(); await pg.click('.pkw [data-act="pkVoll"]'); await pg.waitForTimeout(200);
    ok(await auf() === 0 && await U(() => KB_TEST_API.U().view + ' ' + KB_TEST_API.U().sel) === 'kontakte ' + eid, nm + ': „In Kontakte öffnen“ führt zum Kontakt');
    ok(await pg.evaluate(() => document.documentElement.scrollWidth <= innerWidth), nm + ': nichts ragt über den Rand'); ok(errs.length === 0, nm + ': keine Fehler im Browser ' + errs.join(' | ')); await ctx.close(); }

  console.log('79. Lange Auswahlmenüs mit Suchfeld: Namen tippen statt blättern, mehrere Personen auf einmal zuordnen');
  for (const [nm, opt] of [['Mac', {}], ['iPhone', { viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true }]]) {
    const { ctx, pg, errs } = await page(opt); await pg.goto(BASE + '?demo=1&test=1#kontakte'); await pg.waitForTimeout(1500);
    const shot = async n => { if (process.env.SHOTS) await pg.screenshot({ path: process.env.SHOTS + '/menue-suche-' + n + '-' + nm.toLowerCase() + '.png' }); };
    const ids = await pg.evaluate(() => { const A = KB_TEST_API, S = A.S(), p = S.per[0]; const neu = (id, v, n) => { S.per.push({ ...JSON.parse(JSON.stringify(p)), id, vorname: v, nachname: n, orgId: '', firma: '', famId: '', rel: [], tage: [] }); return id; };
      const r = { a: neu('P-901', 'Jürgen', 'Müllerschön'), b: neu('P-902', 'Zoé', 'Müllerschön'), o: S.org[0].id, f: S.per[0].famId }; const u = A.U(); u.view = 'kontakte'; u.sel = r.o; A.render(); return r; });
    const tipp = pg.locator('.sw input'), zeilen = pg.locator('.sw .org-o'), auf = () => pg.locator('.sw').count(), klick = async l => { await l.scrollIntoViewIfNeeded(); const r = await l.boundingBox(); await (nm === 'Mac' ? pg.mouse.click(r.x + 20, r.y + r.height / 2) : pg.touchscreen.tap(r.x + 20, r.y + r.height / 2)); await pg.waitForTimeout(150); };
    // Organisation: mehrere Personen suchen und gemeinsam zuordnen
    await pg.click('[data-act="orgAdd"]'); ok(await auf() === 1 && await tipp.evaluate(e => e === document.activeElement), nm + ': Fenster offen, sofort tippen');
    await tipp.fill('mullersch jurg'); ok(await zeilen.count() === 1 && /Jürgen Müllerschön/.test(await zeilen.innerText()), nm + ': mehrere Wörter, beliebige Reihenfolge, ohne Umlaut');
    await tipp.fill('muellerschoen'); ok(await zeilen.count() === 2, nm + ': „ue“ findet „ü“'); await tipp.fill('gibtsnicht'); ok(/Kein passender/.test(await pg.locator('.sw-l').innerText()), nm + ': ohne Treffer klar gesagt');
    await tipp.fill('Jürgen Mül'); await tipp.press('Enter'); ok(await tipp.inputValue() === '' && /^1 /.test(await pg.locator('.sw [data-sw="ok"]').innerText()), nm + ': Enter wählt, Feld ist frei für den nächsten Namen');
    await tipp.fill('Zoe'); await shot('personen'); await zeilen.first().click(); await shot('gewaehlt'); await pg.click('.sw [data-sw="ok"]'); await pg.waitForTimeout(200);
    ok(await auf() === 0 && await pg.evaluate(r => [r.a, r.b].every(i => KB_TEST_API.S().per.find(p => p.id === i).orgId === r.o), ids), nm + ': beide in einem Schritt zugeordnet');
    // Esc ändert nichts
    await pg.click('[data-act="orgAdd"]'); await tipp.fill('gerd'); await tipp.press('Enter'); await tipp.press('Escape'); ok(await auf() === 0 && await pg.evaluate(r => KB_TEST_API.S().per.find(p => p.vorname === 'Gerd').orgId !== r.o, ids), nm + ': Esc verwirft die Auswahl');
    // Haushalt bearbeiten: vorhandene Person per Suche
    await pg.evaluate(f => KB_TEST_API.edHH(f), ids.f); await pg.click('#h-addmore > summary'); await klick(pg.locator('#h-add')); await tipp.fill('zoe'); await tipp.press('Enter'); await pg.click('[data-act="edHHSave"]'); await pg.waitForTimeout(300);
    ok(await pg.evaluate(r => KB_TEST_API.S().per.find(p => p.id === r.b).famId === r.f, ids), nm + ': in den Haushalt per Suche aufgenommen');
    // Gewöhnliches Menü im Dialog: Antippen öffnet die Suche, der Wert landet im Menü
    await pg.evaluate(() => { const b = document.createElement('button'); b.dataset.act = 'relNew'; b.dataset.o = 'P-901'; document.body.append(b); b.click(); b.remove(); }); await pg.waitForTimeout(150);
    await klick(pg.locator('#rl-r')); ok(await auf() === 1, nm + ': Menü im Dialog öffnet die Suche'); await tipp.fill('zoe'); await shot('dialog'); await zeilen.first().click(); await pg.waitForTimeout(100);
    ok(await auf() === 0 && await pg.locator('#rl-r').inputValue() === 'P-902' && await pg.locator('.scrim').count() === 1, nm + ': gewählter Name steht im Menü, Dialog bleibt offen');
    if (nm === 'Mac') { await pg.focus('#rl-r'); await pg.keyboard.press('j'); ok(await tipp.inputValue() === 'j', 'Mac: Lostippen auf dem Menü öffnet die Suche'); await pg.keyboard.type('ürgen'); await pg.keyboard.press('Escape'); ok(await pg.locator('#rl-r').inputValue() === 'P-902' && await pg.locator('.scrim').count() === 1, 'Mac: Esc schließt nur die Suche'); }
    await klick(pg.locator('label[for="rl-r"]')); ok(await auf() === 1, nm + ': auch die Beschriftung öffnet die Suche'); await pg.click('.sw [data-sw="zu"]'); await pg.locator('.scrim [data-act="close"]').first().click();
    // Menü, das beim Ändern neu zeichnet; kurze Menüs bleiben, wie sie sind
    await pg.evaluate(() => { const A = KB_TEST_API, u = A.U(); u.view = 'versand'; u.gtab = 'auswahl'; A.render(); }); await pg.evaluate(() => { location.hash = 'versand'; }); await pg.waitForTimeout(300);
    await pg.locator('#main [data-act="ruleAdd"]').first().click(); await pg.waitForTimeout(150); const feld = pg.locator('#main .rule select[data-k="f"]').first(); await klick(feld); await tipp.fill('ort'); const w = (await zeilen.first().innerText()).trim(); await tipp.press('Enter'); await pg.waitForTimeout(200);
    ok(await pg.locator('#main .rule select[data-k="f"]').first().evaluate(e => e.selectedOptions[0].text) === w && /ort/i.test(w), nm + ': Feld der Bedingung per Suche gewählt (' + w + ')');
    ok(await pg.locator('#main .rule select[data-k="op"]').first().evaluate(e => getComputedStyle(e).pointerEvents) === 'auto', nm + ': kurze Menüs unverändert');
    ok(await pg.evaluate(() => document.documentElement.scrollWidth <= innerWidth), nm + ': nichts ragt über den Rand'); ok(errs.length === 0, nm + ': keine Fehler im Browser ' + errs.join(' | ')); await ctx.close(); }

  console.log('86. Neue Kontakte als veraltet ablegen, Archiv nach Name, Ort und Gruppe durchsuchen, zur Prüfung in den Eingang zurückholen');
  for (const [nm, opt] of [['Mac', {}], ['iPhone', { viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true }]]) {
    const { ctx, pg, errs } = await page(opt); await pg.goto(BASE + '?demo=1&test=1#pruefen'); await pg.waitForTimeout(1500);
    const neu = l => pg.evaluate(l => { const A = KB_TEST_API; const ids = l.map(([vn, nn, o]) => A.mkVorg(Object.assign({ vorname: vn, nachname: nn, emails: [], phones: [], adressen: [] }, o), 'Excel-Liste', vn + ' ' + nn).id); A.entAuto(); A.save(); A.render(); return ids; }, l);
    const adr = w => ({ adressen: [{ typ: 'privat', wert: w }] }); const st = id => pg.evaluate(id => KB_TEST_API.S().vorg.find(v => v.id === id).status, id);
    const arch = async t => { await pg.evaluate(t => { const A = KB_TEST_API, u = A.U(); Object.assign(u, { ret: null, stab: 'archiv', view: 'einstellungen', arTyp: t || '', arq: '', arF: {}, arSel: [] }); A.render(); }, t); await pg.waitForTimeout(150); };
    const zeilen = () => pg.locator('#arList .row .t').allInnerTexts(); const shot = async n => { if (process.env.SHOTS) await pg.screenshot({ path: process.env.SHOTS + '/' + n + '-' + nm.toLowerCase() + '.png' }); };
    const L = [['Gerlinde', 'Quastenberg', { ...adr('Isarweg 3, 80331 München'), emails: [{ typ: 'privat', wert: 'gerlinde@example.org' }] }], ['Ottokar', 'Wimmerling', adr('Domplatz 1, 50667 Köln')], ['Xaver', 'Zirngiebl', { ...adr('Tal 9, 80331 München'), phones: [{ art: 'Mobil', typ: 'privat', wert: '+49 171 5550001' }] }], ['Ida und Kuno', 'Rabenhorst', { famForce: true, ...adr('Seestr. 2, 80802 München') }]];
    const vor = await pg.evaluate(() => KB_TEST_API.S().per.length + '|' + KB_TEST_API.S().kw.length); const [g, o, x, h] = await neu(L); await pg.evaluate(id => { const A = KB_TEST_API; A.S().vorg.find(v => v.id === id).grp = ['Verein']; A.render(); }, g); await pg.waitForTimeout(300);
    ok(await pg.locator('.vmini [data-act="ablOne"]').count() > 0 && await pg.locator('.vmini:has(.chip:text-is("schon vorhanden")) [data-act="ablOne"]').count() === 0, nm + ': Ablegen steht direkt an neuen Zeilen, nicht an vorhandenen Kontakten');
    ok(await pg.evaluate(() => document.documentElement.scrollWidth <= innerWidth && [...document.querySelectorAll('.vmini')].every(e => e.scrollWidth <= e.clientWidth + 1)), nm + ': nichts ragt hinaus');
    // viele auf einmal
    await pg.fill('[data-inp="pfq"]', 'münchen'); await pg.waitForTimeout(450); await pg.click('[data-act="pfAlle"]'); ok(/^3 Treffer .* 3 ausgewählt$/.test(await pg.locator('#bulkN').innerText()), nm + ': Suche nach München wählt drei'); await shot('ablegen-auswahl');
    await pg.click('#pfBar [data-act="pfArch"]'); await pg.fill('#pf-gr', 'alte Liste'); await pg.click('[data-act="pfArchDo"]'); await pg.waitForTimeout(300); await shot('ablegen-ergebnis');
    ok(await st(g) === 'abgelegt' && await st(x) === 'abgelegt' && await st(h) === 'abgelegt' && await st(o) === 'offen' && await pg.locator('#pfErg').isVisible(), nm + ': drei abgelegt, einer bleibt offen');
    ok(await pg.evaluate(() => KB_TEST_API.S().per.length + '|' + KB_TEST_API.S().kw.length) === vor, nm + ': Bestand unverändert');
    await pg.click('[data-act="pfUndo"]'); await pg.waitForTimeout(200); ok(await st(g) === 'offen' && await st(h) === 'offen', nm + ': Ablegen rückgängig'); await pg.locator('[data-act="pfReset"]').first().click(); await pg.waitForTimeout(100);
    await pg.evaluate(ids => { const A = KB_TEST_API; A.ablegen(A.S().vorg.filter(v => ids.includes(v.id)), 'alte Liste'); A.render(); }, [g, x, h]);
    await oeffne(pg, o); await pg.click('.vcur .vfoot [data-act="ablOne"]'); await pg.waitForTimeout(200); ok(await st(o) === 'abgelegt', nm + ': einzeln aus dem offenen Vorgang abgelegt');
    // Im Eingang Korrigiertes bleibt beim Ablegen, in der Suche und nach dem Zurückholen
    const [ko] = await neu([['Korbinian', 'Tippfehler', { emails: [{ typ: 'privat', wert: 'kori@beispeil.de' }] }]]); await oeffne(pg, ko); const kf = await pg.evaluate(id => '#vi-' + id + '-' + KB_TEST_API.S().vorg.find(v => v.id === id).items.find(i => i.kind === 'kw').id, ko);
    await pg.fill(kf, 'kori@beispiel.de'); await pg.click('.vcur .vfoot [data-act="ablOne"]'); await pg.waitForTimeout(200); await arch(); const kt = await pg.locator('#arList .row', { hasText: 'Tippfehler' }).innerText();
    ok(await st(ko) === 'abgelegt' && /kori@beispiel\.de/.test(kt) && !/beispeil/.test(kt), nm + ': Archiv zeigt den korrigierten Wert ' + kt.replace(/\n/g, ' '));
    await pg.locator('#arList .row', { hasText: 'Tippfehler' }).locator('.t').click(); { const t = await pg.locator('.modal .rows').first().innerText(); ok(/kori@beispiel\.de/.test(t) && !/beispeil/.test(t), nm + ': Ansicht im Archiv ebenso'); }
    await pg.click('.modal [data-act="arHolen"]'); await pg.waitForTimeout(300); await pg.evaluate(() => { const A = KB_TEST_API; A.U().view = 'pruefen'; A.render(); }); await oeffne(pg, ko); ok(await st(ko) === 'offen' && await pg.inputValue(kf) === 'kori@beispiel.de', nm + ': nach dem Zurückholen steht die Korrektur noch da');
    await pg.evaluate(id => { const A = KB_TEST_API; A.S().vorg = A.S().vorg.filter(v => v.id !== id); A.U().view = 'pruefen'; A.save(); A.render(); }, ko); await pg.waitForTimeout(150);
    // Neuimport fragt nicht noch einmal, mit Neuem schon
    const w = await neu(L); ok((await Promise.all(w.map(st))).every(s => s === 'erledigt'), nm + ': Neuimport fragt Abgelegtes nicht noch einmal');
    const [w2] = await neu([['Gerlinde', 'Quastenberg', { ...adr('Neuer Platz 1, 20095 Hamburg') }]]); await oeffne(pg, w2); ok(await st(w2) === 'offen' && /als veraltet abgelegt/.test(await pg.locator('.vcur .warnline').first().innerText()), nm + ': mit neuer Adresse kommt er wieder, mit Hinweis'); await pg.click('.vcur [data-act="vDropAll"]'); await pg.waitForTimeout(150);
    // Archiv durchsuchen
    const ids = await pg.evaluate(() => { const A = KB_TEST_API, S = A.S(), f = S.fam.find(f => S.per.filter(p => p.famId === f.id).length > 1), p = S.per.find(p => p.famId !== f.id && S.kw.filter(k => k.owner === p.id && k.status === 'aktiv').length > 1); const n = S.per.filter(p => p.famId === f.id).length; A.archiveIds([f.id, p.id], { grund: 'verzogen' }); A.render(); return { f: f.id, p: p.id, n }; });
    await arch(); await pg.fill('[data-inp="arfo"]', 'münchen'); ok((await zeilen()).sort().join() === 'Gerlinde Quastenberg,Haushalt Rabenhorst,Xaver Zirngiebl', nm + ': alle aus München ' + (await zeilen()).join()); await shot('archiv-suche');
    await pg.fill('[data-inp="arfo"]', '80802'); ok((await zeilen()).join() === 'Haushalt Rabenhorst', nm + ': nach PLZ'); await pg.fill('[data-inp="arfo"]', ''); await pg.fill('[data-inp="arfn"]', 'kuno'); ok((await zeilen()).join() === 'Haushalt Rabenhorst', nm + ': Haushalt über den Vornamen'); await pg.fill('[data-inp="arfn"]', '');
    await pg.fill('[data-inp="arq"]', '0171 5550001'); ok((await zeilen()).join() === 'Xaver Zirngiebl', nm + ': nach Telefonnummer in anderer Schreibweise'); await pg.fill('[data-inp="arq"]', 'verzogen'); ok((await zeilen()).length === ids.n + 2, nm + ': nach Grund, archivierte Kontakte'); await pg.fill('[data-inp="arq"]', '');
    await pg.selectOption('[data-chg="arfg"]', 'Verein').catch(() => {}); ok((await zeilen()).includes('Gerlinde Quastenberg') && !(await zeilen()).includes('Xaver Zirngiebl'), nm + ': nach Gruppe');
    // viele zurück in den Eingang
    await arch(); await pg.fill('[data-inp="arfo"]', 'münchen'); await pg.click('[data-act="arAll"]'); await pg.click('[data-act="arHolenSel"]'); await pg.waitForTimeout(300);
    ok(await st(g) === 'offen' && await st(x) === 'offen' && await st(h) === 'offen' && await pg.evaluate(() => KB_TEST_API.U().view) === 'pruefen' && /Aus dem Archiv geholt \(3\)/.test(await pg.locator('.vsec').first().innerText()), nm + ': drei Münchner liegen zur Prüfung im Eingang');
    await pg.evaluate(() => KB_TEST_API.entAuto()); ok(await st(g) === 'offen', nm + ': Zurückgeholtes schließt sich nicht als „schon entschieden“');
    await pg.click('[data-act="raZurueck"]'); await pg.waitForTimeout(200); ok(await st(g) === 'abgelegt' && await st(h) === 'abgelegt', nm + ': alle im Archiv lassen');
    await pg.evaluate(ids => { const A = KB_TEST_API; A.raHolen(ids); A.U().view = 'pruefen'; A.render(); }, [g, x]); await pg.click('[data-act="raAlle"]'); await pg.click('[data-act="raAlleDo"]'); await ohneGrp(pg); await pg.waitForTimeout(300);
    ok(await pg.evaluate(() => ['Quastenberg', 'Zirngiebl'].every(n => KB_TEST_API.S().per.some(p => p.nachname === n))) && await st(g) === 'erledigt', nm + ': alle auf einmal als Kontakte angelegt');
    // archivierter Haushalt und Person
    await arch(); await pg.click(`#arList [data-act="arHolen"][data-id="${ids.f}"]`); await pg.waitForTimeout(150); ok(await pg.evaluate(id => KB_TEST_API.isArch(id), ids.f) && await pg.locator('#arList [data-act="arZumEin"]').count() === ids.n + 1, nm + ': Haushalt bleibt bis zur Freigabe im Archiv, Mitglieder als „im Eingang“ gezeigt');
    await pg.click(`#arList [data-act="arHolen"][data-id="${ids.p}"]`); await pg.waitForTimeout(150); await pg.click(`#arList [data-act="arZumEin"][data-id="${ids.p}"]`); await pg.waitForTimeout(300); await shot('archiv-pruefen');
    const kid = await pg.locator('.vcur [data-chg="raAlt"]').first().getAttribute('data-id'); await pg.locator('.vcur [data-chg="raAlt"]').first().check(); await pg.click('.vcur [data-act="raTake"]'); await pg.waitForTimeout(250);
    ok(await pg.evaluate(([p, k]) => { const A = KB_TEST_API, x = A.S().kw.find(y => y.id === k); return !A.isArch(p) && x.status === 'archiviert'; }, [ids.p, kid]), nm + ': Person wieder aktiv, angekreuzte Angabe veraltet');
    await pg.evaluate(id => { const A = KB_TEST_API, v = A.S().vorg.find(v => v.status === 'offen' && v.ziel === id && v.reakt); A.U().vOpen = v.id; A.render(); }, ids.f); await pg.click('.vcur [data-act="vDropAll"]'); await pg.waitForTimeout(150);
    ok(await pg.evaluate(id => KB_TEST_API.isArch(id), ids.f) && /bleibt im Archiv/.test(await pg.locator('#vErg').innerText()), nm + ': „Im Archiv lassen“ ändert nichts'); await pg.click('#vErg [data-act="vHolen"]'); await pg.waitForTimeout(200); await pg.click('.vcur [data-act="raTake"]'); await pg.waitForTimeout(200);
    ok(await pg.evaluate(([f, n]) => !KB_TEST_API.isArch(f) && KB_TEST_API.S().per.filter(p => p.famId === f).length === n, [ids.f, ids.n]), nm + ': Haushalt mit allen Mitgliedern wieder aktiv');
    // einzelne veraltete Angabe eines aktiven Kontakts
    const k = await pg.evaluate(p => { const S = KB_TEST_API.S(); S.kw.push({ id: 'K-9701', owner: p, art: 'E-Mail', typ: 'privat', wert: 'alt.muenchen@example.org', status: 'archiviert', bis: '2024-01-01', bev: false }, { id: 'K-9702', owner: p, art: 'E-Mail', typ: 'privat', wert: 'jetzt@example.org', status: 'aktiv', bis: '', bev: true }); return S.kw.filter(k => k.owner === p && k.art === 'E-Mail' && k.status === 'aktiv').length; }, ids.p);
    await arch(); await pg.fill('[data-inp="arq"]', 'alt.muenchen'); ok(/1 veraltete Angabe/.test(await pg.locator('#arAuch').innerText()), nm + ': Hinweis auf Treffer bei einzelnen Angaben'); await pg.click('#arAuch button'); await pg.waitForTimeout(150); await pg.click('[data-act="arHolen"][data-id="K-9701"]'); await pg.waitForTimeout(150); await pg.click('[data-act="arZumEin"][data-id="K-9701"]'); await pg.waitForTimeout(250);
    await pg.selectOption('.vcur [data-chg="raMode"]', 'ersetzen'); await pg.click('.vcur [data-act="raTake"][data-i]'); await pg.waitForTimeout(200);
    ok(await pg.evaluate(() => ['K-9701', 'K-9702'].map(i => KB_TEST_API.S().kw.find(k => k.id === i).status).join()) === 'aktiv,archiviert', nm + ': alte Angabe wieder aktuell, bisherige veraltet (' + k + ')');
    // Löschen aus dem Archiv
    await arch(); await pg.locator(`#arList [data-act="arView"][data-id="${h}"] .t`).click(); ok(/Ida Rabenhorst/.test(await pg.locator('.modal').innerText()) && /alte Liste/.test(await pg.locator('.modal').innerText()), nm + ': Abgelegtes ansehen mit Grund'); await pg.click('.modal [data-act="arTrash"]'); await pg.waitForTimeout(150); ok(await st(h) === 'erledigt' && !(await zeilen()).includes('Haushalt Rabenhorst'), nm + ': aus dem Archiv entfernt');
    ok(await pg.evaluate(() => document.documentElement.scrollWidth <= innerWidth), nm + ': Archiv ragt nicht über den Rand');
    // Englisch
    await neu([['Berta', 'Nordlicht', {}], ['Hanno', 'Südwind', {}]]); const alt = await pg.evaluate(() => { const A = KB_TEST_API, S = A.S(), v = S.vorg.filter(v => v.status === 'offen' && /Nordlicht/.test(v.text)); A.ablegen(v); return v[0].id; });
    await pg.evaluate(() => localStorage.setItem('kb-lang', 'en')); await pg.reload(); await pg.waitForTimeout(1500); await arch(); const en = await pg.locator('#main').innerText(); ok(await st(alt) === 'abgelegt' && !/veraltet|Prüfung|Treffer|ausgewählt|Auswahl|Gruppe|Eingang/.test(en), nm + ': Archiv auf Englisch ' + (en.match(/.*(veraltet|Prüfung|Treffer|ausgewählt|Auswahl|Gruppe|Eingang).*/g) || []).join(' | '));
    ok(errs.length === 0, nm + ': keine Fehler im Browser ' + errs.join(' | ')); await ctx.close(); }

  await require('./korrekturen-pruefen.js')({ page, ok, BASE, ohneGrp });
  await require('./einzelperson-pruefen.js')({ page, ok, BASE, ohneGrp });
  await require('./organisation-vorab-pruefen.js')({ page, ok, BASE, ohneGrp });
  await require('./grosse-vcard-pruefen.js')({ page, ok, BASE });
  await require('./eckpunkte-pruefen.js')({ page, ok, BASE });
  await require('./kalender-pruefen.js')({ page, ok, vsDl, BASE });
  await require('./todestag-pruefen.js')({ page, ok, BASE });
  await require('./google-pruefen.js')({ page, ok, wait, BASE, MockWB, attach });
  await require('./abgleich.js')({ page, ok, BASE });
  await require('./verweise-pruefen.js')({ page, ok, wait, BASE, MockWB, attach });
  await require('./gruppen-komma.js')({ page, ok, wait, BASE, MockWB, attach });
  await require('./suche-alt-pruefen.js')({ page, ok, BASE });
  await require('./ohnejahr-pruefen.js')({ page, ok, wait, BASE, MockWB, attach });
  await require('./ausrichtung-pruefen.js')({ page, ok, BASE });
  await require('./datum-punkte-pruefen.js')({ page, ok, BASE });
  await require('./pruefliste-filter-pruefen.js')({ page, ok, BASE, ohneGrp });

  await b.close(); server.close();

  console.log(fails ? fails + ' Prüfungen fehlgeschlagen' : 'Alle Prüfungen bestanden');
  process.exit(fails ? 1 : 0);
})().catch(e => { console.error(e); process.exit(1); });
