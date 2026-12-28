/* Mappe in Google Drive: Anmeldung, Laden, Speichern, mehrere Geräte, Sicherung und Umzug in beide Richtungen.
 * Teil von run.js; einzeln: node google-pruefen.js */
const { MockGoogle, attachGoogle } = require('./mockgoogle.js');
module.exports = async ({ page, ok, wait, BASE, MockWB, attach }) => {
  const fs = require('fs'), alleReqs = [];
  const idle = async pg => { for (let i = 0; i < 60; i++) { await wait(300); const s = await pg.evaluate(() => ({ p: KB_STORE.pending, b: !!KB_STORE.busy })).catch(() => ({ p: 1 })); if (!s.p && !s.b && i > 4) return; } };
  const geraet = async (g, conn, wb, opts) => { const x = await page(opts); if (wb) await attach(x.pg, wb); await attachGoogle(x.pg, g);
    await x.pg.addInitScript(c => { window.KB_TEST_TOKEN = 't'; if (!localStorage.getItem('test-da')) { localStorage.setItem('test-da', '1'); localStorage.setItem('kb-google-zugang', JSON.stringify({ clientId: 'test-client' })); if (c) localStorage.setItem('kb-mappe-v2', JSON.stringify(c)); } }, conn || null); return x; };
  const bereit = (pg, art) => pg.waitForFunction(a => window.KB_STORE && KB_STORE.mode === 'graph' && window.KB_TEST_API && (!a || (KB_STORE.google ? 'google' : 'onedrive') === a), art, { timeout: 30000 });
  const bild = async (pg, n) => { if (process.env.SHOTS) await pg.screenshot({ path: process.env.SHOTS + '/' + n + '.png' }); };
  const konten = async pg => { await pg.evaluate(() => { location.hash = 'einstellungen'; }); await pg.waitForTimeout(300); await pg.click('[data-act="stab"][data-t="konten"]'); await pg.waitForTimeout(200); };

  console.log('G1. Mappe in Google Drive: anmelden, anlegen, speichern (ohne Microsoft)');
  { const g = new MockGoogle(); const { ctx, pg, errs, outside } = await geraet(g, null, null, { acceptDownloads: true });
    await pg.addInitScript(() => { window.KB_TEST_TOKEN = ''; }); // wirklich ohne Microsoft-Anmeldung
    await pg.goto(BASE + '?test=1'); await pg.waitForTimeout(1200); await bild(pg, 'google-anmelden-mac');
    await pg.click('#kbWelcome [data-act="kbGoogle"]'); await pg.waitForFunction(() => /noch keine Mappe/.test((document.getElementById('kbFund') || {}).textContent || ''), null, { timeout: 15000 });
    ok(g.logins[0].scope === 'https://www.googleapis.com/auth/drive.file' && g.logins[0].prompt === 'select_account', 'nur das Recht auf eigene Dateien wird angefragt');
    ok(!/access_token/.test(pg.url()), 'Zugang steht nicht mehr in der Adresse');
    await pg.click('[data-act="kbGoogleNeu"]'); await pg.waitForFunction(() => window.KB_STORE && KB_STORE.mode === 'graph', null, { timeout: 20000 });
    const f = g.mappen()[0]; ok(f && f.sheets.length === 12, 'neue Mappe mit allen Blättern: ' + f.sheets.length);
    ok(!f.sheets.some(s => s.title === 'Tabellenblatt1'), 'leeres Startblatt entfernt');
    ok(await pg.locator('#kbWelcome').count() === 0, 'App ist offen, Microsoft wird nicht gebraucht');
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | ')); ok(outside.length === 0, 'keine fremde Verbindung ' + outside.slice(0, 3).join(' '));
    alleReqs.push(...g.reqs); await ctx.close(); }

  console.log('G2. Umzug von OneDrive nach Google Drive');
  const g = new MockGoogle(), wb = new MockWB(); let gid;
  const conn = { driveId: 'D1', itemId: 'ITEM1', name: 'Kontaktbasis.xlsx', parentId: 'ROOT' };
  { const { ctx, pg, errs } = await geraet(g, conn, wb);
    await pg.goto(BASE); await bereit(pg); await pg.waitForTimeout(800);
    await pg.evaluate(() => { const S = KB_TEST_API.S(); for (let i = 1; i <= 450; i++) S.per.push({ id: 'P-' + i, famId: '', vorname: 'V' + i, nachname: 'N' + i, abteilung: i === 1 ? '0815' : '', kreise: ['Freunde'], status: 'aktiv', geburtstag: '1980-03-05', notiz: i === 7 ? 'Zeile 1\nZeile 2, „Zitat“ =1+1' : '' });
      S.kw.push({ id: 'K-1', owner: 'P-1', art: 'Telefon', typ: 'mobil', wert: '+49 351 1234567', status: 'aktiv' }, { id: 'K-2', owner: 'P-1', art: 'Adresse', typ: 'privat', wert: 'Weg 1, 01099 Dresden', status: 'aktiv' });
      S.fam.push({ id: 'F-1', name: 'Test', eltern: 'Eva', plz: '01099', ort: 'Dresden' }); S.kats = ['Familie', 'Freunde'];
      S.anl.push({ id: 'A-1', name: 'Weihnachten', art: 'Post', ebene: 'P', datum: '2026-12-01', status: 'fertig', von: '' }); S.teil.push({ a: 'A-1', id: 'P-1', typ: 'P', kanal: 'Post', datum: '2026-12-02', rueck: '', notiz: '' });
      S.bild.push({ id: 'P-1', bild: 'data:image/jpeg;base64,' + 'A'.repeat(9000) }); S.bakMac = '2026-12-01'; KB_STORE.schedule(S); });
    await idle(pg);
    // Eigene Spalte in Excel und zwei Verluste unterwegs, die die App selbst merken muss
    const tp = wb.tables.tblPersonen; tp.ncol++; wb.set(tp.sheet, tp.r0, tp.c0 + tp.ncol - 1, 'Eigene Spalte'); wb.set(tp.sheet, tp.r0 + 5, tp.c0 + tp.ncol - 1, 'bleibt'); wb.etag++;
    let weg = 0; g.verliere = (t, r) => t === 'Personen' && weg < 2 && /P-(33|34)$/.test(((r.values[0] || {}).userEnteredValue || {}).stringValue || '') && ++weg > 0;
    const vorher = JSON.stringify(Object.keys(wb.tables).map(n => wb.tableValues(wb.tables[n])));
    await konten(pg); await bild(pg, 'google-ablageort-mac'); await pg.click('[data-act="kbUmzug"]'); await pg.waitForTimeout(200); await bild(pg, 'google-umzug-mac');
    ok(await pg.locator('[data-act="kbUmzugLos"]').count() === 0, 'erst anmelden, dann umziehen');
    await pg.click('.modal-f [data-act="kbGoogle"]'); await pg.waitForSelector('[data-act="kbUmzugLos"]', { timeout: 20000 });
    ok(true, 'nach der Anmeldung geht es im selben Fenster weiter'); await idle(pg);
    const vor2 = JSON.stringify(Object.keys(wb.tables).filter(n => !/Nutzung|Protokoll|Einstell/.test(n)).map(n => wb.tableValues(wb.tables[n])));
    await pg.click('[data-act="kbUmzugLos"]'); await bereit(pg, 'google'); await pg.waitForTimeout(1500); await bild(pg, 'google-fertig-mac');
    const f = g.mappen()[0]; gid = f.id; const P = g.objs(f, 'tblPersonen');
    ok(P.length === 450 && new Set(P.map(p => p['Personen-ID'])).size === 450 && weg === 2, 'alle 450 Personen da, zwei unterwegs verlorene Zeilen selbst erkannt und nachgetragen: ' + P.length + '/' + weg);
    ok(/automatisch nachgetragen/.test(await pg.locator('body').innerText()), 'Meldung nennt das Nachtragen');
    ok(P.some(p => p['Eigene Spalte'] === 'bleibt'), 'eigene Spalten aus Excel kommen mit');
    const p7 = P.find(p => p['Personen-ID'] === 'P-7'), k = g.objs(f, 'tblKontaktwege'), p1 = P.find(p => p['Personen-ID'] === 'P-1');
    ok(p7.Notiz === 'Zeile 1\nZeile 2, „Zitat“ =1+1' && p7.Geburtstag === 29285, 'mehrzeilige Notiz und Geburtstag als echtes Datum');
    ok(k[0].Wert === '+49 351 1234567' && p1.Abteilung === '0815', 'Telefon mit + und Ziffern mit führender Null bleiben Text');
    ok(g.objs(f, 'tblA_A_1').length === 1 && g.objs(f, 'tblBilder')[0]['Bild (Miniatur)'].length > 9000, 'Anlassblatt und Bilder übertragen');
    ok(vor2 === JSON.stringify(Object.keys(wb.tables).filter(n => !/Nutzung|Protokoll|Einstell/.test(n)).map(n => wb.tableValues(wb.tables[n]))) && !wb.geloescht && vorher.length > 0, 'alte Mappe in OneDrive unverändert');
    ok(await pg.evaluate(() => { const S = KB_TEST_API.S(); return S.per.length === 450 && S.per[0].geburtstag === '1980-03-05' && S.teil.length === 1 && !S.bakMac; }), 'App arbeitet mit der neuen Mappe, Mac-Sicherung von OneDrive zählt nicht mehr');
    // Speichern: ändern, neu, löschen über verstreute Zeilen in wenigen Aufrufen
    await idle(pg); g.calls.length = 0;
    await pg.evaluate(() => { const S = KB_TEST_API.S(); S.per.forEach((p, i) => { if (i % 3 === 0) p.notiz = 'neu ' + i; }); S.per = S.per.filter((p, i) => i % 10 !== 1); S.per.push({ id: 'P-neu', famId: '', vorname: 'Neu', nachname: 'Test', kreise: [], status: 'aktiv', notiz: '' }); KB_STORE.schedule(S); }); await idle(pg);
    { const Q = g.objs(g.files[gid], 'tblPersonen'); ok(Q.length === 406 && Q.filter(p => /^neu /.test(p.Notiz)).length === await pg.evaluate(() => KB_TEST_API.S().per.filter(p => /^neu /.test(p.notiz)).length), '135 geänderte, 45 gelöschte, 1 neue Person gespeichert: ' + Q.length); }
    ok(g.calls.filter(c => /sheets|spreadsheets/.test(c)).length < 40, 'mit wenigen Aufrufen (Google erlaubt 60 je Minute): ' + g.calls.length);
    // Blatt umbenannt
    g.files[gid].sheets.find(s => s.title === 'Personen').title = 'Unsere Leute'; await pg.evaluate(() => { const S = KB_TEST_API.S(); S.per[0].notiz = 'nach Umbenennen'; KB_STORE.schedule(S); }); await idle(pg);
    ok(g.objs(g.files[gid], 'tblPersonen')[0].Notiz === 'nach Umbenennen', 'umbenanntes Blatt wird wiedergefunden');
    // Sicherung
    for (let i = 0; i < 3; i++) await pg.evaluate(() => KB_STORE.backup(2)); const sich = Object.values(g.files).filter(x => x.appProperties.abcKontakte === 'sicherung');
    ok(sich.filter(x => !x.trashed).length === 2 && sich.length >= 3 && g.mappen().length === 1, 'Sicherung im eigenen Ordner, nur die letzten bleiben, der Rest liegt im Papierkorb');
    await pg.evaluate(() => { location.hash = 'einstellungen'; }); await pg.click('[data-act="stab"][data-t="app"]'); await pg.waitForTimeout(300); ok(/Kopie außerhalb von Google Drive/.test(await pg.locator('#main').innerText()) && !/außerhalb von OneDrive/.test(await pg.locator('#main').innerText()), 'Sicherungstexte nennen Google Drive');
    await pg.click('[data-act="stab"][data-t="personen"]'); await pg.waitForTimeout(500); ok(/So steht es in Google Drive/.test(await pg.locator('#main').innerText()) && await pg.locator('#main [data-act="azShare"]').count() === 0, 'Zugriff wird bei Google geprüft, Auszug nur mit OneDrive');
    await konten(pg); await bild(pg, 'google-verbunden-mac');
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | ')); await ctx.close(); }

  console.log('G3. Zweites Gerät: Hinweis auf den Umzug, gleichzeitiges Arbeiten, Zugang läuft ab');
  { const A = await geraet(g, conn, wb, { viewport: { width: 390, height: 844 } }); await A.pg.goto(BASE); await bereit(A.pg); await A.pg.waitForSelector('#kbUmgezogen', { timeout: 10000 }); await bild(A.pg, 'google-hinweis-iphone');
    ok(/liegen jetzt in Google Drive/.test(await A.pg.locator('#kbUmgezogen').innerText()), 'altes Gerät erfährt vom Umzug'); await idle(A.pg);
    await A.pg.click('[data-act="kbUmstellen"]'); await bereit(A.pg, 'google'); ok(await A.pg.evaluate(() => KB_TEST_API.S().per.length) === 406, 'Umstellen öffnet dort die neue Mappe');
    const B = await geraet(g, null, wb); await B.pg.goto(BASE); await B.pg.evaluate(() => KB_STORE.googleLogin('mappe', true)); await B.pg.waitForSelector('#kbFund [data-act="kbNimm"]', { timeout: 15000 });
    ok(await B.pg.locator('#kbWelcome #kbFund [data-act="kbNimm"]').count() === 1 && /406 Personen/.test(await B.pg.locator('#kbFund').first().innerText()), 'neues Gerät findet die Mappe, Sicherungen stehen nicht zur Wahl');
    await B.pg.locator('#kbFund [data-act="kbNimm"]').first().click(); await bereit(B.pg, 'google'); await idle(A.pg); await idle(B.pg);
    // beide ändern dieselbe Person an verschiedenen Stellen
    const setze = (pg, feld, w) => pg.evaluate(([f, w]) => { const S = KB_TEST_API.S(); S.per[2][f] = w; KB_STORE.schedule(S); }, [feld, w]);
    await Promise.all([setze(A.pg, 'spitzname', 'Ali'), setze(B.pg, 'funktion', 'Chef')]); await idle(A.pg); await idle(B.pg);
    { const p = g.objs(g.files[gid], 'tblPersonen')[2]; ok(p.Rufname === 'Ali' && p.Funktion === 'Chef', 'gleichzeitig geändert: beides gilt ' + p.Rufname + '/' + p.Funktion); }
    await setze(A.pg, 'abteilung', 'Eins'); await idle(A.pg); await setze(B.pg, 'abteilung', 'Zwei'); await idle(B.pg); await B.pg.waitForTimeout(400);
    ok(await B.pg.locator('.modal [data-act="confPick"]').count() === 2 || g.objs(g.files[gid], 'tblPersonen')[2].Abteilung === 'Zwei', 'dasselbe Feld: Rückfrage oder vorher nachgeladen, nichts geht still verloren');
    await B.ctx.close();
    // Zugang abgelaufen: Änderung bleibt, Seite holt still einen neuen Zugang und speichert nach
    g.tokens.clear(); const n = g.logins.length; await A.pg.evaluate(() => { sessionStorage.removeItem('kb-google-still'); KB_STORE.eingabe = 0; }); await setze(A.pg, 'notiz', 'nach Ablauf').catch(() => {});
    await A.pg.waitForFunction(() => window.KB_GOOGLE && KB_GOOGLE.rueck && window.KB_STORE && KB_STORE.mode === 'graph' && window.KB_TEST_API, null, { timeout: 40000 }); await idle(A.pg);
    ok(g.logins.length === n + 1 && g.logins[n].prompt === 'none' && g.objs(g.files[gid], 'tblPersonen')[2].Notiz === 'nach Ablauf', 'Zugang still erneuert, offene Änderung danach gespeichert');
    // Google verlangt eine echte Anmeldung: keine Schleife, sondern ein Knopf
    g.tokens.clear(); g.sitzung = false; await A.pg.evaluate(() => { sessionStorage.clear(); }); const n2 = g.logins.length; await A.pg.goto(BASE); await A.pg.waitForSelector('#kbWelcome [data-act="kbGoogle"]', { timeout: 15000 }); await wait(1500); await bild(A.pg, 'google-neu-anmelden-iphone');
    ok(g.logins.length === n2 + 1, 'ohne Google-Sitzung ein Versuch, dann Knopf statt Schleife');
    await A.pg.locator('#kbWelcome [data-act="kbGoogle"]').click(); await bereit(A.pg, 'google'); ok(true, 'nach dem Anmelden geht es weiter');
    ok(A.errs.length === 0 && B.errs.length === 0, 'keine Fehler im Browser ' + A.errs.concat(B.errs).join(' | ')); await A.ctx.close(); }

  console.log('G4. Zurück nach OneDrive, Abbruch und verweigertes Recht');
  { const wb2 = new MockWB(); const X = await geraet(g, { art: 'google', itemId: gid, name: 'Kontaktbasis' }, wb2); await X.pg.goto(BASE); await bereit(X.pg, 'google'); await idle(X.pg);
    const vorher = JSON.stringify(g.files[gid].sheets.find(s => s.title === 'Unsere Leute').rows);
    await konten(X.pg); await X.pg.click('[data-act="kbUmzug"]'); await X.pg.click('[data-act="kbUmzugLos"]'); await bereit(X.pg, 'onedrive'); await X.pg.waitForTimeout(800);
    const P = wb2.tableObjs('tblPersonen').filter(p => p['Personen-ID']); ok(P.length === 406 && P[2].Notiz === 'nach Ablauf' && P[0].Geburtstag === 29285 && P[0].Abteilung === '0815', 'alles wieder in OneDrive: ' + P.length);
    ok(P.some(p => p['Eigene Spalte'] === 'bleibt') && vorher === JSON.stringify(g.files[gid].sheets.find(s => s.title === 'Unsere Leute').rows) && !!g.files[gid].appProperties.abcUmzug, 'Google-Mappe unverändert, nur als umgezogen vermerkt');
    ok(X.errs.length === 0, 'keine Fehler im Browser ' + X.errs.join(' | ')); await X.ctx.close();
    // Abbruch mitten im Umzug: alles bleibt beim Alten, keine halbe Mappe zur Wahl
    const g3 = new MockGoogle(); const Y = await geraet(g3, conn, wb); await Y.pg.goto(BASE); await bereit(Y.pg); await Y.pg.evaluate(() => KB_STORE.googleLogin('umzug', true)); await Y.pg.waitForSelector('[data-act="kbUmzugLos"]', { timeout: 15000 }); await idle(Y.pg);
    let z = 0; g3.vorher = (m, p, b) => p.endsWith(':batchUpdate') && b.requests[0].appendCells && ++z > 3 ? g3.err(403, 'The caller does not have permission') : null;
    await Y.pg.click('[data-act="kbUmzugLos"]'); await Y.pg.waitForFunction(() => /abgebrochen/.test((document.getElementById('kbUmzugStand') || {}).textContent || ''), null, { timeout: 20000 });
    ok(await Y.pg.evaluate(() => !KB_STORE.google && JSON.parse(localStorage.getItem('kb-mappe-v2')).itemId === 'ITEM1') && g3.mappen().length === 0 && Object.values(g3.files).every(f => f.trashed), 'Abbruch: OneDrive bleibt aktiv, angefangene Mappe entfernt'); await Y.ctx.close();
    const g4 = new MockGoogle(); g4.recht = false; const Z = await geraet(g4, null, null); await Z.pg.goto(BASE); await Z.pg.evaluate(() => KB_STORE.googleLogin('mappe', true)); await Z.pg.waitForFunction(() => window.KB_GOOGLE && KB_GOOGLE.rueck && window.KB_TEST_API, null, { timeout: 15000 }); await Z.pg.waitForTimeout(500);
    ok(/fehlt das Häkchen/.test(await Z.pg.evaluate(() => KB_STORE.error || '')) && /Häkchen/.test(await Z.pg.locator('#kbWelcome').innerText()), 'abgewähltes Recht wird verständlich gemeldet'); await Z.ctx.close(); }
  alleReqs.push(...g.reqs); if (process.env.GREQS) fs.writeFileSync(process.env.GREQS, JSON.stringify(alleReqs));
};
