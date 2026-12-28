/* Klick auf einen Kontakt öffnet immer genau diesen (Fund 28.12.2026): Bis 23.12.2026 konnte die Nummer eines
 * zusammengeführten Kontakts neu vergeben werden, der Klick folgte dann dem alten Verweis zum falschen Kontakt. */
module.exports = async ({ page, ok, wait, BASE, MockWB, attach }) => {
  console.log('89. Klick öffnet immer den angeklickten Kontakt, auch nach Zusammenführungen und bei doppelten Nummern');
  for (const [nm, opt] of [['Mac', {}], ['iPhone', { viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true }]]) {
    const { ctx, pg, errs } = await page(opt);
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1500);
    // Lage nachstellen: P-900 war eine Dublette von Lena, ging in ihr auf, die Nummer bekam danach Jan
    const lage = () => pg.evaluate(() => { const S = KB_TEST_API.S(); const f = { id: 'F-900', name: 'Muster', eltern: 'Jan', land: 'Deutschland' };
      if (!S.fam.some(x => x.id === 'F-900')) { S.fam.push(f, { id: 'F-901', name: 'Kern', eltern: 'Lena', land: 'Deutschland' });
        const p = (id, famId, vorname, nachname) => S.per.push({ id, famId, vorname, nachname, anrede: '', status: 'aktiv', kreise: [], tage: [], rel: [], geburtstag: '', email: '', mobil: '', geprueft: '2026-12-01' });
        p('P-901', 'F-901', 'Lena', 'Kern'); p('P-900', 'F-900', 'Jan', 'Muster'); p('P-902', 'F-900', 'Tine', 'Muster'); }
      S.merged = { 'P-890': 'P-900', 'P-900': 'P-901', 'P-891': 'P-900' }; const U = KB_TEST_API.U(); U.view = 'kontakte'; U.kmode = 'F'; U.sel = 'F-900'; KB_TEST_API.save(); KB_TEST_API.render(); });
    const titel = () => pg.locator('#main .detail-head h2').first().innerText();
    await lage(); await pg.locator('#main .row[data-act="openRef"][data-id="P-900"]').first().click(); await pg.waitForTimeout(200);
    ok(/Jan Muster/.test(await titel()), nm + ': „Wer wohnt hier“ öffnet den Angeklickten: ' + await titel());
    ok(await pg.evaluate(() => KB_TEST_API.mId('P-900')) === 'P-900', nm + ': vorhandener Kontakt wird nie umgeleitet');
    // Neuimport mit eigener Kennung trifft denselben Kontakt
    ok(await pg.evaluate(() => (KB_TEST_API.matchRec({ kbId: 'P-900', vorname: 'Jan', nachname: 'Muster', emails: [], phones: [], adressen: [] }) || {}).id) === 'P-900', nm + ': Import mit eigener Kennung trifft den richtigen Kontakt');
    // Falsch zugeordneter offener Vorgang wandert beim Start zum richtigen Kontakt, der alte Verweis verschwindet
    await pg.evaluate(() => { const A = KB_TEST_API; const v = A.mkVorg({ vorname: 'Jan', nachname: 'Muster', famNo: true, emails: [{ typ: 'privat', wert: 'jan@muster.example' }], phones: [], adressen: [] }, 'Text', 'x'); v.ziel = 'P-901'; v.grund = 'früher so zugeordnet'; v.status = 'offen'; window.__v = v.id; localStorage.setItem('t-v', v.id); A.save(); });
    await pg.reload(); await pg.waitForTimeout(1500);
    const r = await pg.evaluate(() => { const S = KB_TEST_API.S(); return { m: S.merged, z: S.vorg.find(v => v.id === localStorage.getItem('t-v')).ziel, l: S.log.filter(l => /^Verweis korrigiert/.test(l.text)).map(l => l.text) }; });
    ok(JSON.stringify(r.m) === JSON.stringify({ 'P-890': 'P-901', 'P-891': 'P-900' }), nm + ': veralteter Verweis gelöscht, ältere Kette richtig umgehängt ' + JSON.stringify(r.m));
    ok(r.z === 'P-900' && r.l.length === 1 && /„Jan Muster“ öffnete fälschlich „Lena Kern“/.test(r.l[0]), nm + ': offener Vorgang beim Richtigen, im Protokoll genannt: ' + r.l.join());
    // Echte Zusammenführung leitet weiter um, und ihre Nummer wird nicht neu vergeben
    const z = await pg.evaluate(() => { const A = KB_TEST_API, S = A.S(); const hoch = 'P-9950'; S.per.push(Object.assign({}, S.per.find(p => p.id === 'P-901'), { id: hoch })); A.dupDlg(...['P-901', hoch]); A.doMerge('P-901', hoch); const weg = S.per.some(p => p.id === hoch) ? 'P-901' : hoch; return { weg, mId: A.mId(weg), neu: A.nextId(S.per, 'P-', 3) }; });
    ok(z.mId !== z.weg && z.neu !== z.weg && !(await pg.evaluate(n => KB_TEST_API.S().merged[n], z.neu)), nm + ': Zusammengeführtes führt zum Verbliebenen, Nummer bleibt vergeben ' + JSON.stringify(z));
    ok(errs.length === 0, nm + ': keine Fehler im Browser ' + errs.join(' | ')); await ctx.close();
  }
  // Mappe mit zwei verschiedenen Personen unter derselben Nummer
  const wb = new MockWB(); const { ctx, pg, errs } = await page(); await attach(pg, wb);
  await pg.addInitScript(() => { window.KB_TEST_TOKEN = 't'; localStorage.setItem('kb-mappe-v2', JSON.stringify({ driveId: 'D1', itemId: 'ITEM1', name: 'Kontaktbasis_Test.xlsx', parentId: 'ROOT' })); });
  const idle = async () => { for (let i = 0; i < 40; i++) { await wait(400); const s = await pg.evaluate(() => ({ p: KB_STORE.pending, b: !!KB_STORE.busy })); if (!s.p && !s.b && i > 2) return; } };
  await pg.goto(BASE); await pg.waitForTimeout(2000);
  await pg.evaluate(() => { const S = KB_TEST_API.S(); S.fam.push({ id: 'F-1', name: 'Kern', eltern: 'Lena' }, { id: 'F-2', name: 'Muster', eltern: 'Jan' });
    S.per.push({ id: 'P-1', famId: 'F-1', vorname: 'Lena', nachname: 'Kern', kreise: [], status: 'aktiv' }, { id: 'P-2', famId: 'F-2', vorname: 'Jan', nachname: 'Muster', kreise: [], status: 'aktiv' }); KB_STORE.schedule(S); }); await idle();
  { const t = wb.tables.tblPersonen, v = wb.tableValues(t), c = v[0].indexOf('Personen-ID'), i = v.findIndex(r => r[c] === 'P-2'); wb.set(t.sheet, t.r0 + i, t.c0 + c, 'P-1'); wb.etag++; }
  await pg.reload(); await pg.waitForTimeout(2500); await idle();
  const per = () => wb.tableObjs('tblPersonen').filter(r => r['Personen-ID']).map(r => r['Personen-ID'] + ' ' + r.Vorname).join();
  ok(per() === 'P-1 Lena,P-101 Jan', 'Mappe: doppelte Nummer getrennt, keine Person verloren: ' + per());
  await pg.evaluate(() => { const U = KB_TEST_API.U(); U.view = 'kontakte'; U.kmode = 'F'; U.sel = 'F-2'; KB_TEST_API.render(); }); await pg.locator('#main .row[data-act="openRef"]', { hasText: 'Jan' }).first().click(); await pg.waitForTimeout(200);
  ok(/Jan Muster/.test(await pg.locator('#main .detail-head h2').first().innerText()), 'Mappe: Klick öffnet Jan');
  ok(await pg.evaluate(() => KB_TEST_API.S().log.some(l => /^Doppelte Nummer getrennt: „Jan Muster“/.test(l.text))), 'Mappe: im Protokoll vermerkt');
  await pg.reload(); await pg.waitForTimeout(2500); await idle(); ok(per() === 'P-1 Lena,P-101 Jan', 'Mappe: beim nächsten Start unverändert');
  ok(errs.length === 0, 'Mappe: keine Fehler im Browser ' + errs.join(' | ')); await ctx.close();
};
