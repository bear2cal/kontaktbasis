/* Ehrentage ohne Jahr zeigen nirgends das Platzhalterjahr 1900 (Meldung 28.12.2026: Zusammenführen zeigte „06.06.1900“). */
module.exports = async ({ page, ok, wait, BASE, MockWB, attach }) => {
  console.log('90. Ehrentage ohne Jahr: nirgends 1900');
  for (const [nm, opt] of [['Mac', {}], ['iPhone', { viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true }]]) {
    const { ctx, pg, errs } = await page(opt);
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1500);
    await pg.evaluate(() => { const A = KB_TEST_API, S = A.S();
      S.fam.push({ id: 'F-801', name: 'Probe', eltern: 'Kai und Ina', land: 'Deutschland', hochzeitstag: '1900-05-04' }, { id: 'F-802', name: 'Probe', eltern: 'Kai', land: 'Deutschland' });
      const p = (id, famId, vorname, x) => S.per.push(Object.assign({ id, famId, vorname, nachname: 'Probe', anrede: '', status: 'aktiv', kreise: ['Freunde'], tage: [], rel: [], geburtstag: '', email: '', mobil: '', geprueft: '2026-12-01' }, x));
      p('P-801', 'F-801', 'Kai', { geburtstag: '1900-06-06', gebOJ: true, tage: [{ id: 'a', art: 'Namenstag', label: '', datum: '1604-11-19' }] });
      p('P-802', 'F-802', 'Kai', { geburtstag: '1900-06-06', gebOJ: true }); p('P-803', 'F-801', 'Ina', { geburtstag: '1900-07-07' });
      A.save(); });
    await pg.reload(); await pg.waitForTimeout(1500);
    const st = await pg.evaluate(() => { const A = KB_TEST_API, S = A.S(), p = id => S.per.find(x => x.id === id); return { ina: p('P-803').gebOJ, tag: p('P-801').tage[0].datum + p('P-801').tage[0].ohneJahr, alter: A.ageOf({ geburtstag: '1900-07-07' }), vc: A.toVcard('P-801') + A.toVcard('P-803'), f: [A.fmt('1900-06-06'), A.fmt('1971-06-06')].join() }; });
    ok(st.ina === true && st.tag === '1900-11-19true' && st.alter === null && st.f === '06.06.,06.06.1971', nm + ': Bestand beim Start als „ohne Jahr“ gekennzeichnet ' + JSON.stringify([st.ina, st.tag, st.alter, st.f]));
    ok(!/1900/.test(st.vc) && /OMIT-YEAR=1604:1604-06-06/.test(st.vc) && /OMIT-YEAR=1604:1604-07-07/.test(st.vc) && /OMIT-YEAR=1604:1604-05-04/.test(st.vc), nm + ': vCard ohne 1900, auch Hochzeitstag');
    await pg.evaluate(() => KB_TEST_API.dupDlg('P-801', 'P-802')); await pg.waitForTimeout(200);
    const t = await pg.locator('.modal').innerText(); ok(/06\.06\./.test(t) && !/1900|1604/.test(t), nm + ': Zusammenführen zeigt „06.06.“ ohne 1900');
    if (process.env.SHOTS) await pg.screenshot({ path: process.env.SHOTS + '/ohne-jahr-' + nm.toLowerCase() + '.png' });
    await pg.keyboard.press('Escape');
    for (const [k, id] of [['P', 'P-801'], ['P', 'P-803'], ['F', 'F-801']]) { await pg.evaluate(([k, id]) => { const U = KB_TEST_API.U(); U.view = 'kontakte'; U.kmode = k; U.sel = id; KB_TEST_API.render(); }, [k, id]); await pg.waitForTimeout(200); const m = await pg.locator('#main').innerText(); ok(/0[567]\.0[567]\./.test(m) && !/1900|1604/.test(m), nm + ': Kontakt ' + id + ' ohne 1900'); }
    // Zusammenführen und Einlesen: das bekannte Jahr gewinnt
    const j = await pg.evaluate(() => { const A = KB_TEST_API, S = A.S(), p = id => S.per.find(x => x.id === id); p('P-802').geburtstag = '1971-06-06'; p('P-802').gebOJ = false; p('P-802').tage = [{ id: 'b', art: 'Namenstag', label: '', datum: '1999-11-19' }];
      const v = A.mkVorg({ vorname: 'Kai', nachname: 'Probe', famNo: true, kbId: 'P-802', geburtstag: '1900-06-06', emails: [], phones: [], adressen: [] }, 'Text', 'x'); const an = v.items.filter(i => i.feld === 'geburtstag').length;
      A.dupDlg('P-801', 'P-802'); A.doMerge('P-801', 'P-802'); const k = p('P-801') || p('P-802'); return { an, g: k.geburtstag, oj: k.gebOJ, t: k.tage.map(x => x.datum + !!x.ohneJahr).join() }; });
    ok(j.an === 0 && j.g === '1971-06-06' && !j.oj && j.t === '1999-11-19false', nm + ': Tag ohne Jahr ersetzt nie ein bekanntes Jahr ' + JSON.stringify(j));
    ok(errs.length === 0, nm + ': keine Fehler im Browser ' + errs.join(' | ')); await ctx.close();
  }
  { const { ctx, pg } = await page(); await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1200);
    const r = await pg.evaluate(() => { const T = KB_STORE_TEST, c = [['geburtstag', 'Geburtstag', 'd']]; return ['1900-02-29', '1900-02-28', '1900-03-01', '1900-06-06', '1972-02-29'].map(d => T.fromRow(T.toRow({ geburtstag: d }, c, {}), { Geburtstag: 0 }, c).geburtstag).join(); });
    ok(r === '1900-02-29,1900-02-28,1900-03-01,1900-06-06,1972-02-29', 'Mappe: 29.2. ohne Jahr bleibt der 29.2. ' + r); await ctx.close(); }
};
