/* Todestage erkennen, eintragen und nachtragen; Ehrentage Verstorbener laufen weiter. Nur erfundene Daten. */
module.exports = async ({ page, ok, BASE }) => {
  console.log('87. Verstorbene: Todestag aus Notizen und anderen Angaben, Nachtragen, alle Ehrentage laufen weiter');
  // [Notiz, erwartetes sicheres Datum ('' = nicht sicher), erwarteter Vorschlag]
  const F = [['† 12.03.2019', '2019-03-12'], ['Gestorben am 12. März 2019 in Kempten', '2019-03-12'], ['* 3.4.1940 † 12.3.2019', '2019-03-12'], ['*03.04.1940, +12.03.2019', '2019-03-12'],
    ['am 12.3.2019 nach langer Krankheit verstorben', '2019-03-12'], ['verst. 12.3.19', '2019-03-12'], ['Todestag: 12.3.', '1900-03-12'], ['Todestag\n12.03.2019', '2019-03-12'], ['Chorleiter\n† 12.03.2019', '2019-03-12'],
    ['died March 12, 2019', '2019-03-12'], ['Kurt ist am 12.3.2019 verstorben. Beerdigung 20.3.2019', '2019-03-12'], ['† 12.3.\nTodestag 12.3.2019', '2019-03-12'], ['Kinder: Lena 1.2.1970\nVerstorben: 12.3.2019', '2019-03-12'],
    ['Vater gestorben am 12.3.2019', '', '2019-03-12'], ['Todestag der Mutter 12.3.2019', '', ''], ['Nach dem Tod des Bruders am 12.3.2019', '', ''], ['Erna † 12.3.2019', '', '2019-03-12'], ['Vater:\n† 12.3.2019', '', '2019-03-12'],
    ['Frau † 12.3.2019', '', '2019-03-12'], ['geb. 3.4.1940 verstorben', '', ''], ['† 2019', '', ''], ['Telefon +49 351 1234567', '', ''], ['Anruf am 12.3.2019', '', ''], ['Totensonntag 24.11.2019', '', ''], ['† 12.3.2091', '', ''], ['† 1.1.1930', '', '']];
  for (const [nm, opt] of [['Mac', {}], ['iPhone', { viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true }]]) {
    const { ctx, pg, errs } = await page(opt); await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1500);
    const shot = async n => { if (process.env.SHOTS) await pg.screenshot({ path: process.env.SHOTS + '/' + n + '-' + nm.toLowerCase() + '.png' }); };
    if (nm === 'Mac') {
      const r = await pg.evaluate(F => { const A = KB_TEST_API; return F.map(([notiz]) => { const h = A.todSuche({ id: 'P-x', famId: '', vorname: 'Kurt', nachname: 'Beispiel', geburtstag: '1940-04-03', status: 'verstorben', notiz, tage: [] }, true); const s = [...new Set(h.filter(x => x.sicher).map(x => x.d))]; return [s.join(), (h.find(x => x.d) || {}).d || '']; }); }, F);
      F.forEach(([t, s, v], i) => ok(r[i][0] === s && (v === undefined || r[i][1] === v), 'Notiz „' + t.replace(/\n/g, ' ⏎ ') + '“ ' + JSON.stringify(r[i])));
    }
    // Bestand: Notiz, andere Bezeichnung, Notiz der Frau, alte Notiz, Archiv, unklar, aktiv mit †
    const auf = await pg.evaluate(() => { const A = KB_TEST_API, S = A.S(); const neu = (id, vorname, x) => S.per.push(Object.assign({ id, famId: '', vorname, nachname: 'Todtest', status: 'verstorben', beziehung: '', kreise: [], tage: [], rel: [], geprueft: '2026-12-01', geburtstag: '', notiz: '' }, x));
      S.fam.push({ id: 'F-T', name: 'Todtest', hochzeitstag: '1965-05-08', eltern: '', briefanrede: '', land: 'Deutschland' });
      neu('P-T1', 'Kurt', { famId: 'F-T', geburtstag: '1940-04-03', notiz: 'Alter Freund\n† 12.03.2019', tage: [{ id: 'n', art: 'Namenstag', label: '', datum: '1900-11-26', ohneJahr: true }] });
      neu('P-T2', 'Erna', { famId: 'F-T', status: 'aktiv', notiz: 'Schwager Otto † 1.2.2001' });
      neu('P-T3', 'Bruno', { tage: [{ id: 'j', art: 'Jahrestag', label: 'Gestorben', datum: '2015-06-07' }] }); neu('P-T4', 'Gerda', { notiz: 'Mutter gestorben 4.5.1999' });
      neu('P-T5', 'Horst', {}); S.kw.push({ id: 'K-T5', owner: 'P-T5', art: 'Notiz', typ: 'bisher', wert: 'verstorben 8.9.2010', status: 'archiviert', bis: '2026-12-01' });
      neu('P-T6', 'Wilma', { geburtstag: '1930-10-11', notiz: 'gest. 1.2.2003' }); neu('P-T7', 'Egon', { status: 'aktiv', notiz: '† 5.6.2020' }); neu('P-T8', 'Paula', {});
      A.archiveIds(['P-T6'], {}); const n = A.todNachtrag().length, m = A.todNachtrag().length; const alle = [...S.per, ...S.archP], P = id => alle.find(p => p.id === id); const d = id => (A.eigenTod(P(id)) || {}).datum || '';
      const e = A.ehrAlle().map(e => [e.id, e.art, e.name, e.md].join('|')); A.save(); return { n, m, d: ['P-T1', 'P-T3', 'P-T5', 'P-T6', 'P-T4', 'P-T7', 'P-T8'].map(d).join(), t3: P('P-T3').tage.length, e, w: A.ehrentage(400).filter(x => x.ref === 'P-T1').map(x => x.txt), ics: A.icsText(A.kalTage()), vcf: A.toVcard('P-T1'), th: A.todIssues().map(x => x.p.id + (x.v ? ':' + x.v.d : '')).join() }; });
    ok(auf.n === 4 && auf.m === 0 && auf.d === '2019-03-12,2015-06-07,2010-09-08,2003-02-01,,,' && auf.t3 === 1, nm + ': eindeutige Todestage einmal eingetragen, Unklares nicht ' + JSON.stringify([auf.n, auf.m, auf.d]));
    const hat = s => auf.e.includes(s);
    ok(hat('P-T1|Todestag|Kurt Todtest †|03-12') && hat('P-T1|Geburtstag|Kurt Todtest †|04-03') && hat('P-T1|Namenstag|Kurt Todtest †|11-26') && hat('P-T6|Geburtstag|Wilma Todtest †|10-11'), nm + ': Geburtstag, Namenstag und Todestag laufen weiter, auch aus dem Archiv');
    ok(auf.e.some(x => /^F-T\|Hochzeitstag\|Todtest · Kurt † und Erna\|05-08$/.test(x)), nm + ': Hochzeitstag läuft weiter und nennt beide ' + auf.e.filter(x => /^F-T/.test(x)));
    ok(auf.w.some(x => /^wäre \d+ geworden$/.test(x)) && auf.w.some(x => /^\d+\. Todestag$/.test(x)), nm + ': Texte ' + auf.w.join(' · '));
    ok(/SUMMARY:Todestag: Kurt Todtest † \(2019\)/.test(auf.ics) && /Hochzeitstag: Todtest · Kurt †/.test(auf.ics) && /X-ABLabel:Todestag/.test(auf.vcf) && /Anniversary/.test(auf.vcf), nm + ': Kalenderdatei und vCard enthalten sie');
    ok(auf.th === 'P-T4:1999-05-04,P-T7:2020-06-05,P-T8', nm + ': Prüfthema ' + auf.th);
    // vCard-Rundlauf: wessen Todestag es ist, bleibt erhalten
    const rl = await pg.evaluate(() => { const A = KB_TEST_API; const t = A.parseVcard(A.toVcard('P-006'))[0].tage.find(t => t.art === 'Todestag'); const e = A.parseVcard('BEGIN:VCARD\nVERSION:4.0\nN:A;B;;;\nDEATHDATE:20190312\nEND:VCARD')[0].tage[0]; return [t.label, e && e.art + e.label + e.datum]; });
    ok(rl[0] === 'Todestag von Onkel Herbert' && rl[1] === 'Todestag2019-03-12', nm + ': vCard ' + JSON.stringify(rl));
    // Nachtragen unter Im Bestand
    await pg.evaluate(() => { const A = KB_TEST_API, U = A.U(); U.view = 'pruefen'; U.ptab = 'bestand'; U.pOpen = 'tod'; A.render(); }); await pg.locator('#pt-tod').scrollIntoViewIfNeeded(); await shot('todestage-nachtragen');
    ok(await pg.evaluate(() => [...document.querySelectorAll('.tod-b')].every(b => { const g = b.parentElement.querySelector('.grow').getBoundingClientRect(), r = b.getBoundingClientRect(); return g.width > 150 && (r.top >= g.bottom - 1 || r.left >= g.right - 1); })), nm + ': Name, Fundstelle und Eingabe überlappen nicht');
    ok(await pg.inputValue('#tdp-P-T4') === '04.05.1999' && await pg.inputValue('#tdp-P-T8') === '', nm + ': unklares Datum vorgeschlagen, sonst leer');
    await pg.click('[data-act="todSave"][data-id="P-T8"]'); await pg.waitForTimeout(100); await pg.fill('#tdp-P-T8', '7.8.2012'); await pg.click('[data-act="todSave"][data-id="P-T8"]'); await pg.waitForTimeout(200);
    ok(await pg.evaluate(() => KB_TEST_API.eigenTod(KB_TEST_API.S().per.find(p => p.id === 'P-T8')).datum) === '2012-08-07', nm + ': Todestag nachgetragen');
    await pg.click('[data-act="todUnb"][data-id="P-T4"]'); await pg.waitForTimeout(150); ok(await pg.locator('#tdp-P-T4').count() === 0, nm + ': „Unbekannt“ fragt nicht mehr nach');
    await pg.click('[data-act="todSave"][data-id="P-T7"]'); await pg.waitForTimeout(250); ok(await pg.evaluate(() => { const p = KB_TEST_API.S().per.find(p => p.id === 'P-T7'); return p.status + KB_TEST_API.eigenTod(p).datum; }) === 'verstorben2020-06-05' && await pg.locator('.modal').isVisible(), nm + ': aktiver Kontakt mit † auf Wunsch verstorben'); await pg.click('.modal-f [data-act="close"]');
    // Personenansicht und Bearbeiten
    await pg.evaluate(() => { const A = KB_TEST_API; A.U().view = 'kontakte'; A.U().kmode = 'P'; A.U().sel = 'P-T4'; A.render(); }); await pg.click('#main [data-act="todDlg"]'); await pg.fill('#td-d', '1.1.2090'); await pg.click('.modal [data-act="todSave"]'); ok(await pg.locator('.modal').isVisible(), nm + ': Datum in der Zukunft wird nicht angenommen');
    await pg.fill('#td-d', '9.2.2011'); await pg.click('.modal [data-act="todSave"]'); await pg.waitForTimeout(200); ok(/Todestag\s*09\.02\.2011/.test(await pg.locator('#main').innerText()), nm + ': aus der Personenansicht nachgetragen');
    await pg.evaluate(() => KB_TEST_API.edPerson('P-T2')); await pg.waitForTimeout(150); ok(!(await pg.locator('#e-tod').isVisible()), nm + ': Feld Todestag nur bei Verstorbenen'); await pg.selectOption('#e-status', 'verstorben'); await pg.locator('#e-tod').scrollIntoViewIfNeeded(); await shot('todestag-bearbeiten'); await pg.fill('#e-tod', '3.3.2022');
    await pg.evaluate(() => KB_TEST_API.edSave('P-T2')); await pg.waitForTimeout(250); ok(/Todestag: 03\.03\.2022/.test(await pg.locator('.modal').innerText()) && /laufen weiter/.test(await pg.locator('.modal').innerText()), nm + ': beim Bearbeiten eingetragen, Hinweis stimmt'); await shot('verstorben-hinweis'); await pg.click('.modal-f [data-act="close"]');
    // Gelöschter Todestag kommt nicht von selbst wieder
    ok(await pg.evaluate(() => { const A = KB_TEST_API, p = A.S().per.find(p => p.id === 'P-T1'); p.tage = p.tage.filter(t => t.art !== 'Todestag'); return A.todNachtrag().length; }) === 0, nm + ': gelöschter Todestag wird nicht erneut eingetragen');
    await pg.evaluate(() => { const A = KB_TEST_API, U = A.U(); U.view = 'ehrentage'; U.ehrS = 'jahr'; A.render(); }); await pg.waitForTimeout(150); await shot('ehrentage-verstorbene');
    ok(await pg.evaluate(() => document.documentElement.scrollWidth <= innerWidth), nm + ': nichts ragt hinaus');
    if (nm === 'Mac') { await pg.evaluate(() => { const A = KB_TEST_API; A.S().per.find(p => p.id === 'P-T4').tage = []; A.S().per.find(p => p.id === 'P-T4').todNein = ''; A.U().view = 'pruefen'; A.U().ptab = 'bestand'; A.U().pOpen = 'tod'; A.save(); localStorage.setItem('kb-lang', 'en'); }); await pg.reload(); await pg.waitForTimeout(1500);
      await pg.evaluate(() => { const A = KB_TEST_API; A.U().view = 'pruefen'; A.U().ptab = 'bestand'; A.U().pOpen = 'tod'; A.render(); }); await pg.waitForTimeout(200); const en = await pg.evaluate(() => { const e = document.querySelector('#pt-tod'); return e ? e.innerText + (e.nextElementSibling || {}).innerText : ''; }); ok(/without a date of death/.test(en) && !/Todestage|Unbekannt|Eintragen|Gefunden/.test(en), 'Englisch: Prüfthema übersetzt ' + en.replace(/\n/g, ' ')); }
    ok(errs.length === 0, nm + ': keine Fehler im Browser ' + errs.join(' | ')); await ctx.close(); }
};
