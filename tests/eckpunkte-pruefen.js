/* Eingang: je Vorgang die Eckpunkte der Person statt einer Liste der Änderungen (Wunsch 31.12.2026). Nur erfundene Daten. */
module.exports = async ({ page, ok, BASE }) => {
  console.log('94. Eingang zeigt Eckpunkte je Kontakt');
  for (const [nm, opt] of [['Mac', {}], ['iPhone', { viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true }]]) {
    const { ctx, pg, errs } = await page(opt);
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1200);
    const ids = await pg.evaluate(() => { const A = KB_TEST_API, S = A.S(), U = A.U(); const m = r => A.mkVorg(Object.assign({ vorname: '', nachname: '', emails: [], phones: [], adressen: [] }, r), 'Apple Kontakte', 'x').id;
      S.org.push({ id: 'O-940', name: 'Reederei Wellenschlag', status: 'aktiv' }); S.per.push({ id: 'P-940', famId: '', orgId: 'O-940', vorname: 'Quirin', nachname: 'Ankerwirth', funktion: 'Kapitän', status: 'aktiv', kreise: [], tage: [], rel: [], notiz: '' }); S.kw.push({ id: 'K-940', owner: 'P-940', art: 'Adresse', typ: 'privat', wert: 'Kai 3, 18055 Rostock', status: 'aktiv', bev: true });
      const l = [m({ vorname: 'Wilma', nachname: 'Erstauf' }), m({ vorname: 'Theda', nachname: 'Zirbelnuss', org: 'Sägewerk Tannreuth', funktion: 'Einkauf', emails: [{ wert: 'theda@tannreuth.example', typ: 'geschäftlich' }], phones: [{ wert: '+49 351 7788990', art: 'Telefon', typ: 'geschäftlich' }], adressen: [{ wert: 'Am Sägebach 4, 01067 Dresden', typ: 'geschäftlich' }] }),
        m({ vorname: 'Quirin', nachname: 'Ankerwirth', phones: [{ wert: '+49 171 4455667', art: 'Mobil', typ: 'privat' }] }), m({ vorname: 'Anke und Bodo', nachname: 'Weidengrund', adressen: [{ wert: 'Ulmenweg 2, 04103 Leipzig', typ: 'privat' }] }), m({ vorname: 'Notker', nachname: 'Blank', felder: { notiz: 'Kennt Tante Hilde' } }), m({ vorname: 'Leer', nachname: 'Ohnealles' })];
      U.view = 'pruefen'; U.ptab = 'neu'; U.vOpen = l[0]; A.render(); return l; }); await pg.waitForTimeout(300);
    const t = i => pg.locator('#vorg-' + ids[i] + ' .vmini-e').innerText();
    ok(await t(1) === 'Sägewerk Tannreuth · Einkauf · Dresden · theda@tannreuth.example · ' + await pg.evaluate(() => KB_TEST_API.S() && '+49 351 7788990'), nm + ': neu: ' + await t(1));
    ok(/^Reederei Wellenschlag · Kapitän · Rostock · /.test(await t(2)), nm + ': vorhandener Kontakt mit Gespeichertem: ' + await t(2));
    ok(/^Anke, Bodo · Leipzig/.test(await t(3)), nm + ': Haushalt: ' + await t(3)); ok(await t(4) === 'Kennt Tante Hilde', nm + ': nur Notiz bekannt'); ok(await t(5) === 'keine weiteren Angaben', nm + ': nichts bekannt');
    ok(!(await pg.locator('.vmini-t').allInnerTexts()).some(x => /\d+ Änderung/.test(x)), nm + ': keine Änderungsliste mehr');
    if (process.env.SHOTS) { await pg.locator('#vorg-' + ids[1]).scrollIntoViewIfNeeded(); await pg.screenshot({ path: process.env.SHOTS + '/eckpunkte-' + nm.toLowerCase() + '.png' }); }
    await pg.locator('#vorg-' + ids[2] + ' [data-act="vOpen"]').click(); await pg.waitForTimeout(250); ok(/Reederei Wellenschlag · Kapitän · Rostock/.test(await pg.locator('.vcur .veck').innerText()), nm + ': auch oben im offenen Vorgang');
    if (process.env.SHOTS) await pg.screenshot({ path: process.env.SHOTS + '/eckpunkte-offen-' + nm.toLowerCase() + '.png' });
    ok(await pg.evaluate(() => document.documentElement.scrollWidth <= innerWidth && [...document.querySelectorAll('.vmini')].every(e => e.scrollWidth <= e.clientWidth + 1)), nm + ': nichts ragt hinaus');
    ok(errs.length === 0, nm + ': keine Fehler im Browser ' + errs.join(' | ')); await ctx.close();
  }
};
