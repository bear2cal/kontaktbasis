/* Suche in Kontakte (Fund 28.12.2026): Wer über den Namen gefunden wird, trägt nie einen Hinweis „veraltet“,
 * nur weil auch eine alte E-Mail passt. Die alte Angabe wird nur genannt, wenn sie der einzige Grund ist. */
module.exports = async ({ page, ok, BASE }) => {
  console.log('90. Suche: alte Angabe macht den Kontakt nicht „veraltet“');
  for (const [nm, opt] of [['Mac', {}], ['iPhone', { viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true }]]) {
    const { ctx, pg, errs } = await page(opt);
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1500);
    await pg.evaluate(() => { const A = KB_TEST_API, S = A.S(), U = A.U();
      S.fam.push({ id: 'F-900', name: 'Muster', eltern: 'Jan', land: 'Deutschland' });
      const p = (id, vorname) => S.per.push({ id, famId: 'F-900', vorname, nachname: 'Muster', anrede: '', status: 'aktiv', kreise: [], tage: [], rel: [], geburtstag: '', email: '', mobil: '' });
      p('P-900', 'Jan'); p('P-901', 'Tine');
      const k = (id, owner, wert, status) => S.kw.push({ id, owner, art: 'E-Mail', typ: 'privat', wert, status, ab: '', bis: '', bev: false, quelle: '', dienst: '' });
      k('K-9801', 'P-900', 'jan@muster-alt.example', 'archiviert'); k('K-9802', 'P-900', 'jan@seepost.example', 'archiviert'); k('K-9803', 'P-900', 'jan.neu@seepost.example', 'aktiv');
      k('K-9804', 'F-900', 'familie@muster-haus.example', 'archiviert');
      U.view = 'kontakte'; U.kmode = 'P'; U.sel = null; A.render(); });
    const zeile = async (q, id) => { await pg.fill('#kSearch', q); await pg.waitForTimeout(400); const l = pg.locator(`#klist [data-id="${id}"]`); return await l.count() ? l.innerText() : null; };
    let t = await zeile('Muster', 'P-900'); ok(t && !/veraltet|frühere/i.test(t), nm + ': Treffer im Namen ohne Hinweis: ' + t);
    t = await zeile('seepost', 'P-900'); ok(t && !/veraltet|frühere/i.test(t), nm + ': aktuelle Angabe geht vor der alten: ' + t);
    t = await zeile('muster-alt', 'P-900'); ok(t && /Gefunden über frühere Angabe: jan@muster-alt\.example/.test(t), nm + ': nur alte Angabe passt, sie wird genannt: ' + t);
    t = await zeile('muster-alt', 'P-901'); ok(t === null, nm + ': andere Mitglieder erscheinen nicht');
    t = await zeile('muster-haus', 'P-901'); ok(t && /frühere Angabe: familie@muster-haus/.test(t), nm + ': alte Angabe des Haushalts wird genannt');
    ok(await pg.evaluate(() => document.documentElement.scrollWidth <= innerWidth), nm + ': nichts ragt über den Rand');
    ok(errs.length === 0, nm + ': keine Fehler im Browser ' + errs.join(' | ')); await ctx.close();
  }
};
