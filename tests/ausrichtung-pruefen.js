/* Eingabefelder stehen auf gemeinsamen Spalten (Wunsch 31.12.2026: „alle Eingabefelder immer sauber parallel ausrichten“).
 * Misst die Kanten der Felder in Haushalt, Person und im Eingang, auf Mac und iPhone, deutsch und englisch. Nur erfundene Daten. */
module.exports = async ({ page, ok, BASE }) => {
  console.log('94. Eingabefelder sauber ausgerichtet');
  const iph = { viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true };
  for (const [nm, opt, en] of [['Mac', {}], ['iPhone', iph], ['Mac englisch', {}, true], ['iPhone englisch', iph, true]]) {
    const { ctx, pg, errs } = await page(opt);
    if (en) await pg.addInitScript(() => localStorage.setItem('kb-lang', 'en'));
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1500);
    if (en) ok(await pg.evaluate(() => document.documentElement.lang) === 'en', nm + ': Oberfläche ist englisch');
    for (const was of ['Haushalt', 'Person', 'Haushalt neu']) {
      await pg.evaluate(was => { const A = KB_TEST_API; if (was === 'Haushalt') A.edHH('F-001'); else if (was === 'Person') A.edPerson(A.S().per.find(p => p.famId === 'F-001').id); else A.edHH(null);
        document.querySelectorAll('.modal details').forEach(d => { d.open = true; }); document.querySelectorAll('.modal [data-act="edAdd"]').forEach(b => b.click()); }, was);
      await pg.waitForTimeout(250);
      const m = await pg.evaluate(() => { const R = e => e.getBoundingClientRect(), sicht = e => R(e).width > 0; const q = s => [...document.querySelectorAll('.modal ' + s)].filter(sicht);
        const kante = (l, k) => [...new Set(l.map(e => Math.round(R(e)[k])))]; const wert = q('.ed-row:not([data-pid]) :is(.ed-wert,.ed-rn)').filter(e => !e.closest('.ed-row').querySelector('.ed-dienst'));
        const web = q('.ed-dienst').map(e => e.closest('.ed-row').querySelector('.ed-wert'));
        return { l: kante(wert, 'left'), r: kante([...wert, ...web, ...q('.ed-row .al-in'), ...q('.ed-row .ed-tlabel')], 'right'), start: kante(q('.ed-row').map(z => [...z.children].find(sicht)), 'left'),
          pers: ['.ed-mvn', '.ed-mnn', '.ed-mrolle'].map(s => kante(q(s), 'left').length).every(n => n <= 1), umbruch: q('.ed-ctl').filter(c => R(c).height > 44).length,
          kurz: q('.ed-f>span:first-child:not(.dt-w):not(.sr-only)').filter(e => e.scrollWidth > e.clientWidth + 1).map(e => e.textContent),
          hoehe: q('.ed-grid').filter(g => { const z = {}; [...g.querySelectorAll(':scope>.ed-f :is(input[type=text],select)')].filter(sicht).forEach(e => { const y = Math.round(R(e.closest('.ed-f')).top); (z[y] = z[y] || new Set()).add(Math.round(R(e).top)); }); return Object.values(z).some(x => x.size > 1); }).length,
          raus: q(':is(input:not([type=radio]):not([type=checkbox]):not(.dt-nat),select,textarea,.ed-ctl)').filter(e => { const s = e.closest('.ed-sec'); return s && (R(e).right > R(s).right + 1 || R(e).left < R(s).left - 1); }).length }; });
      ok(m.l.length === 1 && m.r.length === 1 && m.start.length === 1 && m.pers, `${nm}, ${was}: Felder aller Abschnitte beginnen und enden auf derselben Linie ` + JSON.stringify([m.l, m.r, m.start]));
      ok(!m.umbruch && !m.kurz.length && !m.hoehe && !m.raus, `${nm}, ${was}: nichts umgebrochen, abgeschnitten oder in der Höhe versetzt ` + JSON.stringify([m.umbruch, m.kurz, m.hoehe, m.raus]));
      if (process.env.SHOTS) await pg.locator('.modal').first().screenshot({ path: process.env.SHOTS + `/ausrichtung-${was}-${nm}.png`.replace(/ /g, '-').toLowerCase() });
      await pg.click('.scrim [data-act="close"]'); await pg.waitForTimeout(150);
    }
    const id = await pg.evaluate(() => { const A = KB_TEST_API, v = A.mkVorg({ vorname: 'Anna und Peter', nachname: 'Musterfeld', famForce: true, kinder: [{ vorname: 'Ida', geb: '2015-03-02' }], emails: [{ typ: 'privat', wert: 'm@example.org' }], phones: [{ art: 'Mobil', typ: 'privat', wert: '+49 171 5550123' }, { art: 'Telefon', typ: 'geschäftlich', wert: '+49 30 5550123' }], adressen: [{ typ: 'privat', wert: 'Musterweg 1, 01067 Dresden' }] }, 'Excel', 'Anna und Peter Musterfeld'); A.U().view = 'pruefen'; location.hash = 'pruefen'; A.U().vOpen = v.id; A.render(); return v.id; });
    await pg.waitForTimeout(400);
    const e = await pg.evaluate(id => { const c = document.getElementById('vorg-' + id), k = (s, a) => new Set([...c.querySelectorAll(s)].filter(x => x.getBoundingClientRect().width).map(x => Math.round(x.getBoundingClientRect()[a]))).size;
      return [k('[id^="vf-w-"]', 'left'), k('[id^="vf-w-"],.al-in', 'right'), k('.vi-katsel', 'width'), k('[id^="vf-to-"]', 'left'), k('[id^="vf-pv-"]', 'left'), k('[id^="vf-pn-"]', 'right'), k('.vi-artsel,.vi-katsel,[id^="vf-to-"],[id^="vf-w-"]', 'height')]; }, id);
    ok(e.every(n => n === 1), nm + ': Eingang, Haushalt: Personen und Angaben auf gemeinsamen Spalten, Felder gleich hoch ' + e.join());
    if (process.env.SHOTS) await pg.locator('#vorg-' + id).first().screenshot({ path: process.env.SHOTS + `/ausrichtung-eingang-${nm}.png`.replace(/ /g, '-').toLowerCase() });
    ok(!errs.length, nm + ': keine Fehler ' + errs.join(' | ')); await ctx.close();
  }
};
