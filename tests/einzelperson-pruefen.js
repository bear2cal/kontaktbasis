/* Eingang: als Haushalt eingelesen, aber nur ein Vorname bekannt (Wunsch 28.12.2026).
 * Die App fragt „Nur diese Person oder ein Haushalt?“ und legt eine Einzelperson ohne Haushalt an. Nur erfundene Daten. */
module.exports = async ({ page, ok, BASE, ohneGrp }) => {
  console.log('87. Eingang: nur diese Person oder ein Haushalt?');
  for (const [nm, opt] of [['Mac', {}], ['iPhone', { viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true }]]) {
    const { ctx, pg, errs } = await page(opt);
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1500);
    const neu = async (rec, grp) => { const id = await pg.evaluate(([rec, grp]) => { const A = KB_TEST_API, u = A.U(); const v = A.mkVorg(rec, 'Excel', [rec.vorname, rec.nachname].join(' ')); if (grp) v.grp = grp; u.view = 'pruefen'; location.hash = 'pruefen'; u.vOpen = v.id; A.render(); return v.id; }, [rec, grp]); await pg.waitForTimeout(250); return id; };
    const card = id => pg.locator('#vorg-' + id).first();
    const vg = id => pg.evaluate(id => JSON.parse(JSON.stringify(KB_TEST_API.S().vorg.find(v => v.id === id))), id);
    const da = nn => pg.evaluate(nn => { const S = KB_TEST_API.S(), ps = S.per.filter(p => p.nachname === nn), p = ps[0] || {}; return { n: ps.length, vn: p.vorname, anrede: p.anrede, geb: p.geburtstag, grp: (p.kreise || []).join(), kw: S.kw.filter(k => p.id && (k.owner === p.id || k.owner === p.famId)).map(k => k.wert).sort().join('|') }; }, nn);
    let tel = 100; // jede Person mit eigener Nummer, sonst gilt sie als vorhandener Kontakt
    const rec = (vorname, nachname, x) => Object.assign({ vorname, nachname, famForce: true, emails: [{ typ: 'privat', wert: nachname.toLowerCase() + '@example.org' }], phones: [{ art: 'Mobil', typ: 'privat', wert: '+49 171 5550' + (++tel) }], adressen: [{ typ: 'privat', wert: 'Musterweg 1, 01067 Dresden' }] }, x);

    // Frage, dann „Nur diese Person“
    let id = await neu(rec('Severin', 'Einzelmann'), ['Freunde']), c = card(id);
    ok(/Nur diese Person oder ein Haushalt\?/.test(await c.innerText()) && await c.locator('[data-act="famTake"], [id^="vf-pv-"]').count() === 0, nm + ': fragt, statt eine zweite Person anzunehmen');
    ok(await pg.evaluate(id => { const A = KB_TEST_API, v = A.S().vorg.find(v => v.id === id); return A.famTake(v, true) === false && v.status === 'offen'; }, id), nm + ': vor der Wahl wird nichts angelegt');
    if (process.env.SHOTS) await pg.screenshot({ path: process.env.SHOTS + '/einzelperson-frage-' + nm.toLowerCase() + '.png' });
    await c.locator('[data-act="famAsOne"]').click(); await pg.waitForTimeout(250);
    ok(!(await vg(id)).fam && !/neuer Haushalt/.test(await card(id).innerText()), nm + ': Einzelperson ohne Hinweis „neuer Haushalt“');
    await card(id).locator('[data-act="vTakeAll"]').click(); await ohneGrp(pg); await pg.waitForTimeout(300);
    let d = await da('Einzelmann');
    ok(d.n === 1 && d.vn === 'Severin' && d.grp === 'Freunde' && d.kw === '+49 171 5550101|Musterweg 1, 01067 Dresden|einzelmann@example.org', nm + ': Severin mit Gruppe und allen Angaben angelegt ' + JSON.stringify(d));
    ok(await pg.evaluate(() => { const A = KB_TEST_API; A.U().view = 'kontakte'; location.hash = 'kontakte'; A.render(); return !/Haushalt Einzelmann/.test(document.querySelector('#main').innerText); }), nm + ': kein Haushalt in der Kontaktliste');

    // „Haushalt“, dann doch „Als einzelne Person anlegen“: Zeile der Person und „nicht übernehmen“ gelten
    id = await neu(rec('Tilda', 'Solowski'), ['Freunde']); await card(id).locator('[data-act="famHH"]').click(); await pg.waitForTimeout(250);
    ok(await card(id).locator('[id^="vf-pv-"]').count() === 2 && await card(id).locator('[data-act="famEine"]').innerText() === 'Als einzelne Person anlegen', nm + ': Haushaltskarte mit Knopf „Als einzelne Person anlegen“');
    if (process.env.SHOTS) await pg.screenshot({ path: process.env.SHOTS + '/einzelperson-knopf-' + nm.toLowerCase() + '.png' });
    await pg.selectOption(`#vf-pa-${id}-0`, 'Divers'); await pg.fill(`#vf-pg-${id}-0`, '01.02.1980');
    { const v = await vg(id), i = v.fam.items.find(i => i.art === 'Mobil'); await pg.selectOption(`#vf-to-${id}-${i.id}`, 'x'); }
    await card(id).locator('[data-act="famEine"]').click(); await ohneGrp(pg); await pg.waitForTimeout(300); d = await da('Solowski');
    ok(d.n === 1 && d.anrede === 'Divers' && d.geb === '1980-02-01' && d.grp === 'Freunde' && (await vg(id)).status === 'erledigt', nm + ': direkt angelegt, Anrede und Geburtstag kommen mit ' + JSON.stringify(d));
    ok(d.kw === 'Musterweg 1, 01067 Dresden|solowski@example.org', nm + ': „nicht übernehmen“ bleibt nicht übernommen ' + d.kw);

    // Zweiten Vornamen eingetragen: nicht ungeprüft als eine Person anlegen
    id = await neu(rec('Uta', 'Zweimann')); await card(id).locator('[data-act="famHH"]').click(); await pg.waitForTimeout(200); await pg.fill(`#vf-pv-${id}-1`, 'Kurt'); await card(id).locator('[data-act="famEine"], [data-act="famAsOne"]').click(); await pg.waitForTimeout(250);
    ok((await da('Zweimann')).n === 0 && (await vg(id)).status === 'offen', nm + ': zwei Vornamen: erst prüfen');
    // Haushalt mit nachgetragenem Vornamen
    id = await neu(rec('Vera', 'Dochpaar')); await card(id).locator('[data-act="famHH"]').click(); await pg.waitForTimeout(200); await pg.fill(`#vf-pv-${id}-1`, 'Willi'); await card(id).locator('[data-act="famTake"]').click(); await ohneGrp(pg); await pg.waitForTimeout(300);
    ok((await da('Dochpaar')).n === 2, nm + ': „Haushalt“ legt beide Personen an');

    // Keine Frage bei zwei Vornamen, nur Nachname oder selbst gewähltem Haushalt
    id = await neu(rec('Anke und Bodo', 'Paarberg')); ok(await card(id).locator('[data-act="famHH"]').count() === 0 && await card(id).locator('[data-act="famAsOne"]').innerText() === 'Nicht aufteilen', nm + ': zwei Vornamen: keine Frage, „Nicht aufteilen“ bleibt');
    id = await neu(rec('', 'Nurname')); ok(await card(id).locator('[data-act="famHH"]').count() === 0, nm + ': nur Nachname: keine Frage');
    id = await neu(rec('Xenia', 'Selbstwahl', { famForce: false, famNo: true })); await card(id).locator('[data-act="vArt"][data-m="F"]').click(); await pg.waitForTimeout(250);
    ok(await card(id).locator('[data-act="famHH"]').count() === 0 && await card(id).locator('[data-act="famTake"]').count() === 1, nm + ': selbst „Haushalt“ gewählt: keine Nachfrage');

    // Englisch
    id = await neu(rec('Yella', 'Englisch')); await pg.evaluate(() => { KB_TEST_API.save(); localStorage.setItem('kb-lang', 'en'); }); await pg.reload(); await pg.waitForTimeout(1500);
    await pg.evaluate(id => { const A = KB_TEST_API; A.U().view = 'pruefen'; location.hash = 'pruefen'; A.U().vOpen = id; A.render(); }, id); await pg.waitForTimeout(400);
    { const t = await card(id).locator('.artfrage').innerText(); ok(/Just this person or a household\?/.test(t) && !/Bitte|Vorname|Nur diese/.test(t), nm + ': Frage auf Englisch'); }
    ok(await pg.evaluate(() => document.documentElement.scrollWidth <= innerWidth), nm + ': ragt nicht über den Rand');
    ok(errs.length === 0, nm + ': keine Fehler im Browser ' + errs.join(' | ')); await ctx.close();
  }
};
