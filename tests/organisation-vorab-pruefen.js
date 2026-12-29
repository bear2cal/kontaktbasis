/* Einlesen: „Jeder Eintrag ist … eine Organisation“ vorab wählen (Wunsch 29.12.2026).
 * Personenname, Funktion und Geburtstag gehen nicht verloren, sondern in die Notiz. Nur erfundene Daten. */
module.exports = async ({ page, ok, BASE, ohneGrp }) => {
  console.log('92. Einlesen: neue Einträge vorab als Organisation wählen');
  for (const [nm, opt] of [['Mac', {}], ['iPhone', { viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true }]]) {
    const { ctx, pg, errs } = await page(opt);
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1500);
    const shot = async n => { if (process.env.SHOTS) await pg.screenshot({ path: process.env.SHOTS + '/' + n + '-' + nm.toLowerCase() + '.png' }); };
    const auf = async tab => { await pg.evaluate(() => { location.hash = 'pruefen'; const A = KB_TEST_API; A.U().view = 'pruefen'; A.render(); }); await pg.waitForTimeout(200); await pg.locator('[data-act="importOpen"], [data-act="imOpenTab"]').first().evaluate((el, t) => { el.dataset.act = 'imOpenTab'; el.dataset.k = t; el.click(); }, tab); await pg.waitForTimeout(250); };
    const wahl = k => pg.click(`.modal [data-act="imArt"][data-k="${k}"]`);
    const n0 = () => pg.evaluate(() => KB_TEST_API.S().vorg.length);
    const seit = n => pg.evaluate(n => KB_TEST_API.S().vorg.slice(n).map(v => ({ id: v.id, ziel: v.ziel, fam: !!v.fam, frage: !!v.artFrage, org: v.rec.org, vn: v.rec.vorname, nn: v.rec.nachname, status: v.status, notiz: (v.items.find(i => i.feld === 'notiz') || {}).neu || '', kinds: v.items.map(i => i.kind).join() })), n);
    const org = name => pg.evaluate(name => { const S = KB_TEST_API.S(), l = S.org.filter(o => o.name === name), o = l[0] || {}; return { n: l.length, notiz: o.notiz || '', kw: S.kw.filter(k => k.owner === o.id).map(k => k.wert).sort().join('|'), per: S.per.some(p => (p.vorname + ' ' + p.nachname).trim() === name) }; }, name);

    // vCard: Namen, die wie Personen oder Haushalte aussehen, Karte mit Ansprechpartner
    await auf('vcard'); await wahl('O');
    ok(await pg.getAttribute('.modal [data-act="imArt"][data-k="O"]', 'aria-pressed') === 'true' && /Ansprechpartner in die Notiz/.test(await pg.locator('.modal').innerText()), nm + ': „eine Organisation“ wählbar, mit Erklärung');
    await shot('organisation-vorab');
    const mail = await pg.evaluate(() => KB_TEST_API.S().kw.find(k => k.art === 'E-Mail' && k.status === 'aktiv' && k.owner[0] === 'P').wert);
    const vc = (n, fn, x) => ['BEGIN:VCARD', 'VERSION:3.0', 'N:' + n, 'FN:' + fn, ...x, 'END:VCARD'].join('\n');
    await pg.fill('#im-t', [vc('Tannhof;Gasthaus;;;', 'Gasthaus Tannhof', ['TEL;TYPE=WORK:+49 351 7770101', 'EMAIL:' + mail]), vc('Söhne;Quandel und;;;', 'Quandel und Söhne', ['TEL;TYPE=WORK:+49 351 7770102']),
      vc('Wieland;Greta;;Dr.;', 'Dr. Greta Wieland', ['ORG:Praxis am Birkenhain;Empfang', 'TITLE:Leitung', 'BDAY:1971-05-04', 'NOTE:Mittwochs geschlossen', 'EMAIL;TYPE=WORK:praxis@birkenhain.example'])].join('\n'));
    let n = await n0(); await pg.click('.modal [data-act="imDo"]'); await pg.waitForTimeout(400); let v = await seit(n);
    ok(v.length === 3 && v.every(x => x.ziel === 'neu-org' && !x.fam && !x.frage && !x.vn && !x.nn), nm + ': alle drei als neue Organisation, ohne Nachfrage ' + JSON.stringify(v));
    ok(v.map(x => x.org).join('|') === 'Gasthaus Tannhof|Quandel und Söhne|Praxis am Birkenhain', nm + ': Namen wie in der Quelle ' + v.map(x => x.org).join('|'));
    ok(['Ansprechpartner: Dr. Greta Wieland', 'Leitung', 'Empfang', '04.05.1971', 'Mittwochs geschlossen'].every(t => v[2].notiz.includes(t)), nm + ': Ansprechpartner, Funktion, Geburtstag und Notiz bleiben erhalten: ' + v[2].notiz.replace(/\n/g, ' / '));
    await shot('organisation-vorab-eingang');
    // Neu erkennen ändert die Wahl nicht; Person und zurück verliert nichts
    const nach = await pg.evaluate(id => { const A = KB_TEST_API, v = A.S().vorg.find(v => v.id === id); v.erk = 0; A.vorgNeu(v); return [v.ziel, v.rec.org, (v.items.find(i => i.feld === 'notiz') || {}).neu].join('|'); }, v[2].id);
    ok(nach === ['neu-org', v[2].org, v[2].notiz].join('|'), nm + ': „Neu erkennen“ lässt die Organisation stehen ' + nach.replace(/\n/g, ' / '));
    const art = async (id, m) => { await pg.evaluate(id => { const A = KB_TEST_API; A.U().vOpen = id; A.render(); }, id); await pg.locator('#vorg-' + id + ` [data-act="vArt"][data-m="${m}"]`).first().click(); await pg.waitForTimeout(200); };
    await art(v[2].id, 'P'); let p = await pg.evaluate(id => { const v = KB_TEST_API.S().vorg.find(v => v.id === id); return { z: v.ziel, r: v.rec, nz: (v.items.find(i => i.feld === 'notiz') || {}).neu || '' }; }, v[2].id);
    ok(p.z === 'neu' && p.r.vorname === 'Greta' && p.r.nachname === 'Wieland' && p.r.org === 'Praxis am Birkenhain' && p.r.geburtstag === '1971-05-04' && p.r.funktion === 'Leitung' && !/Ansprechpartner/.test(p.nz), nm + ': doch „Person“: Name, Funktion und Geburtstag sind wieder da ' + JSON.stringify(p));
    await art(v[2].id, 'O'); ok((await seit(n))[2].notiz === v[2].notiz, nm + ': und zurück zur Organisation');
    await art(v[0].id, 'P'); p = await pg.evaluate(id => KB_TEST_API.S().vorg.find(v => v.id === id).rec, v[0].id); ok(p.vorname === 'Gasthaus' && !p.org, nm + ': Name wieder am Namen, keine doppelte Organisation'); await art(v[0].id, 'O');
    // alle auf einmal übernehmen
    await pg.click('[data-act="newAll"]'); await pg.waitForTimeout(200); await pg.click('[data-act="newAllDo"]'); await ohneGrp(pg); await pg.waitForTimeout(400);
    const a = await org('Gasthaus Tannhof'), b = await org('Quandel und Söhne'), c = await org('Praxis am Birkenhain');
    ok([a, b, c].every(o => o.n === 1 && !o.per) && a.kw.includes('7770101') && a.kw.includes(mail) && c.kw.includes('praxis@birkenhain.example') && /Greta Wieland/.test(c.notiz), nm + ': „Neue übernehmen“ legt drei Organisationen an ' + JSON.stringify([a, b, c]));
    { const l = await seit(n); ok(l.slice(0, 3).every(x => x.status === 'erledigt'), nm + ': nichts bleibt offen ' + JSON.stringify(l.filter(x => x.status !== 'erledigt'))); }

    // Tabelle: Vorschau und Übernahme; Name mit Titel und Komma bleibt wie geschrieben
    await auf('excel'); await pg.evaluate(() => { const U = KB_TEST_API.U(); U.impRows = [['Name', 'Straße', 'PLZ', 'Ort', 'Telefon'], ['Autohaus Dr. Kessler', 'Am Ring 3', '01067', 'Dresden', '0351 7770201'], ['Lorenz, Pohl & Partner', 'Am Ring 4', '01067', 'Dresden', '0351 7770202']]; U.impMap = null; });
    await wahl('O'); await pg.waitForTimeout(150); ok(/Organisation Autohaus Dr\. Kessler/.test(await pg.locator('#im-map').innerText()), nm + ': Vorschau zeigt Organisationen');
    n = await n0(); await pg.click('.modal [data-act="imDo"]'); await pg.waitForTimeout(400); v = await seit(n);
    ok(v.map(x => x.ziel + ':' + x.org).join('|') === 'neu-org:Autohaus Dr. Kessler|neu-org:Lorenz, Pohl & Partner', nm + ': Tabelle ' + JSON.stringify(v));
    // schon vorhanden: kein zweiter Eintrag
    await auf('vcard'); await wahl('O'); await pg.fill('#im-t', vc('Tannhof;Gasthaus;;;', 'Gasthaus Tannhof', ['TEL;TYPE=WORK:+49 351 7770109'])); n = await n0(); await pg.click('.modal [data-act="imDo"]'); await pg.waitForTimeout(300);
    ok(/^O-/.test((await seit(n))[0].ziel), nm + ': vorhandene Organisation wird erkannt');

    // Text: Wahl bleibt beim Umschalten, Text und Quelle auch
    await auf('text'); await pg.selectOption('#im-q', 'WhatsApp'); await pg.fill('#im-t', 'Henrike Bollmann\nTel. 0351 7770301'); await wahl('O'); await pg.waitForTimeout(100);
    ok(await pg.inputValue('#im-q') === 'WhatsApp' && /Bollmann/.test(await pg.inputValue('#im-t')), nm + ': Text und Quelle bleiben'); await shot('organisation-vorab-text');
    n = await n0(); await pg.click('.modal [data-act="imDo"]'); await pg.waitForTimeout(300); v = await seit(n); ok(v[0].ziel === 'neu-org' && v[0].org === 'Henrike Bollmann', nm + ': Text als Organisation ' + JSON.stringify(v));
    // ohne Wahl wie bisher; die Wahl gilt nur für diesen Import
    await auf('text'); ok(await pg.getAttribute('.modal [data-act="imArt"][data-k="auto"]', 'aria-pressed') === 'true', nm + ': nächster Import beginnt wieder mit „automatisch“');
    await pg.fill('#im-t', 'Ottokar Fernholz\nTel. 0351 7770302'); n = await n0(); await pg.click('.modal [data-act="imDo"]'); await pg.waitForTimeout(300); ok((await seit(n))[0].ziel === 'neu', nm + ': automatisch: Person bleibt Person');
    // schon im Eingang: mehrere auf einmal festlegen, auch als Haushalt Erkanntes; Korrigiertes bleibt
    n = await n0(); const ids = await pg.evaluate(() => { const A = KB_TEST_API, m = (vorname, nachname, x) => A.mkVorg(Object.assign({ vorname, nachname, emails: [], phones: [{ art: 'Telefon', typ: 'privat', wert: '0351 88' + Math.random().toString().slice(2, 8) }], adressen: [] }, x), 'Excel', vorname + ' ' + nachname).id;
      const l = [m('Zimmerei', 'Holzapfel'), m('Anke und Bodo', 'Weidengrund'), m('Hedwig', 'Bleibtperson')]; A.U().view = 'pruefen'; A.U().vOpen = l[0]; A.render(); return l; }); await pg.waitForTimeout(250);
    const war = await seit(n); await pg.locator('#vorg-' + ids[0] + ' .vi input[id^="vi-"]').last().fill('0351 999111');
    await pg.click('[data-act="orgDlg"]'); await pg.waitForTimeout(150); ok(await pg.locator('#abGo').isDisabled() && await pg.locator('#abList input[value="' + v[0].id + '"]').count() === 0, nm + ': Auswahl zeigt nur Einträge, die noch keine Organisation sind');
    await pg.check('#abList input[value="' + ids[0] + '"]'); await pg.check('#abList input[value="' + ids[1] + '"]'); await shot('organisation-mehrere'); ok(await pg.locator('#abGo').innerText() === '2 als Organisation festlegen', nm + ': Knopf zählt mit');
    await pg.click('#abGo'); await pg.waitForTimeout(300); v = await seit(n);
    ok(war[1].fam && v.map(x => x.ziel + ':' + x.org + ':' + x.fam + ':' + x.status).join('|') === 'neu-org:Zimmerei Holzapfel:false:offen|neu-org:Anke und Bodo Weidengrund:false:offen|neu::false:offen', nm + ': zwei festgelegt, die dritte bleibt Person ' + v.map(x => x.ziel + ':' + x.org).join('|'));
    ok(await pg.evaluate(id => JSON.stringify(KB_TEST_API.S().vorg.find(v => v.id === id).items).includes('0351 999111'), ids[0]), nm + ': korrigierte Nummer bleibt');
    ok(await pg.evaluate(() => document.documentElement.scrollWidth <= innerWidth), nm + ': ragt nicht über den Rand');
    // Englisch
    await pg.evaluate(() => { KB_TEST_API.save(); localStorage.setItem('kb-lang', 'en'); }); await pg.reload(); await pg.waitForTimeout(1500); await auf('vcard'); await wahl('O'); await pg.waitForTimeout(200);
    { const t = await pg.locator('.modal').innerText(); ok(/an organization/.test(t) && /Each entry becomes an organization/.test(t) && !/Organisation|Jeder Eintrag/.test(t), nm + ': auf Englisch'); }
    ok(errs.length === 0, nm + ': keine Fehler im Browser ' + errs.join(' | ')); await ctx.close();
  }
};
