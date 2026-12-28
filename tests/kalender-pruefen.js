/* Ehrentage als Kalenderdatei: alles, was Apple Kalender nicht selbst aus Kontakten zeigt, genau einmal. Nur erfundene Daten. */
const fs = require('fs');
module.exports = async ({ page, ok, vsDl, BASE }) => {
  console.log('85. Ehrentage im Kalender: Kalenderdatei, keine Doppelten, Stand, Hinweise beim Export für Apple');
  for (const [nm, opt] of [['Mac', {}], ['iPhone', { viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true }]]) {
    const { ctx, pg, errs } = await page(opt); await pg.goto(BASE + '?demo=1&test=1#ehrentage'); await pg.waitForTimeout(1500);
    const soll = await pg.evaluate(() => { const A = KB_TEST_API, S = A.S(), P = id => S.per.find(p => p.id === id), f = S.fam.find(f => f.id === 'F-001');
      f.hochzeitstag = '2012-06-01'; // alte Einträge: derselbe Tag steht zusätzlich bei beiden Partnern
      ['P-001', 'P-002'].forEach(id => { P(id).tage = [...(P(id).tage || []), { id: 'hz' + id, art: 'Hochzeitstag', label: '', datum: '2012-06-01' }]; });
      P('P-005').tage = [{ id: 'sj', art: 'Sonstiges', label: 'Erster Kuss, im Café; Übergrößenträgerinnenverein mit sehr langem Namen', datum: '2004-02-29' }, { id: 'nt', art: 'Namenstag', label: '', datum: '1900-11-19', ohneJahr: true }];
      A.U().ehrK = 'nt'; // der Filter der Ansicht darf die Datei nicht verkürzen
      return { alle: A.kalTage().length, geb: A.kalTage().filter(e => e.kind === 'geb').length, vc: A.toVcard('P-005'), zur: A.parseVcard(A.toVcard('P-005'))[0].tage.map(t => t.datum + (t.ohneJahr ? '*' : '')).sort().join() }; });
    ok(/X-ABDATE;X-APPLE-OMIT-YEAR=1604:1604-11-19/.test(soll.vc) && /1900-11-19\*/.test(soll.zur) && /2004-02-29/.test(soll.zur), nm + ': vCard: Tag ohne Jahr wie bei Apple gekennzeichnet, Rundlauf stimmt ' + soll.zur);
    await pg.click('#main [data-act="kalDlg"]'); await pg.waitForTimeout(200);
    ok(!(await pg.locator('[data-chg="kalArt"][data-k="geb"]').isChecked()), nm + ': Geburtstage nicht vorgewählt, Apple zeigt sie selbst');
    if (process.env.SHOTS) await pg.screenshot({ path: process.env.SHOTS + '/kalender-' + nm.toLowerCase() + '.png' });
    const d = await vsDl(pg, '[data-act="kalSave"]'); const roh = fs.readFileSync(await d.path(), 'utf8'); const t = roh.replace(/\r\n /g, '');
    const n = x => (t.match(x) || []).length;
    ok(/\.ics$/.test(d.suggestedFilename()) && n(/BEGIN:VEVENT/g) === soll.alle - soll.geb && n(/END:VEVENT/g) === n(/BEGIN:VEVENT/g) && n(/SUMMARY:Geburtstag/g) === 0, nm + ': alle Ehrentage außer Geburtstagen in der Datei: ' + n(/BEGIN:VEVENT/g));
    ok(n(/DTSTART;VALUE=DATE:\d{4}0601\r/g) === 1 && /SUMMARY:Hochzeitstag: .*\(2012\)/.test(t), nm + ': Hochzeitstag nur einmal, mit Jahr');
    ok(/SUMMARY:Erster Kuss\\, im Café\\; Übergrößen/.test(t) && /RRULE:FREQ=YEARLY;BYMONTH=2;BYMONTHDAY=-1/.test(t) && /SUMMARY:Namenstag: [^(\r]*\r/.test(t), nm + ': Sonderzeichen, 29. Februar und Tag ohne Jahr');
    ok(roh.split('\r\n').every(z => Buffer.byteLength(z) <= 75) && !/[^\r]\n/.test(roh), nm + ': Zeilenlänge und Zeilenenden nach RFC 5545');
    const uids = t.match(/UID:.*/g); ok(new Set(uids).size === uids.length, nm + ': jede Kennung nur einmal');
    // Stand: nichts geändert, dann ein geänderter und ein weggefallener Tag
    await pg.waitForTimeout(300); const st = await pg.evaluate(() => { const A = KB_TEST_API, S = A.S(); const a = A.kalDiff(); S.per.find(p => p.id === 'P-005').tage.pop(); S.fam.find(f => f.id === 'F-001').hochzeitstag = '2011-06-01'; ['P-001', 'P-002'].forEach(id => { const p = S.per.find(p => p.id === id); p.tage = p.tage.filter(t => t.art !== 'Hochzeitstag'); }); return [a, A.kalDiff()]; });
    ok(st[0].neu === 0 && st[0].weg === 0 && st[1].neu === 1 && st[1].weg === 1, nm + ': Änderungen seit der letzten Datei erkannt ' + JSON.stringify(st));
    await pg.click('#main [data-act="kalDlg"]'); await pg.waitForTimeout(200); ok(/neu oder geändert: 1, weggefallen: 1/.test(await pg.locator('.modal').innerText()) && /löschen, sonst stehen die Termine doppelt/.test(await pg.locator('.modal').textContent()), nm + ': Dialog nennt Änderungen und den Weg zum Ersetzen');
    await pg.locator('[data-chg="kalArt"][data-k="geb"]').check(); await pg.waitForTimeout(200);
    ok(await pg.evaluate(() => KB_TEST_API.kalWahl().some(e => e.kind === 'geb')) && /Geburtstagskalender ausschalten/.test(await pg.locator('.modal').innerText()), nm + ': Geburtstage auf Wunsch dabei, mit Hinweis');
    // Hinweis beim Export für Apple
    await pg.locator('[data-chg="kalArt"][data-k="geb"]').uncheck(); await pg.waitForTimeout(200); await pg.click('.modal [data-act="appleExp"]'); await pg.waitForTimeout(200);
    ok(await pg.locator('.modal .kal-hin [data-act="kalDlg"]').isVisible(), nm + ': Export für Apple weist auf die Kalenderdatei hin');
    if (process.env.SHOTS) { await pg.locator('.kal-hin').scrollIntoViewIfNeeded(); await pg.screenshot({ path: process.env.SHOTS + '/kalender-apple-' + nm.toLowerCase() + '.png' }); }
    ok(await pg.evaluate(() => document.documentElement.scrollWidth <= innerWidth), nm + ': nichts ragt hinaus');
    ok(errs.length === 0, nm + ': keine Fehler im Browser ' + errs.join(' | ')); await ctx.close(); }
  // Englisch: Dialog vollständig übersetzt
  { const { ctx, pg } = await page(); await pg.addInitScript(() => localStorage.setItem('kb-lang', 'en')); await pg.goto(BASE + '?demo=1&test=1#ehrentage'); await pg.waitForTimeout(1500);
    await pg.click('#main [data-act="kalDlg"]'); await pg.waitForTimeout(300); const x = await pg.locator('.modal').textContent();
    ok(!/\b(und|der|die|den|nicht|sich|Kalender|Geburtstag\w*)\b/.test(x), 'Englisch: Dialog übersetzt ' + (x.match(/.{30}\b(und|der|die|den|nicht|sich|Kalender|Geburtstag\w*)\b.{20}/) || [''])[0]); await ctx.close(); }
};
