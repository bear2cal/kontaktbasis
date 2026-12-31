/* Datum tippen: Punkte erscheinen von selbst, das Komma der iPhone-Zifferntastatur wird sofort zum Punkt (Wunsch 31.12.2026). */
module.exports = async ({ page, ok, BASE }) => {
  console.log('94. Datumseingabe mit Punkten');
  for (const [nm, opt] of [['Mac', {}], ['iPhone', { viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true }]]) {
    const { ctx, pg, errs } = await page(opt);
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1500);
    const pid = await pg.evaluate(() => window.KB_TEST_API.S().per.find(p => p.famId && !p.verstorben).id);
    await pg.evaluate(id => window.KB_TEST_API.edPerson(id), pid); await pg.waitForTimeout(300);
    const tipp = async (...t) => { await pg.fill('#e-geb', ''); await pg.focus('#e-geb'); for (const x of t) { if (x.length > 1 && /^[A-Z]/.test(x)) await pg.keyboard.press(x); else await pg.keyboard.type(x); } return pg.inputValue('#e-geb'); };
    const faelle = [[['09'], '09.'], [['0902'], '09.02.'], [['09021968'], '09.02.1968'], [['09.02.1968'], '09.02.1968'], [['09,02,1968'], '09.02.1968'], [['9,2,68'], '9.2.68'], [['9.2.'], '9.2.'],
      [['24/12/2026'], '24.12.2026'], [['24-12-2026'], '24.12.2026'], [['1968-02-09'], '1968-02-09'], [['9. Februar 1968'], '9.Februar 1968'], [['45'], '45'], [['0913'], '09.13'],
      [['0902', 'Backspace', 'Backspace', '31968'], '09.03.1968'], [['09', 'Backspace', 'Backspace', '8,2,'], '08.2.']];
    const bad = []; for (const [t, soll] of faelle) { const ist = await tipp(...t); if (ist !== soll) bad.push(t.join(' ') + ' → ' + ist + ' statt ' + soll); }
    ok(bad.length === 0, nm + ': ' + faelle.length + ' Tippfolgen mit Punkten ' + bad.join('; '));
    // Komma mitten im Datum: Schreibmarke bleibt an ihrer Stelle
    await tipp('9.268'); await pg.evaluate(() => document.querySelector('#e-geb').setSelectionRange(3, 3)); await pg.keyboard.type(',');
    ok(await pg.evaluate(() => { const e = document.querySelector('#e-geb'); return e.value + '|' + e.selectionStart; }) === '9.2.68|4', nm + ': Komma in der Mitte wird zum Punkt');
    // Felder, die über „change“ speichern, erfahren von der Eingabe genau einmal (beim Verlassen und mit Enter)
    const n = await pg.evaluate(() => { window.__c = []; document.querySelector('#e-geb').addEventListener('change', e => window.__c.push(e.target.value)); }).then(async () => { await tipp('09021968'); await pg.evaluate(() => { window.__c = []; }); await pg.focus('#e-vorname'); return pg.evaluate(() => window.__c.join()); });
    ok(n === '09.02.1968', nm + ': Änderung wird genau einmal gemeldet ' + n);
    await tipp('0902'); await pg.evaluate(() => { window.__c = []; }); await pg.focus('#e-vorname');
    ok(await pg.evaluate(() => window.__c.join()) === '09.02.', nm + ': auch ohne Jahr gemeldet');
    await tipp('24121971'); if (process.env.SHOTS) await pg.screenshot({ path: process.env.SHOTS + '/datum-punkte-' + nm.toLowerCase() + '.png' });
    await pg.click('[data-act="edSave"]'); await pg.waitForTimeout(400);
    ok(await pg.evaluate(id => window.KB_TEST_API.S().per.find(x => x.id === id).geburtstag, pid) === '1971-12-24', nm + ': gespeichert als 24.12.1971');
    ok(errs.length === 0, nm + ': keine Fehler im Browser ' + errs.join(' | ')); await ctx.close();
  }
};
