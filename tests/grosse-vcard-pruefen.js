/* Große vCard-Datei (Fund 31.12.2026): Notiz mit zehntausenden Leerzeilen legte die App lahm, dazu Fotos von BusyContacts,
 * mehrzeilige Adressen, Fortschritt und Abbrechen. Nur erfundene Daten. */
module.exports = async ({ page, ok, BASE }) => {
  console.log('93. Große vCard-Datei einlesen');
  const bild = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
  const block = ['---- Abgleich ----', 'Mag Rosen aus dem eigenen Garten', 'Trifft sich mittwochs im Ruderverein'].join('\\n\\n');
  const extra = { 5: 'NOTE:Kennt Tante Hilde' + '\\n'.repeat(60000) + 'Spielt Cello', 6: 'NOTE:' + Array(900).fill(block).join('\\n\\n\\n') + '\\n\\nNur einmal am Ende', 7: 'PHOTO:data:image/png;base64\\,' + bild, 8: 'ADR;TYPE=HOME:;;\\n\\n\\nAm Anger 9\\n\\n\\n\\nHinterhaus;Dresden;;01067;' };
  const karten = Array.from({ length: 420 }, (_, i) => ['BEGIN:VCARD', 'VERSION:4.0', 'N:Muster' + 'abcdefghijklmnopqrst'[i % 20] + 'abcdefghijklmnopqrstu'[i / 20 | 0] + 'berg;Greta;;;', 'FN:Greta Musterberg', 'UID:gross-' + i, 'TEL;TYPE=CELL:+49 170 55' + String(10000 + i), ...(extra[i] ? [extra[i]] : []), 'END:VCARD'].join('\r\n'));
  karten.push('BEGIN:VCARD\r\nVERSION:4.0\r\nKIND:org\r\nN:Ruderclub Quellwasser;;;;\r\nFN:Ruderclub Quellwasser\r\nORG:Ruderclub Quellwasser\r\nUID:gross-org\r\nEND:VCARD');
  const text = karten.join('\r\n') + '\r\n';
  for (const [nm, opt] of [['Mac', {}], ['iPhone', { viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true }]]) {
    const { ctx, pg, errs } = await page(opt);
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1200);
    const shot = async n => { if (process.env.SHOTS) await pg.screenshot({ path: process.env.SHOTS + '/' + n + '-' + nm.toLowerCase() + '.png' }); };
    const auf = async () => { await pg.evaluate(() => { const A = KB_TEST_API; A.U().view = 'pruefen'; A.render(); }); await pg.locator('[data-act="importOpen"], [data-act="imOpenTab"]').first().evaluate(el => { el.dataset.act = 'imOpenTab'; el.dataset.k = 'vcard'; el.click(); });
      await pg.setInputFiles('#im-file', { name: 'Gross.vcf', mimeType: 'text/vcard', buffer: Buffer.from(text) }); await pg.waitForFunction(() => /gefunden/.test(document.querySelector('#im-vcf').textContent), null, { timeout: 10000 }); };
    await auf(); ok(/„Gross\.vcf“: 421 Kontakte gefunden/.test(await pg.innerText('#im-vcf')) && !(await pg.locator('#im-t').isVisible()), nm + ': zeigt sofort, was in der Datei steht'); await shot('vcard-gross-bereit');
    ok(await pg.evaluate(() => document.documentElement.scrollWidth <= innerWidth), nm + ': ragt nicht über den Rand');
    const n0 = await pg.evaluate(() => KB_TEST_API.S().vorg.length);
    // Abbrechen gleich nach dem Start lässt nichts zurück
    await pg.evaluate(() => { document.querySelector('.modal [data-act="imDo"]').click(); document.querySelector('.modal [data-act="close"]').click(); }); await pg.waitForTimeout(500);
    ok(await pg.evaluate(() => KB_TEST_API.S().vorg.length) === n0, nm + ': Abbrechen lässt nichts zurück');
    await auf(); await pg.evaluate(() => { window.LAUF = []; new MutationObserver(() => { const t = document.querySelector('#im-lauf-t'); if (t) LAUF.push(t.textContent); }).observe(document.body, { childList: true, subtree: true, characterData: true }); });
    const t0 = Date.now(); await pg.click('.modal [data-act="imDo"]'); await pg.waitForFunction(() => !document.querySelector('.modal'), null, { timeout: 30000 }); const s = (Date.now() - t0) / 1000;
    ok(s < 20, nm + ': 421 Kontakte in ' + s.toFixed(1) + ' s'); ok((await pg.evaluate(() => LAUF)).some(t => / von 421 Kontakten geprüft/.test(t)), nm + ': Fortschritt sichtbar');
    await pg.waitForTimeout(500);
    const r = await pg.evaluate(n => { const l = KB_TEST_API.S().vorg.slice(n), u = i => l.find(v => v.rec.uid === 'gross-' + i), nz = i => u(i).rec.felder.notiz; return { n: l.length, a: nz(5), b: nz(6), foto: (u(7).foto || '').slice(0, 11), adr: u(8).rec.adressen[0].wert, org: u('org').ziel, zelle: Math.max(...l.map(v => JSON.stringify(v).length)) }; }, n0);
    ok(r.n === 421, nm + ': alle Einträge im Eingang'); ok(r.a === 'Kennt Tante Hilde\n\nSpielt Cello', nm + ': Leerzeilen gekürzt, Text vollständig');
    ok(r.b.split('Mag Rosen').length === 2 && ['Abgleich', 'mittwochs im Ruderverein', 'Nur einmal am Ende'].every(x => r.b.includes(x)), nm + ': wiederholter Absatz einmal, nichts fehlt');
    ok(/^data:image/.test(r.foto), nm + ': Foto aus BusyContacts lesbar'); ok(/^Am Anger 9, Hinterhaus, 01067 Dresden/.test(r.adr), nm + ': mehrzeilige Adresse in einer Zeile: ' + r.adr); ok(r.org === 'neu-org', nm + ': KIND:org ist eine Organisation');
    ok(/2 sehr lange Notizen/.test(await pg.locator('.trbericht').innerText()), nm + ': Bericht nennt die gekürzte Notiz');
    // Excel-Zelle: übergroßer Vorgang bleibt speicherbar, Vorschläge bleiben vollständig
    const z = await pg.evaluate(() => { const T = KB_STORE_TEST, w = 'x'.repeat(9000), row = T.toRow({ id: 'V-1', roh: { art: 'vcard', t: 'y'.repeat(11000) }, rec: { felder: { notiz: w } }, items: [{ id: 'i1', neu: w, roh: 'z'.repeat(9000) }] }, [['id', 'ID']], {}); const o = JSON.parse(row[1]); return [row[1].length, o.items[0].neu.length, !!o.roh]; });
    ok(z[0] <= 32000 && z[1] === 9000 && !z[2], nm + ': übergroßer Vorgang passt in eine Excel-Zelle ' + z);
    ok(errs.length === 0, nm + ': keine Fehler im Browser ' + errs.join(' | ')); await ctx.close();
  }
};
