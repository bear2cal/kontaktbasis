/* Eingang: Korrekturen in den Feldern gehen nie verloren (Wunsch 28.12.2026).
 * Sie bleiben beim Neuzeichnen stehen, werden gespeichert und stehen auch nach dem Übernehmen da. */
module.exports = async ({ page, ok, BASE, ohneGrp }) => {
  console.log('84. Eingang: Korrekturen bleiben sichtbar und werden gespeichert');
  for (const [nm, opt] of [['Mac', {}], ['iPhone', { viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true }]]) {
    const { ctx, pg, errs } = await page(opt);
    await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1500);
    const U = (f, a) => pg.evaluate(f, a);
    const neu = async (rec, ziel, quelle) => { const id = await U(([rec, ziel, quelle]) => { const A = KB_TEST_API, u = A.U(); const v = A.mkVorg(rec, quelle || 'Text', 'x'); if (ziel) { v.ziel = ziel; v.zielFest = true; v.items = v.items.filter(i => i.kind !== 'name' && i.kind !== 'person'); } u.view = 'pruefen'; location.hash = 'pruefen'; u.vOpen = v.id; A.render(); return v.id; }, [rec, ziel, quelle]); await pg.waitForTimeout(250); return id; };
    const card = id => pg.locator('#vorg-' + id).first();
    const feld = (id, w) => U(([id, w]) => { const v = KB_TEST_API.S().vorg.find(v => v.id === id); const i = v.items.find(i => String(i.neu) === w && i.kind !== 'gleich'); return '#vi-' + id + '-' + i.id; }, [id, w]);
    const neuZeichnen = () => U(() => KB_TEST_API.render());
    // Tippen ohne das Feld zu verlassen: so kommt es auf dem iPhone an, wenn gleich danach ein Knopf getippt wird
    const tippe = (sel, w) => U(([s, w]) => { const e = document.querySelector(s); e.value = w; e.dispatchEvent(new Event('input', { bubbles: true })); }, [sel, w]);
    const kw = o => U(o => KB_TEST_API.S().kw.filter(k => k.owner === o && k.status === 'aktiv').map(k => k.wert), o);

    // Vorhandene Person: E-Mail, Telefon, Adresse und Geburtstag korrigieren
    const p = await U(() => KB_TEST_API.S().per[0].id);
    let id = await neu({ vorname: 'Karla', nachname: 'Korrektur', famNo: true, emails: [{ typ: 'geschäftlich', wert: 'karla@beispeil.de' }, { typ: 'sonstige', wert: 'zweite@beispiel.de' }], phones: [{ art: 'Mobil', typ: 'geschäftlich', wert: '+49 171 5550001' }], adressen: [{ typ: 'geschäftlich', wert: 'Musterweg 1, 01067 Dresden' }], geburtstag: '1971-03-04', tage: [{ art: 'Namenstag', label: '', datum: '2020-05-06' }] }, p);
    let c = card(id); const mail = await feld(id, 'karla@beispeil.de'), tel = await feld(id, '+49 171 5550001'), adr = await feld(id, 'Musterweg 1, 01067 Dresden'), geb = await feld(id, '04.03.1971'), tag = await feld(id, '06.05.2020');
    await pg.fill(mail, 'karla@beispiel.de'); await pg.locator(mail).blur(); await neuZeichnen();
    ok(await pg.inputValue(mail) === 'karla@beispiel.de', nm + ': korrigierte E-Mail steht nach dem Neuzeichnen noch da');
    await tippe(tel, '+49 171 5550002'); await tippe(adr, 'Musterweg 12, 01067 Dresden'); await tippe(geb, '05.03.1971'); await tippe(tag, '07.05.2020');
    await c.locator('.vi', { has: pg.locator(await feld(id, 'zweite@beispiel.de')) }).locator('[data-act="vDrop"]').click(); await pg.waitForTimeout(200);
    ok(await pg.inputValue(tel) === '+49 171 5550002' && await pg.inputValue(adr) === 'Musterweg 12, 01067 Dresden' && await pg.inputValue(geb) === '05.03.1971' && await pg.inputValue(tag) === '07.05.2020', nm + ': Telefon, Adresse und Daten bleiben, wenn eine andere Zeile verworfen wird');
    await c.locator('.vi', { has: pg.locator(mail) }).locator('[data-act="vTake"]').click(); await pg.waitForTimeout(250);
    ok((await kw(p)).includes('karla@beispiel.de') && !(await kw(p)).includes('karla@beispeil.de'), nm + ': korrigierte E-Mail ist gespeichert');
    { const t = await c.locator('.vi.übernommen').first().innerText(); ok(/karla@beispiel\.de/.test(t) && !/beispeil/.test(t), nm + ': übernommene Zeile zeigt den korrigierten Wert'); }
    // Vorgang verlassen und zurück, dann alles übernehmen
    const id2 = await neu({ vorname: 'Zwischen', nachname: 'Durch', famNo: true, emails: [{ typ: 'privat', wert: 'zd@beispiel.de' }] });
    await pg.locator(`[data-act="vOpen"][data-v="${id}"]`).first().click(); await pg.waitForTimeout(250);
    ok(await pg.inputValue(tel) === '+49 171 5550002', nm + ': Korrektur übersteht den Wechsel zu einem anderen Vorgang');
    await card(id).locator('[data-act="vTakeAll"]').click(); await ohneGrp(pg); await pg.waitForTimeout(300);
    { const k = await kw(p), x = await U(p => { const o = KB_TEST_API.S().per.find(x => x.id === p); return [o.geburtstag, (o.tage || []).filter(t => t.art === 'Namenstag').map(t => t.datum).pop()]; }, p);
      ok(k.includes('+49 171 5550002') && !k.includes('+49 171 5550001') && k.includes('Musterweg 12, 01067 Dresden'), nm + ': „Übernehmen“ für alle nimmt Telefon und Adresse korrigiert');
      ok(x[0] === '1971-03-05' && x[1] === '2020-05-07', nm + ': Geburtstag und Namenstag korrigiert gespeichert ' + x.join(' ')); }
    await U(id2 => { const S = KB_TEST_API.S(); S.vorg = S.vorg.filter(v => v.id !== id2); }, id2);

    // Feld geleert: keine leere Angabe speichern
    id = await neu({ vorname: 'Leo', nachname: 'Leer', famNo: true, emails: [{ typ: 'sonstige', wert: 'leer@beispiel.de' }] }, p); const leer = await feld(id, 'leer@beispiel.de');
    await pg.fill(leer, ''); await card(id).locator('.vi', { has: pg.locator(leer) }).locator('[data-act="vTake"]').click(); await pg.waitForTimeout(200);
    ok(!(await kw(p)).some(w => !w), nm + ': geleertes Feld speichert keine leere Angabe'); await U(id => { const S = KB_TEST_API.S(); S.vorg = S.vorg.filter(v => v.id !== id); }, id);

    // „Betrifft“ ändern: Korrektur und Kategorie kommen mit
    id = await neu({ vorname: 'Wanda', nachname: 'Wechsel', famNo: true, emails: [{ typ: 'privat', wert: 'wanda@falsch.de' }] });
    await pg.fill(await feld(id, 'wanda@falsch.de'), 'wanda@richtig.de'); await card(id).locator('.vi-katsel').first().selectOption('sonstige'); await pg.waitForTimeout(150);
    await U(([id, p]) => { const e = document.getElementById('vz-' + id); e.value = p; e.dispatchEvent(new Event('change', { bubbles: true })); }, [id, p]); await pg.waitForTimeout(250);
    ok(await pg.inputValue(await feld(id, 'wanda@falsch.de')) === 'wanda@richtig.de' && await card(id).locator('.vi-katsel').first().inputValue() === 'sonstige', nm + ': Korrektur und Kategorie bleiben bei anderem „Betrifft“');
    await U(id => { const S = KB_TEST_API.S(); S.vorg = S.vorg.filter(v => v.id !== id); }, id);

    // Person → Haushalt → Nicht aufteilen
    id = await neu({ vorname: 'Ida und Max', nachname: 'Pendel', famNo: true, emails: [{ typ: 'privat', wert: 'pendel@falsch.de' }] });
    await pg.fill(await feld(id, 'pendel@falsch.de'), 'pendel@richtig.de'); await card(id).locator('[data-act="vArt"][data-m="F"]').click(); await pg.waitForTimeout(250);
    const w = '#vorg-' + id + ' [id^="vf-w-"]'; ok(await pg.locator(w).first().inputValue() === 'pendel@richtig.de', nm + ': Korrektur bleibt beim Wechsel zum Haushalt');
    // Haushalt: jede Eingabe übersteht das Neuzeichnen
    await tippe(w, 'pendel@neu.de'); await pg.fill(`#vf-pg-${id}-0`, '01.02.1980'); await pg.selectOption(`#vf-pk-${id}-1`, '1'); await pg.selectOption(`#vf-pa-${id}-0`, 'Divers');
    await pg.locator('#vorg-' + id + ' [id^="vf-to-"]').first().selectOption('0'); await pg.fill(`#vf-add-${id}`, 'Ole 2019'); await pg.locator(`#vf-add-${id}`).blur(); await neuZeichnen();
    { const v = await U(([id, w]) => [document.querySelector(w).value, ...['pg-' + id + '-0', 'pk-' + id + '-1', 'pa-' + id + '-0', 'add-' + id].map(x => document.getElementById('vf-' + x).value), document.querySelector('#vorg-' + id + ' [id^="vf-to-"]').value], [id, w]);
      ok(v.join('|') === 'pendel@neu.de|01.02.1980|1|Divers|Ole 2019|0', nm + ': Haushalt: alle Eingaben bleiben stehen ' + v.join('|')); }
    await card(id).locator('[data-act="famAsOne"]').click(); await pg.waitForTimeout(250);
    ok(await pg.inputValue(await feld(id, 'pendel@falsch.de')) === 'pendel@neu.de', nm + ': „Nicht aufteilen“ behält die Korrektur');
    await card(id).locator('[data-act="vArt"][data-m="F"]').click(); await pg.waitForTimeout(250); await card(id).locator('[data-act="famTake"]').click(); await ohneGrp(pg); await pg.waitForTimeout(300);
    ok(await U(() => { const S = KB_TEST_API.S(); return S.kw.some(k => k.wert === 'pendel@neu.de' && k.status === 'aktiv') && !S.kw.some(k => k.wert === 'pendel@falsch.de'); }), nm + ': Haushalt speichert den korrigierten Wert');

    // Bekannt veralteter Wert, korrigiert: gilt als aktuell
    await U(p => { const S = KB_TEST_API.S(); S.kw.push({ id: 'K-TESTALT', owner: p, art: 'E-Mail', typ: 'Schule', wert: 'ganz@alt.de', status: 'archiviert', bis: '2020-01-01', bev: false }); }, p);
    id = await neu({ vorname: 'Vera', nachname: 'Veraltet', famNo: true, emails: [{ typ: 'Schule', wert: 'ganz@alt.de' }] }, p);
    { const s = await U(id => { const v = KB_TEST_API.S().vorg.find(v => v.id === id), i = v.items.find(i => i.neu === 'ganz@alt.de'); delete i.ent; i.status = 'offen'; i.mode = 'archiv'; i.schonAlt = true; v.entAus = true; v.status = 'offen'; KB_TEST_API.U().vOpen = id; KB_TEST_API.render(); return '#vi-' + id + '-' + i.id; }, id);
      await pg.fill(s, 'ganz@neu.de'); await card(id).locator('.vi', { has: pg.locator(s) }).locator('[data-act="vTake"]').click(); await pg.waitForTimeout(250);
      ok((await kw(p)).includes('ganz@neu.de'), nm + ': korrigierter Wert einer veralteten Angabe wird aktuell gespeichert'); }

    // Neuimport derselben Quelle fragt nach der Korrektur nicht erneut
    id = await neu({ vorname: 'Karla', nachname: 'Korrektur', famNo: true, emails: [{ typ: 'geschäftlich', wert: 'karla@beispeil.de' }] }, p);
    ok(await U(([id, p]) => { const A = KB_TEST_API, v = A.S().vorg.find(v => v.id === id); A.entZu(v); return !v.items.some(i => i.status === 'offen' && i.neu === 'karla@beispeil.de'); }, [id, p]), nm + ': Neuimport bringt den falschen Wert nicht wieder');
    ok(errs.length === 0, nm + ': keine Fehler im Browser ' + errs.join(' | ')); await ctx.close(); }
};
