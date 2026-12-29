/* Prüfungen zum Abgleich mit Google Kontakte und Outlook (tools/abgleich.js) und zur Verlusterkennung beim Import.
 * Läuft in run.js mit; einzeln: node abgleich.js */
const { MockWB, attach } = require('./mockgraph.js');
const { MockPeople, attachPeople, MockOutlook, attachOutlook } = require('./mockkontakte.js');
const { MockGoogle, attachGoogle } = require('./mockgoogle.js');
const PNG = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';

module.exports = async ({ page, ok, BASE }) => {
  console.log('K1. Verlusterkennung beim Import und Umwandlung für Google und Outlook ohne Verlust');
  let demo;
  { const { ctx, pg, errs } = await page(); await pg.goto(BASE + '?demo=1&test=1'); await pg.waitForTimeout(1300);
    demo = await pg.evaluate(() => JSON.parse(JSON.stringify(KB_TEST_API.S())));
    const r = await pg.evaluate(() => { const A = KB_TEST_API, S = A.S(), out = {}; const p = S.per[0]; p.notiz = 'Übernachtet gern bei „Müller’s“ – Schlüssel liegt im blauen Haus, bitte vorher anrufen, weil der Hund sonst bellt. Zweite Zeile.'; p.funktion = 'Geschäftsführerin';
      const V = { unverändert: t => t, 'Bezeichnungen weg': t => t.replace(/item\d+\.X-ABLabel:.*\n/g, ''), 'Leerzeichen und Zeilen': t => t.replace(/NOTE:(.*)/, (m, x) => 'NOTE:' + x.replace(/ /g, '  ') + '\\n'), 'Großschreibung': t => t.replace(/^(TITLE|NICKNAME):(.*)$/gm, (m, a, b) => a + ':' + b.toUpperCase()),
        'Umlaute als ?': t => t.replace(/^(TITLE|NOTE):(.*)$/gm, (m, a, b) => a + ':' + b.replace(/[äöüÜ„“’–]/g, '?')), 'Notiz gekürzt': t => t.replace(/NOTE:(.{90}).*/, 'NOTE:$1'), Nummernform: t => t.replace(/^(.*TEL[^:]*:)(.*)$/gm, (m, a, b) => a + b.replace(/ /g, '-')) };
      for (const [n, f] of Object.entries(V)) { const l = out[n] = []; [...S.per, ...S.org].forEach(x => { const n0 = S.vorg.length, v = A.mkVorg(A.parseVcard(f(A.toVcard(x.id)))[0], 'Apple Kontakte', '', 'T'); (v.items || []).filter(i => i.status === 'offen').forEach(i => l.push(x.id + ' ' + i.label + ' ' + i.neu)); S.vorg.length = n0; }); }
      const n0 = S.vorg.length, rec = A.parseVcard(A.toVcard(p.id).replace(/TITLE:.*/, 'TITLE:Vorständin'))[0], v = A.mkVorg(rec, 'Apple Kontakte', '', 'T'); out.echt = v.items.filter(i => i.status === 'offen').map(i => i.label); S.vorg.length = n0; return out; });
    for (const [n, l] of Object.entries(r)) if (n !== 'echt') ok(l.length === 0, 'vCard, ' + n + ': keine Rückfrage ' + l.slice(0, 4).join(' | '));
    ok(r.echt.length === 1, 'vCard: echte Änderung wird weiter gefragt (' + r.echt.join(', ') + ')');
    const rund = await pg.evaluate(() => { const A = KB_TEST_ABGLEICH, S = KB_TEST_API.S(), out = []; const kw = (art, typ, wert, x) => S.kw.push(Object.assign({ id: 'K-t' + S.kw.length, owner: 'P-001', art, typ, wert, status: 'aktiv' }, x));
      kw('Mobil', 'geschäftlich', '+49 170 1112223'); kw('Adresse', 'dienstlich', '221B Baker Street, London NW1 6XE, Vereinigtes Königreich'); kw('Telefon', 'Zentrale', '+41 44 668 18 00'); kw('Telefon', 'privat', '+41 44 668 18 00'); kw('Adresse', 'privat', 'Hinterhaus 3'); ['Schule', 'privat', 'sonstige', 'geschäftlich'].forEach((t, i) => kw('E-Mail', t, i + 'x@schule.example')); kw('E-Mail', 'privat', 'alt@web.example', { status: 'archiviert' });
      S.per[0].notiz = 'Eins: zwei\n\nDrei'; S.per[0].geburtstag = '1900-02-29'; S.per[0].gebOJ = true;
      const soll = A.soll(), g = new Set(soll.flatMap(k => k.a.filter(a => a.f === 'grp').map(a => a.v)));
      soll.forEach(k => { const w = A.stand(k.a), z = k.a.filter(a => a.f === 'grp').map(a => a.v); if (A.stand(A.vonGoogle(A.zuGoogle(k.a.filter(a => a.f !== 'grp')), z)) !== w) out.push('Google ' + k.id); if (A.stand(A.vonOutlook(A.zuOutlook(k.a, k.id), k.id, g)) !== w) out.push('Outlook ' + k.id); }); return { n: soll.length, out }; });
    ok(rund.n > 15 && !rund.out.length, rund.n + ' Kontakte ohne Verlust zu Google und Outlook und zurück ' + rund.out.join(', '));
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | ')); await ctx.close(); }

  await Promise.all(['g', 'o'].map(async ds => { const zeilen = [], sag = t => zeilen.push(() => console.log(t)), ok0 = ok; { const ok = (c, m) => zeilen.push(() => ok0(c, m)); try {
    const nm = ds === 'g' ? 'Google' : 'Outlook'; sag((ds === 'g' ? 'K2' : 'K3') + '. Abgleich mit ' + nm);
    const wb = new MockWB(), D = ds === 'g' ? new MockPeople() : new MockOutlook(); const { ctx, pg, errs, outside } = await page(); await attach(pg, wb); await (ds === 'g' ? attachPeople(pg, D) : attachOutlook(pg, D));
    await pg.addInitScript(() => { window.KB_TEST_TOKEN = 't'; localStorage.setItem('kb-mappe-v2', JSON.stringify({ driveId: 'D1', itemId: 'ITEM1', name: 'Kontaktbasis_Test.xlsx', parentId: 'ROOT' })); });
    // Eigene Kontakte der Person: dürfen nie verändert werden
    const eigen = ds === 'g' ? D.neu({ names: [{ givenName: 'Gustav', familyName: 'Googlemann' }], phoneNumbers: [{ value: '+49 30 1', type: 'home' }], memberships: [] }) : D.neu({ givenName: 'Miriam', surname: 'Brandt', homePhones: ['+49 30 1'], categories: ['Rot'] });
    const eigen0 = JSON.stringify(D.per.get(eigen.resourceName || eigen.id));
    await pg.goto(BASE); await pg.waitForTimeout(1200);
    await pg.evaluate(async ([d, png]) => { const S = KB_TEST_API.S(); Object.keys(d).forEach(k => { if (!['users', 'log'].includes(k)) S[k] = d[k]; }); S.vorg = []; S.bild = [{ id: 'P-002', bild: png }]; S.per.find(p => p.id === 'P-001').notiz = 'Mag Tee'; KB_STORE.schedule(S); await KB_STORE.flush(); }, [demo, PNG]);
    const konten = async () => { await pg.evaluate(() => { const U = KB_TEST_API.U(); U.view = 'einstellungen'; U.stab = 'konten'; KB_TEST_API.render(); }); await pg.waitForTimeout(150); };
    const ruhe = async () => { for (let i = 0; i < 100; i++) { await pg.waitForTimeout(100); if (await pg.evaluate(() => !KB_TEST_ABGLEICH.AL().an).catch(() => false)) break; } await pg.waitForTimeout(150); };
    const ab = async () => { await pg.evaluate(() => localStorage.removeItem('kb-google-frisch')); await konten(); await pg.click(`[data-act="abJetzt"][data-ds="${ds}"]`); await pg.waitForTimeout(700); await ruhe(); await pg.waitForTimeout(200); const f = await pg.evaluate(ds => (KB_TEST_ABGLEICH.AL().f[ds] || {}).t, ds); if (f) sag('    Fehler: ' + f); };
    const res = () => pg.evaluate(ds => { const S = KB_TEST_API.S(), v = S.vorg.filter(v => v.sync && v.status === 'offen'); return Object.assign({}, S['abg' + ds].res, { n: S['abg' + ds].n, vorg: v.map(v => v.ziel + ':' + v.items.filter(i => i.status === 'offen').map(i => i.label + '=' + i.neu).join(',')) }); }, ds);
    const schreib = () => D.rufe.filter(r => /Create|Update|Delete|^P(OST|ATCH|UT) \/me|^DELETE/.test(r)).length;
    // Einrichten
    await konten(); await pg.click(`[data-act="abEin"][data-ds="${ds}"]`); await pg.waitForTimeout(200);
    if (ds === 'g') { await pg.fill('#g-mail', 'keine Adresse'); await pg.click('[data-act="abVerbG"]'); ok(await pg.locator('#g-mail').count() === 1 && await pg.locator('#g-id').count() === 0, 'nur die Google-Adresse wird gefragt, eine falsche Eingabe wird erkannt');
      await pg.fill('#g-mail', 'test@example.org'); await pg.click('[data-act="abVerbG"]'); }
    else await pg.click('[data-act="abVerbO"]');
    await pg.waitForSelector('#abVor', { timeout: 9000 });
    if (ds === 'g') ok(D.anmeldungen.length === 1 && D.anmeldungen[0].login_hint === 'test@example.org' && !/access_token/.test(pg.url()), 'Anmeldung bei Google per Weiterleitung, Zugang steht nicht in der Adresse');
    ok(D.per.size === 1 && schreib() === 0, 'vor der Bestätigung wird nichts geschrieben'); const vt = await pg.locator('#abVor').innerText(); ok(ds === 'g' ? /nur bei Google/.test(vt) : /bleibt unberührt/.test(vt) && /dort doppelt/.test(vt), 'Vorschau nennt eigene und gleichnamige Kontakte'); if (ds === 'g') await pg.uncheck('#abHol');
    if (process.env.SHOTS) await pg.screenshot({ path: process.env.SHOTS + '/vorschau-' + ds + '.png' });
    if (ds === 'o') D.drossel = 3;
    await pg.click('[data-act="abLos"]'); await pg.waitForTimeout(500); await ruhe(); let r = await res();
    ok(r.neu === r.n && D.per.size === r.n + 1 && !r.fehl.length, r.neu + ' Kontakte übertragen ' + JSON.stringify(r.fehl.slice(0, 2)));
    const hh = await pg.evaluate(() => KB_TEST_API.S().fam.find(f => KB_TEST_API.S().per.filter(p => p.famId === f.id).length > 1).id); ok(!!D.id(hh), 'Haushalt ist ein eigener Kontakt');
    if (ds === 'g') ok(D.grp.some(g => g.name === 'ABC Kontakte') && D.id('P-001').memberships.length > 2, 'Gruppen als Labels zugeordnet'); else ok(D.id('P-001').categories.includes('ABC Kontakte') && /Namenstag: 15\.08\./.test(D.id('P-001').personalNotes) && /^Mag Tee\n/.test(D.id('P-001').personalNotes), 'Gruppen als Kategorien, Namenstag steht lesbar in der Notiz');
    ok(ds === 'g' ? !!D.id('P-002').photos : D.fotos[D.id('P-002').id], 'Bild übertragen');
    await konten(); if (process.env.SHOTS) await pg.locator('#abPanel-' + ds).screenshot({ path: process.env.SHOTS + '/panel-' + ds + '.png' });
    let n0 = schreib(); await ab(); r = await res(); ok(schreib() === n0 && !r.vorg.length, 'zweiter Abgleich: nichts zu tun, keine Vorschläge ' + r.vorg.join(' | '));

    // Rückkehr nach der Zustimmung bei Microsoft: der Zugang wird erst jetzt geholt
    if (ds === 'o') { const l0 = await pg.evaluate(() => { const l = KB_TEST_API.S().abgo.last; localStorage.removeItem('kb-ms-kontakte'); sessionStorage.setItem('kb-ms-weg', '{}'); return l; }); await pg.reload(); await pg.waitForTimeout(1500); await ruhe();
      ok(await pg.evaluate(l => KB_TEST_API.U().stab === 'konten' && !KB_TEST_ABGLEICH.AL().f.o && KB_TEST_API.S().abgo.last !== l, l0), 'nach der Zustimmung bei Microsoft läuft der Abgleich weiter'); }

    // Verluste: alles, was andere Programme gern kaputtmachen, darf keine Frage auslösen
    const kaputt = () => { D.per.forEach(p => { if (p === D.per.get(eigen.resourceName || eigen.id)) return;
      if (ds === 'g') { delete p.events; delete p.relations; delete p.userDefined; (p.phoneNumbers || []).forEach(x => { x.type = 'other'; x.value = x.value.replace(/ /g, ''); }); (p.addresses || []).forEach(a => { delete a.country; delete a.type; }); if (p.biographies) p.biographies[0].value = p.biographies[0].value.replace(/ /g, '\u00a0') + '\n'; }
      else { p.personalNotes = (p.personalNotes || '').replace(/\n--- Weitere[\s\S]*$/, '\n'); (p.homePhones || []).forEach((x, i, l) => { l[i] = x.replace(/ /g, ''); }); } }); };
    kaputt(); await ab(); r = await res(); ok(r.vorg.length === 0 && r.verl > 15, 'Verlorenes wird still wiederhergestellt: ' + r.verl + ' Angaben, keine Frage ' + r.vorg.slice(0, 5).join(' | '));
    const p1 = D.id('P-001'); ok(ds === 'g' ? (p1.events || []).some(e => e.type === 'Namenstag') && p1.relations.length > 1 : /Namenstag: 15\.08\./.test(p1.personalNotes), 'Namenstag steht dort wieder');
    // Ein Dienst, der etwas nie behält, führt nicht zu endlosem Schreiben
    D.umformen = ds === 'g' ? p => { delete p.relations; } : c => { if (c.nickName) c.nickName = c.nickName.toUpperCase(); }; await pg.evaluate(() => { KB_TEST_API.S().per[1].funktion = 'Neu'; }); D.per.forEach(p => D.umformen(p)); for (let i = 0; i < 2; i++) await ab(); n0 = schreib(); await ab(); r = await res(); ok(schreib() === n0 && !r.vorg.length, 'Unhaltbares wird gemerkt und nicht endlos neu geschrieben ' + (schreib() - n0) + ' ' + r.vorg.join('|')); D.umformen = null;

    // Echte Änderungen dort: Namenstag, Telefon, Notiz, neue E-Mail, gelöschte Adresse
    const vorher = await pg.evaluate(() => JSON.stringify(KB_TEST_API.S().per[0]) + JSON.stringify(KB_TEST_API.S().kw));
    if (ds === 'g') { const p = D.id('P-001'); p.events.find(e => e.type === 'Namenstag').date = { month: 9, day: 12 }; p.phoneNumbers[0].value = '+49 151 7777777'; p.biographies[0].value = 'Mag Kaffee'; p.emailAddresses.push({ value: 'neu@example.org', type: 'home' }); D.id('P-005').emailAddresses = []; D.id(hh).names[0].familyName = 'Brandt-Neu'; }
    else { const p = D.id('P-001'); p.personalNotes = p.personalNotes.replace('Namenstag: 15.08.', 'Namenstag: 12.09.').replace('Mag Tee', 'Mag Kaffee'); p.mobilePhone = '+49 151 7777777'; p.emailAddresses.push({ address: 'neu@example.org' }); D.id('P-005').emailAddresses = []; D.id(hh).surname = 'Brandt-Neu'; }
    await ab(); r = await res(); const v1 = r.vorg.find(x => x.startsWith('P-001')) || '';
    ok(/Namenstag=12\.09\./.test(v1) && /Mobil=\+49 151 7777777/.test(v1) && /Notiz=Mag Kaffee/.test(v1) && /E-Mail=neu@example\.org/.test(v1) && v1.split('=').length === 5, 'echte Änderungen als Vorschlag im richtigen Feld: ' + v1);
    ok(r.vorg.some(x => /^P-005:E-Mail=dort gelöscht$/.test(x)) && r.vorg.some(x => x === hh + ':Nachname=Brandt-Neu') && r.vorg.length === 3, 'Gelöschtes wird nachgefragt, Haushalt richtig zugeordnet ' + r.vorg.join(' | '));
    ok(await pg.evaluate(() => JSON.stringify(KB_TEST_API.S().per[0]) + JSON.stringify(KB_TEST_API.S().kw)) === vorher, 'ohne Entscheidung ändert sich in ABC Kontakte nichts');
    ok(JSON.stringify(D.id('P-001')).includes('Kaffee') && JSON.stringify(D.id('P-001')).includes('7777777'), 'und dort wird nichts überschrieben'); await ab(); ok((await res()).vorg.length === 3, 'keine doppelten Vorgänge');
    await pg.evaluate(() => { const U = KB_TEST_API.U(); U.vOpen = KB_TEST_API.S().vorg.find(v => v.sync && v.ziel === 'P-001').id; location.hash = 'eingang'; }); await pg.waitForTimeout(500); if (process.env.SHOTS) await pg.screenshot({ path: process.env.SHOTS + '/eingang-' + ds + '.png', fullPage: true });
    // Notiz verwerfen, Rest übernehmen; E-Mail von P-005 behalten
    await pg.evaluate(() => { const A = KB_TEST_API, S = A.S(), v = S.vorg.find(v => v.sync && v.ziel === 'P-001'); const n = v.items.find(i => i.label === 'Notiz'); document.querySelector(`[data-act="vDrop"][data-i="${n.id}"]`).click(); v.items.filter(i => i.status === 'offen').forEach(i => A.takeItem(v, i, true)); const h = S.vorg.find(v => v.sync && /^F-/.test(v.ziel)); A.takeItem(h, h.items[0], true); const w = S.vorg.find(v => v.sync && v.ziel === 'P-005'); A.U().vOpen = w.id; A.render(); }); await pg.waitForTimeout(300);
    if (process.env.DBG) { sag(await pg.evaluate(() => JSON.stringify([KB_TEST_API.S().vorg.map(v => [v.id, v.ziel, v.status, v.items.map(i => i.label + i.status)]), KB_TEST_API.S().fam[0].name]))); await pg.screenshot({ path: '/tmp/dbg-' + ds + '.png' }); } await pg.locator('.vi [data-act="vDrop"]', { hasText: 'Behalten' }).first().click({ timeout: 4000 }); await pg.waitForTimeout(300);
    const s = await pg.evaluate(hh => { const S = KB_TEST_API.S(), p = S.per[0], a = S.kw.filter(k => k.owner === 'P-001'); return { nt: p.tage.map(t => t.art + t.datum).join(), notiz: p.notiz, tel: a.filter(k => k.art === 'Mobil').map(k => k.wert + k.status).join(), mail: a.some(k => k.wert === 'neu@example.org' && k.status === 'aktiv'), h: S.fam.find(f => f.id === hh).name }; }, hh);
    ok(s.nt === 'Namenstag1900-09-12' && s.notiz === 'Mag Tee' && /7777777aktiv/.test(s.tel) && /archiviert/.test(s.tel) && s.mail && s.h === 'Brandt-Neu', 'übernommen im richtigen Feld, alte Nummer veraltet, Verworfenes nicht ' + JSON.stringify(s));
    await ab(); r = await res(); const nach = JSON.stringify(D.id('P-001')); ok(!r.vorg.length && /Mag Tee/.test(nach) && !/Kaffee/.test(nach) && (ds === 'g' ? D.id('P-005').emailAddresses.length > 0 : D.id('P-005').emailAddresses.length > 0), 'Entscheidungen gelten danach auch dort, nichts wird erneut gefragt ' + r.vorg.join(' | '));

    // Änderung und Löschen in ABC Kontakte, dort geänderter Kontakt bleibt; Kontakt dort gelöscht
    await pg.evaluate(() => { const S = KB_TEST_API.S(); S.per.find(p => p.id === 'P-002').spitzname = 'Jo'; S.per = S.per.filter(p => p.id !== 'P-012' && p.id !== 'P-013'); }); const weg = D.id('P-004'); D.per.delete(weg.resourceName || weg.id); if (ds === 'g') D.id('P-013').names[0].givenName = 'Mirjam-X'; else D.id('P-013').givenName = 'Mirjam-X';
    await ab(); r = await res(); ok(JSON.stringify(D.id('P-002')).includes('"Jo"') && !D.id('P-012') && !!D.id('P-013') && !!D.id('P-004') && r.bleibt.length === 1 && r.del === 1, 'Änderung übertragen, Gelöschtes entfernt, dort Geändertes behalten, dort Gelöschtes wieder da');
    if (ds === 'o') { const c = D.id('P-006'); c.singleValueExtendedProperties = []; n0 = D.per.size; await ab(); ok(D.per.size === n0 && !!D.id('P-006') && !(await res()).vorg.length, 'verlorene Kennung wird aus der Notiz wiedergefunden, kein doppelter Kontakt'); }
    // Viele Löschungen nie von allein
    await pg.evaluate(async ds => { localStorage.setItem('kb-abgleich-' + ds, JSON.stringify({ auto: true })); const S = KB_TEST_API.S(); window.__per = S.per; S.per = S.per.slice(0, 2); S.org = []; S.fam = S.fam.slice(0, 1); KB_TEST_API.U().view = 'start'; KB_TEST_API.render(); KB_STORE.schedule(S); await KB_STORE.flush(); }, ds); n0 = D.per.size; await pg.waitForTimeout(1500); await ruhe(); r = await res();
    ok(r.wart > 10 && D.per.size >= n0, 'automatisch nach dem Speichern abgeglichen, ' + r.wart + ' Löschungen warten auf ein Ja');
    await ab(); ok(await pg.locator('#abVor').count() === 1, '„Jetzt abgleichen“ zeigt sie vorher'); await pg.click('.scrim [data-act="close"]');
    if (ds === 'g') { // Fehler verständlich melden
      D.fehler = [403, 'People API has not been used in project 1 before or it is disabled.']; await konten(); await pg.click('[data-act="abJetzt"][data-ds="g"]'); await pg.waitForTimeout(500); await ruhe(); ok(/noch nicht eingeschaltet/.test(await pg.locator('#abFehler-g').innerText()), 'fehlende Freischaltung wird erklärt'); }
    // Trennen und dort aufräumen
    await konten(); await pg.click(`[data-act="abTrennen"][data-ds="${ds}"]`); await pg.click('[data-act="abTrennenDo"][data-weg="1"]'); await pg.waitForTimeout(700); await ruhe();
    const rest = [...D.per.values()]; ok(rest.length <= 2 && JSON.stringify(D.per.get(eigen.resourceName || eigen.id)) === eigen0, 'Trennen entfernt nur eigene, unveränderte Kontakte; der Kontakt der Person blieb die ganze Zeit unberührt (' + rest.length + ')');
    ok(await pg.evaluate(ds => { const S = KB_TEST_API.S(); return !S['abg' + ds] && !Object.keys(S).some(k => k.startsWith('abgE' + ds)); }, ds), 'kein Rest der Verbindung in der Mappe');
    const fremd = outside.filter(u => !/openplzapi|nominatim|wikidata|apple-touch-icon|duckduckgo/.test(u)); ok(fremd.length === 0 && errs.length === 0, 'keine fremden Aufrufe, keine Fehler ' + fremd.slice(0, 2).join(' ') + errs.slice(0, 3).join(' | ')); await ctx.close(); } finally { zeilen.forEach(f => f()); } } }));

  await k5({ page, ok, BASE, demo });
  await k6({ page, ok, BASE, demo });

  console.log('K4. Mappe in Google Drive und Google Kontakte mit einem Zugang');
  { const g = new MockGoogle(), D = new MockPeople(); const { ctx, pg, errs } = await page(); await attachPeople(pg, D); await attachGoogle(pg, g);
    await pg.addInitScript(() => { window.KB_TEST_TOKEN = localStorage.getItem('kb-mappe-v2') ? 't' : ''; if (!localStorage.getItem('test-da')) { localStorage.setItem('test-da', '1'); localStorage.setItem('kb-google-zugang', JSON.stringify({ clientId: '123-abc.apps.googleusercontent.com' })); } });
    await pg.goto(BASE + '?test=1'); await pg.waitForTimeout(1200); await pg.click('#kbWelcome [data-act="kbGoogle"]'); await pg.waitForSelector('[data-act="kbGoogleNeu"]', { timeout: 15000 }); await pg.click('[data-act="kbGoogleNeu"]');
    const da = () => pg.waitForFunction(() => window.KB_STORE && KB_STORE.mode === 'graph' && KB_STORE.google && window.KB_TEST_API, null, { timeout: 20000 }); await da(); await pg.waitForTimeout(500);
    await pg.evaluate(async d => { const S = KB_TEST_API.S(); ['per', 'fam', 'org', 'kw'].forEach(k => { S[k] = d[k]; }); KB_STORE.schedule(S); await KB_STORE.flush(); }, demo);
    await pg.evaluate(() => { const U = KB_TEST_API.U(); U.view = 'einstellungen'; U.stab = 'konten'; KB_TEST_API.render(); }); const mail = await pg.evaluate(() => KB_GOOGLE.zugang().email);
    await pg.click('[data-act="abEin"][data-ds="g"]'); await pg.fill('#g-mail', 'anderes@example.org'); await pg.click('[data-act="abVerbG"]'); ok(!!mail && await pg.locator('#g-mail').count() === 1, 'anderes Google-Konto als das der Mappe wird abgewiesen');
    await pg.fill('#g-mail', mail); await pg.click('[data-act="abVerbG"]'); await pg.waitForSelector('#abVor', { timeout: 15000 }); await da(); const l = g.logins.at(-1);
    ok(/auth\/contacts/.test(l.scope) && /drive\.file/.test(l.scope) && await pg.evaluate(() => KB_GOOGLE.hat(...Object.values(KB_GOOGLE.RECHT))), 'ein Zugang für Mappe und Kontakte');
    await pg.click('[data-act="abLos"]'); await pg.waitForFunction(() => { const c = KB_TEST_API.S().abgg; return c && c.last && !KB_TEST_ABGLEICH.AL().an; }, null, { timeout: 30000 });
    const n = await pg.evaluate(() => KB_TEST_API.S().abgg.n); ok(n > 15 && D.per.size === n, n + ' Kontakte übertragen'); await pg.evaluate(() => KB_STORE.flush()); const lg = g.logins.length;
    await pg.reload(); await da(); await pg.waitForTimeout(500); ok(g.logins.length === lg && await pg.evaluate(n => KB_TEST_API.S().abgg.n === n, n), 'nach dem Neuladen ohne neue Anmeldung weiter, Stand liegt in der Mappe');
    await pg.evaluate(() => { const U = KB_TEST_API.U(); U.view = 'einstellungen'; U.stab = 'app'; KB_TEST_API.render(); }); ok(/Google Kontakte/.test(await pg.locator('#dienste').innerText()), 'Abgleich steht unter Online-Dienste');
    ok(errs.length === 0, 'keine Fehler im Browser ' + errs.join(' | ')); await ctx.close(); }
};

// Kontakte, die schon bei Google liegen: verknüpfen, nachfragen oder vorschlagen, nie etwas verlieren
async function k5({ page, ok, BASE, demo }) {
  console.log('K5. Vorhandene und neue Kontakte bei Google');
  const wb = new MockWB(), D = new MockPeople(), { ctx, pg, errs } = await page(); await attach(pg, wb); await attachPeople(pg, D);
  await pg.addInitScript(() => { window.KB_TEST_TOKEN = 't'; localStorage.setItem('kb-mappe-v2', JSON.stringify({ driveId: 'D1', itemId: 'ITEM1', name: 'Kontaktbasis_Test.xlsx', parentId: 'ROOT' })); });
  const n = (v, m) => [{ givenName: v, familyName: m }], tel = (value, type = 'mobile') => [{ value, type }], mail = value => [{ value, type: 'home' }];
  D.grp.push({ resourceName: 'contactGroups/chor', name: 'Chorleute', etag: 'x', groupType: 'USER_CONTACT_GROUP' });
  const inn = g => [{ contactGroupMembership: { contactGroupResourceName: g } }], org = demo.org.find(o => demo.kw.some(k => k.owner === o.id && k.art === 'Telefon' && k.status === 'aktiv')), orgTel = demo.kw.find(k => k.owner === org.id && k.art === 'Telefon' && k.status === 'aktiv').wert;
  const g = {
    jonas: D.neu({ names: n('Jonas', 'Brandt'), emailAddresses: mail('Jonas.Brandt@example.org'), phoneNumbers: tel('+49 170 5550001', 'work'), biographies: [{ value: 'Spielt Tuba' }], userDefined: [{ key: 'Schuhgröße', value: '44' }], organizations: [{ name: 'Tubaverein' }, { name: 'Zweitjob AG', title: 'Berater' }], photos: [{ url: 'https://x/y', metadata: { source: { type: 'CONTACT' } } }], clientData: [{ key: 'fremd', value: '1' }], memberships: inn('contactGroups/chor') }),
    miriam: D.neu({ names: n('Miriam', 'Brandt'), phoneNumbers: tel('+49 30 1', 'home') }),
    leo: D.neu({ names: n('Leo', 'Brandt') }),
    henrike: D.neu({ names: n('Henrike', 'Weber'), emailAddresses: mail('henrike.weber@example.org'), birthdays: [{ date: { year: 1990, month: 1, day: 2 } }] }),
    mama: D.neu({ names: n('Mama', ''), phoneNumbers: tel('+49 160 0000202') }),
    firma: D.neu({ organizations: [{ name: org.name }], phoneNumbers: tel(orgTel.replace(/ /g, ''), 'main') }),
    karl: D.neu({ names: [{ givenName: 'Karl', middleName: 'Theodor', familyName: 'Neuling' }], phoneNumbers: tel('+49 171 9990001'), events: [{ date: { month: 11, day: 4 }, type: 'Namenstag' }], userDefined: [{ key: 'Hund', value: 'Bello' }], urls: [{ value: 'https://a.example', type: 'home' }, { value: 'https://b.example', type: 'work' }], memberships: inn('contactGroups/chor') }),
    erika: D.neu({ names: n('Erika', 'Unbekannt'), phoneNumbers: tel('+49 171 9990002') }) };
  const hier = x => D.per.get(x.resourceName), txt = x => JSON.stringify(hier(x)), alt = Object.fromEntries(Object.entries(g).map(([k, x]) => [k, txt(x)])), id = x => ((hier(x).clientData || []).find(c => c.key === 'abc-id') || {}).value || '';
  await pg.goto(BASE); await pg.waitForTimeout(1200);
  await pg.evaluate(async ([d, png]) => { const S = KB_TEST_API.S(); Object.keys(d).forEach(k => { if (!['users', 'log'].includes(k)) S[k] = d[k]; }); S.vorg = []; S.bild = [{ id: 'P-002', bild: png }]; KB_STORE.schedule(S); await KB_STORE.flush(); }, [demo, PNG]);
  const konten = async () => { await pg.evaluate(() => { const U = KB_TEST_API.U(); U.view = 'einstellungen'; U.stab = 'konten'; KB_TEST_API.render(); }); await pg.waitForTimeout(150); };
  const ruhe = async () => { for (let i = 0; i < 100; i++) { await pg.waitForTimeout(100); if (await pg.evaluate(() => !KB_TEST_ABGLEICH.AL().an).catch(() => false)) break; } await pg.waitForTimeout(150); const f = await pg.evaluate(() => (KB_TEST_ABGLEICH.AL().f.g || {}).t); if (f) console.log('    Fehler: ' + f); };
  const ab = async () => { await pg.evaluate(() => localStorage.removeItem('kb-google-frisch')); await konten(); await pg.click('[data-act="abJetzt"][data-ds="g"]'); await pg.waitForTimeout(500); await ruhe(); };
  const vorg = () => pg.evaluate(() => KB_TEST_API.S().vorg.map(v => ({ id: v.id, gvon: v.gvon || '', sync: !!v.sync, ziel: v.ziel, st: v.status, grund: v.grund, fam: !!v.fam, items: (v.items || []).map(i => i.label + '=' + i.neu + ':' + i.status) })));
  const von = async x => (await vorg()).find(v => v.gvon === x.resourceName), alleNimm = i => pg.evaluate(i => { const A = KB_TEST_API, v = A.S().vorg.find(v => v.id === i); for (let n = 0; n < 4; n++) v.items.filter(x => x.status === 'offen' && !/optional/.test(x.label)).forEach(x => A.takeItem(v, x, true)); v.items.filter(x => x.status === 'offen').forEach(x => { x.status = 'verworfen'; }); v.status = 'erledigt'; }, i);
  const klick = (a, i) => pg.evaluate(([a, i]) => { const U = KB_TEST_API.U(); U.view = 'pruefen'; U.vOpen = i; KB_TEST_API.render(); const b = document.querySelector(`[data-act="${a}"][data-v="${i}"]`); if (b) b.click(); return !!b; }, [a, i]);
  await konten(); await pg.click('[data-act="abEin"][data-ds="g"]'); await pg.fill('#g-mail', 'test@example.org'); await pg.click('[data-act="abVerbG"]'); await pg.waitForSelector('#abVor', { timeout: 9000 });
  const vt = (await pg.locator('#abVor').innerText()).replace(/\s+/g, ' '); ok(/3 Kontakte gibt es dort schon/.test(vt) && /3 Kontakte kommen zur Klärung/.test(vt) && /2 Kontakte gibt es nur bei Google/.test(vt), 'Vorschau trennt: 3 verknüpfen, 3 klären, 2 neu ' + vt.slice(0, 300));
  if (process.env.SHOTS) { await pg.waitForTimeout(1500); await pg.screenshot({ path: process.env.SHOTS + '/k5-vorschau.png' }); }
  ok(Object.keys(g).every(k => txt(g[k]) === alt[k]) && !(await vorg()).length, 'vor der Bestätigung ändert sich nichts');
  const soll = await pg.evaluate(() => KB_TEST_ABGLEICH.soll().length); await pg.click('[data-act="abLos"]'); await pg.waitForTimeout(500); await ruhe();
  ok(id(g.jonas) === 'P-002' && id(g.leo) === 'P-003' && id(g.firma) === org.id, 'sicher Gleiche sind verknüpft: ' + [id(g.jonas), id(g.leo), id(g.firma)].join());
  const j = txt(g.jonas); ok(['5550001', 'Tuba', 'Schuhgröße', 'Tubaverein', 'Zweitjob AG', 'Berater', 'https://x/y', '"fremd"', 'contactGroups/chor'].every(t => j.includes(t)) && j.includes('0000102'), 'beim Verknüpfen geht dort nichts verloren, Angaben aus ABC Kontakte kommen dazu');
  ok(['miriam', 'henrike', 'mama', 'karl', 'erika'].every(k => txt(g[k]) === alt[k]), 'unklare und neue Kontakte bleiben bei Google unverändert');
  ok(!D.id('P-001') && !D.id('P-004') && !D.id('P-005') && D.per.size === soll + 2, 'was noch zu klären ist, entsteht dort nicht doppelt (' + D.per.size + ' von ' + (soll + 2) + ')');
  let v = await vorg(); const vj = v.find(x => x.sync && x.ziel === 'P-002'); ok(vj && /5550001/.test(vj.items.join()) && /Tuba/.test(vj.items.join()) && /Tubaverein|Schuh/.test(vj.items.join()), 'nur dort Stehendes ist ein Vorschlag: ' + (vj && vj.items.join(' | ')));
  const [vm, vh, va, vk, ve] = [await von(g.miriam), await von(g.henrike), await von(g.mama), await von(g.karl), await von(g.erika)];
  ok(vm.ziel === 'P-001' && va.ziel === 'P-005' && vk.ziel === 'neu' && ve.ziel === 'neu', 'im Eingang mit richtigem Bezug ' + [vm.ziel, vh.ziel, va.ziel, vk.ziel].join()); ok(/Karl Theodor Neuling/.test(vk.items.join()) && /Bello/.test(vk.items.join()) && /b\.example/.test(vk.items.join()) && /Namenstag/.test(vk.items.join()), 'neuer Kontakt mit allen Angaben: ' + vk.items.join(' | '));
  await ab(); ok((await vorg()).length === v.length && !D.id('P-001'), 'zweiter Abgleich fragt nichts doppelt');
  await konten(); ok(/5 Kontakte von Google warten/.test(await pg.locator('#abPanel-g').innerText()), 'Einstellungen nennen die wartenden Kontakte'); if (process.env.SHOTS) { await pg.locator('#abPanel-g').screenshot({ path: process.env.SHOTS + '/k5-panel.png' }); await pg.evaluate(i => { const U = KB_TEST_API.U(); U.view = 'pruefen'; U.vOpen = i; KB_TEST_API.render(); }, vm.id); await pg.waitForTimeout(200); await pg.screenshot({ path: process.env.SHOTS + '/k5-eingang.png', fullPage: true }); await pg.evaluate(i => { KB_TEST_API.U().vOpen = i; KB_TEST_API.render(); }, vk.id); await pg.screenshot({ path: process.env.SHOTS + '/k5-neu.png', fullPage: true }); }
  // Entscheiden: Miriam ist dieselbe, Henrike eine andere, Mama gehört zu P-005, Karl neu, Erika verworfen, Jonas’ Vorschläge verworfen
  await alleNimm(vm.id); ok(await klick('dubNein', vh.id), '„Andere Person“ steht zur Wahl'); await alleNimm(vh.id); ok(await klick('dubJa', va.id), 'gleiche Nummer, anderer Name: „Ist dieselbe Person“ steht zur Wahl'); await alleNimm(va.id); await alleNimm(vk.id); ok(await klick('vDropAll', ve.id), 'verwerfen geht'); await pg.waitForTimeout(200);
  await pg.evaluate(i => { const v = KB_TEST_API.S().vorg.find(v => v.id === i); v.items.forEach(x => { x.status = 'verworfen'; }); v.status = 'erledigt'; }, vj.id);
  await pg.evaluate(async () => { KB_STORE.schedule(KB_TEST_API.S()); await KB_STORE.flush(); }); await ab(); await ab();
  const neu = await pg.evaluate(() => { const S = KB_TEST_API.S(); return { karl: (S.per.find(p => p.nachname === 'Neuling') || {}).id, karlV: (S.per.find(p => p.nachname === 'Neuling') || {}).vorname, hen: S.per.filter(p => p.vorname === 'Henrike' && p.nachname === 'Weber').map(p => p.id) }; });
  ok(id(g.miriam) === 'P-001' && /"\+49 30 1"/.test(txt(g.miriam)) && /0000101/.test(txt(g.miriam)), 'nach dem Übernehmen verknüpft: Miriam');
  ok(neu.hen.length === 2 && neu.hen.includes(id(g.henrike)) && id(g.henrike) !== 'P-004' && !!D.id('P-004') && /1990/.test(txt(g.henrike)), 'andere Person mit gleichem Namen bleibt getrennt ' + neu.hen.join());
  ok(id(g.mama) === 'P-005' && hier(g.mama).names[0].givenName === 'Mama' && [...D.per.values()].filter(p => JSON.stringify(p).includes('0000202') && p !== hier(g.mama)).length === 0, '„Mama“ behält dort ihren Namen und ist mit der Person verknüpft ' + id(g.mama));
  ok(neu.karlV === 'Karl Theodor' && id(g.karl) === neu.karl && ['Bello', 'a.example', 'b.example', 'Namenstag', 'contactGroups/chor', 'Theodor'].every(t => txt(g.karl).includes(t)), 'übernommener neuer Kontakt ist verknüpft und vollständig ' + id(g.karl));
  ok(txt(g.erika) === alt.erika, 'Verworfenes bleibt bei Google unverändert'); const j2 = txt(g.jonas); ok(['5550001', 'Schuhgröße', 'Zweitjob AG', 'Tuba', 'https://x/y'].every(t => j2.includes(t)), 'auch verworfene Vorschläge löschen dort nichts');
  v = await vorg(); const offen = v.filter(x => x.st === 'offen' && (x.gvon || x.sync)); ok(!offen.length, 'nichts wird noch einmal gefragt ' + offen.map(x => x.ziel + ' ' + x.items.join()).join(' | ')); const w0 = D.rufe.length; await ab(); ok(!D.rufe.slice(w0).some(r => /Create|Update|Delete/.test(r)) && (await vorg()).filter(x => x.gvon || x.sync).length === v.filter(x => x.gvon || x.sync).length, 'danach herrscht Ruhe');
  // Später bei Google angelegt: einer neu, einer ohne Neues
  g.nele = D.neu({ names: n('Nele', 'Nachzügler'), emailAddresses: mail('nele@example.org') }); await ab(); const vn = await von(g.nele); ok(vn && vn.st === 'offen' && vn.ziel === 'neu', 'später bei Google Angelegtes kommt in den Eingang');
  // In ABC Kontakte gelöscht: der eigene Kontakt der Person bleibt bei Google
  await pg.evaluate(() => { const S = KB_TEST_API.S(); S.per = S.per.filter(p => p.id !== 'P-002'); }); await ab(); ok(!!hier(g.jonas) && await pg.evaluate(() => KB_TEST_API.S().abgg.res.bleibt.some(b => b.art === 'eigen')), 'hier gelöscht, dort bleibt der schon vorher vorhandene Kontakt');
  await konten(); await pg.click('[data-act="abTrennen"][data-ds="g"]'); await pg.click('[data-act="abTrennenDo"][data-weg="1"]'); await pg.waitForTimeout(700); await ruhe();
  ok(Object.values(g).every(x => hier(x) && !/"abc-/.test(txt(x))) && D.per.size === Object.keys(g).length, 'Trennen mit Entfernen: alle eigenen Kontakte der Person bleiben, ohne Kennung (' + D.per.size + ')'); ok(txt(g.jonas).includes('contactGroups/chor') && D.grp.length === 1, 'eigene Labels bleiben, die der App sind weg');
  ok(errs.length === 0, 'keine Fehler im Browser ' + errs.slice(0, 3).join(' | ')); await ctx.close();
}

// Unterbrochene Übertragung: selbst wiederholen, als verbunden gelten, später weitermachen
async function k6({ page, ok, BASE, demo }) {
  console.log('K6. Unterbrochene Übertragung zu Google');
  const wb = new MockWB(), D = new MockPeople(), { ctx, pg } = await page(); await attach(pg, wb); await attachPeople(pg, D);
  await pg.addInitScript(() => { window.KB_TEST_TOKEN = 't'; localStorage.setItem('kb-mappe-v2', JSON.stringify({ driveId: 'D1', itemId: 'ITEM1', name: 'Kontaktbasis_Test.xlsx', parentId: 'ROOT' })); });
  await pg.goto(BASE); await pg.waitForTimeout(1200);
  const soll = await pg.evaluate(async d => { const S = KB_TEST_API.S(); Object.keys(d).forEach(k => { if (!['users', 'log'].includes(k)) S[k] = d[k]; }); S.vorg = []; KB_STORE.schedule(S); await KB_STORE.flush(); return KB_TEST_ABGLEICH.soll().length; }, demo);
  const konten = async () => { await pg.evaluate(() => { const U = KB_TEST_API.U(); U.view = 'einstellungen'; U.stab = 'konten'; KB_TEST_API.render(); }); await pg.waitForTimeout(150); return pg.locator('#abPanel-g').innerText(); };
  const ruhe = async () => { for (let i = 0; i < 100; i++) { await pg.waitForTimeout(100); if (await pg.evaluate(() => !KB_TEST_ABGLEICH.AL().an).catch(() => false)) break; } await pg.waitForTimeout(300); };
  const ids = () => [...D.per.values()].map(p => p.clientData.find(c => c.key === 'abc-id').value);
  await konten(); await pg.click('[data-act="abEin"][data-ds="g"]'); await pg.fill('#g-mail', 'test@example.org'); await pg.click('[data-act="abVerbG"]'); await pg.waitForSelector('#abVor', { timeout: 9000 });
  D.stoer = [1, 403, 'Quota exceeded']; await pg.click('[data-act="abLos"]'); await pg.waitForTimeout(400); await ruhe(); let t = await konten();
  ok(/noch nicht fertig/i.test(t) && /0 von \d+ Kontakten/.test(t) && /Quota exceeded/.test(t) && /Weiter übertragen/.test(t) && !/Google verbinden/.test(t), 'nach einem Abbruch verbunden, mit Stand und Grund');
  if (process.env.SHOTS) await pg.locator('#abPanel-g').screenshot({ path: process.env.SHOTS + '/k6-panel.png' });
  await pg.evaluate(() => KB_STORE.flush()); await pg.reload(); await pg.waitForTimeout(1500); t = await konten(); ok(/noch nicht fertig/i.test(t) && /Quota exceeded/.test(t), 'der Stand übersteht ein Neuladen');
  D.stoer = [2, 503, 'unavailable']; await pg.click('[data-act="abJetzt"][data-ds="g"]'); await pg.waitForTimeout(500); await ruhe(); t = await konten(); let l = ids();
  ok(/verbunden/.test(t) && !/noch nicht fertig/i.test(t) && new Set(l).size === soll && l.some(i => /^F-/.test(i)), 'Störungen überbrückt die App selbst, alle ' + soll + ' Kontakte samt Haushalten sind dort');
  await pg.evaluate(() => localStorage.removeItem('kb-google-frisch')); await pg.click('[data-act="abJetzt"][data-ds="g"]'); await pg.waitForTimeout(500); await ruhe(); l = ids(); ok(l.length === soll, 'nichts bleibt doppelt (' + l.length + ')');
  // Seite wurde mittendrin geschlossen: beim nächsten Öffnen geht es weiter
  const weg = D.id('F-001'); D.per.delete(weg.resourceName); await pg.evaluate(async () => { const S = KB_TEST_API.S(); S.abgg = Object.assign({}, S.abgg, { mitten: { n: 3, ges: 9 } }); localStorage.setItem('kb-abgleich-g', JSON.stringify({ lauf: Date.now() })); KB_STORE.schedule(S); await KB_STORE.flush(); });
  await pg.reload(); await pg.waitForTimeout(2500); await ruhe(); ok(!!D.id('F-001') && !/noch nicht fertig/i.test(await konten()), 'beim nächsten Öffnen macht die App von allein weiter'); await ctx.close();
}
