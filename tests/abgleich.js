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
    const eigen = ds === 'g' ? D.neu({ names: [{ givenName: 'Miriam', familyName: 'Brandt' }], phoneNumbers: [{ value: '+49 30 1', type: 'home' }], memberships: [] }) : D.neu({ givenName: 'Miriam', surname: 'Brandt', homePhones: ['+49 30 1'], categories: ['Rot'] });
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
    ok(D.per.size === 1 && schreib() === 0, 'vor der Bestätigung wird nichts geschrieben'); const vt = await pg.locator('#abVor').innerText(); ok(/bleibt unberührt/.test(vt) && /dort doppelt/.test(vt), 'Vorschau nennt eigene und gleichnamige Kontakte');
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
