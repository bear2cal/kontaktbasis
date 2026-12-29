/* Gruppen mit Komma im Namen bleiben ganz (Fund 29.12.2026: „Dienstleister (Arzt, Handwerk, Steuer)“ lag bei Google in drei Stücken).
 * Ursache: store.js teilte die Gruppen einer Person beim Laden am Komma. Zerrissenes heilt beim Laden, der Abgleich räumt bei Google auf. */
const { MockPeople, attachPeople } = require('./mockkontakte.js');
module.exports = async ({ page, ok, wait, BASE, MockWB, attach }) => {
  console.log('90. Gruppen mit Komma im Namen bleiben ganz, in der Mappe, beim Einlesen und bei Google');
  const G = 'Dienstleister (Arzt, Handwerk, Steuer)', T = ['Dienstleister (Arzt', 'Handwerk', 'Steuer)'], K = ['Familie', 'Freunde', G];
  const wb = new MockWB(), D = new MockPeople(), { ctx, pg, errs } = await page(); await attach(pg, wb); await attachPeople(pg, D);
  await pg.addInitScript(() => { window.KB_TEST_TOKEN = 't'; localStorage.setItem('kb-mappe-v2', JSON.stringify({ driveId: 'D1', itemId: 'ITEM1', name: 'Kontaktbasis_Test.xlsx', parentId: 'ROOT' })); });
  const idle = async () => { for (let i = 0; i < 40; i++) { await wait(300); const s = await pg.evaluate(() => ({ p: KB_STORE.pending, b: !!KB_STORE.busy })); if (!s.p && !s.b && i > 2) return; } };
  await pg.goto(BASE); await pg.waitForTimeout(2000);
  const ganz = (l, k) => pg.evaluate(([l, k]) => KB_GRUPPEN.ganz(l, k).join('|'), [l, k]);
  ok(await ganz(['Familie', ...T, 'Freunde'], K) === ['Familie', G, 'Freunde'].join('|'), 'Bruchstücke werden wieder eine Gruppe');
  ok(await ganz([...T], [...K, ...T]) === G, 'auch wenn die Bruchstücke schon als Gruppen angelegt sind');
  ok(await ganz(['Handwerk', 'Freunde'], [...K, 'Handwerk']) === 'Handwerk|Freunde', 'eine echte Gruppe „Handwerk“ bleibt');
  ok(await ganz(['Chor', 'Verein'], ['Chor', 'Verein', 'Chor, Verein']) === 'Chor|Verein', 'zwei echte Gruppen verschmelzen nicht');
  ok(await ganz(['Familie, Freunde'], K) === 'Familie|Freunde' && await ganz(['Neu, Alt'], K) === 'Neu, Alt', 'von Hand mit Komma Getipptes wird nur bei bekannten Gruppen geteilt');
  await pg.evaluate(([G, K]) => { const S = KB_TEST_API.S(); S.kats = K; S.fam.push({ id: 'F-1', name: 'Kern', kreise: [G] }, { id: 'F-2', name: 'Alt' });
    [['P-1', 'Lena', [G, 'Freunde']], ['P-2', 'Jan', ['Familie', G]], ['P-3', 'Tine', ['Freunde']]].forEach(([id, v, kreise]) => S.per.push({ id, famId: '', vorname: v, nachname: 'Kern', kreise, kategorie: kreise[0], status: 'aktiv', tage: [], rel: [] })); S.org.push({ id: 'O-1', name: 'Praxis', kategorie: G, status: 'aktiv' }); KB_STORE.schedule(S); }, [G, K]); await idle();
  const lies = () => pg.evaluate(() => { const S = KB_TEST_API.S(); return S.per.map(p => p.kreise.join('|')).join(' / ') + ' / ' + S.kats.join('|'); }), soll = `${G}|Freunde / Familie|${G} / Freunde / ${K.join('|')}`;
  await pg.reload(); await pg.waitForTimeout(2000); await idle(); ok(await lies() === soll, 'nach dem Neuladen unverändert: ' + await lies());
  // So sah es bei der Person aus: Jan in der Mappe schon zerrissen gespeichert, bei Google drei Labels zu viel
  const zelle = (id, w) => { const t = wb.tables.tblPersonen, v = wb.tableValues(t), i = v.findIndex(r => r[v[0].indexOf('Personen-ID')] === id), c = v[0].indexOf('Gruppen'); if (w) { wb.set(t.sheet, t.r0 + i, t.c0 + c, w); wb.etag++; } return v[i][c]; };
  const ruhe = async () => { for (let i = 0; i < 100; i++) { await pg.waitForTimeout(100); if (await pg.evaluate(() => !KB_TEST_ABGLEICH.AL().an).catch(() => false)) break; } await pg.waitForTimeout(200); };
  const konten = async () => { await pg.evaluate(() => { localStorage.removeItem('kb-google-frisch'); const U = KB_TEST_API.U(); U.view = 'einstellungen'; U.stab = 'konten'; KB_TEST_API.render(); }); await pg.waitForTimeout(150); };
  await konten(); await pg.click('[data-act="abEin"][data-ds="g"]'); await pg.fill('#g-mail', 'test@example.org'); await pg.click('[data-act="abVerbG"]'); await pg.waitForSelector('#abVor', { timeout: 9000 }); await pg.click('.scrim [data-act="close"]');
  await pg.evaluate(T => { KB_TEST_API.S().abgg = { an: true }; KB_TEST_API.S().per.find(p => p.id === 'P-2').kreise = ['Familie', ...T]; KB_TEST_API.render(); }, T); await konten(); await pg.click('[data-act="abJetzt"][data-ds="g"]'); await pg.waitForSelector('#abVor'); await pg.click('[data-act="abLos"]'); await pg.waitForTimeout(400); await ruhe(); await idle();
  const lab = () => D.grp.map(g => g.name).sort().join('|'), von = id => D.id(id).memberships.map(m => (D.grp.find(g => g.resourceName === m.contactGroupMembership.contactGroupResourceName) || {}).name).filter(Boolean).sort().join('|');
  ok(T.every(t => lab().includes(t)) && T.every(t => zelle('P-2').includes(t)), 'Ausgangslage nachgestellt: ' + lab()); zelle('P-2', ['Familie', ...T].join('; '));
  await pg.reload(); await pg.waitForTimeout(2500); await idle(); ok(await lies() === soll && zelle('P-2') === 'Familie; ' + G, 'zerrissen Gespeichertes heilt beim Öffnen, auch in der Mappe: ' + zelle('P-2'));
  ok(await pg.evaluate(() => KB_TEST_API.S().log.some(l => /^Zerrissene Gruppennamen zusammengesetzt: 1 Kontakt/.test(l.text))), 'im Verlauf vermerkt');
  await konten(); await pg.click('[data-act="abJetzt"][data-ds="g"]'); await pg.waitForTimeout(400); await ruhe();
  ok(lab() === ['ABC Kontakte', ...K].sort().join('|') && von('P-2') === ['ABC Kontakte', 'Familie', G].sort().join('|') && von('O-1').includes(G) && von('F-1').includes(G), 'der nächste Abgleich räumt bei Google auf: ' + lab());
  ok(await pg.evaluate(() => !KB_TEST_API.S().vorg.some(v => v.status === 'offen')), 'ohne Rückfrage im Eingang');
  // Fund 29.12.2026 abends: Bruchstücke blieben, wenn sie umsortiert waren, die Übertragung abbrach oder noch ein fremder Kontakt darin stand
  ok((await ganz(['Steuer)', 'Familie', 'Dienstleister (Arzt', 'Handwerk'], K)).split('|').sort().join('|') === [G, 'Familie'].sort().join('|'), 'umsortierte Bruchstücke werden eine Gruppe');
  ok(await ganz(['Dienstleister (Arzt', 'Freunde'], K) === `${G}|Freunde` && await ganz(['Steuer)', 'Handwerk'], [...K, 'Handwerk']) === `${G}|Handwerk`, 'ein einzelnes Bruchstück auch, die echte Gruppe „Handwerk“ bleibt dabei');
  const gr = (name, cd) => { const g = { resourceName: 'contactGroups/z' + (++D.n), etag: 'x', name, groupType: 'USER_CONTACT_GROUP', clientData: cd ? [{ key: 'abc-gruppe', value: name }] : [] }; D.grp.push(g); return g; }, rein = (p, g) => (p.memberships = p.memberships || []).push({ contactGroupMembership: { contactGroupResourceName: g.resourceName } });
  const zs = [gr(T[0], true), gr(T[1], true), gr(T[2], false)]; zs.forEach(g => rein(D.id('P-2'), g));
  const nl = D.neu({ names: [{ givenName: 'Nora', familyName: 'Fremd' }], memberships: [] }), fremd = [...D.per.values()].find(p => p.resourceName === nl.resourceName); rein(fremd, zs[0]); const eigenes = gr('Steuer', false); rein(fremd, eigenes);
  const nurAlt = JSON.stringify([fremd.names, fremd.etag]);
  // Der letzte Schritt scheitert: die Bruchstücke müssen da schon weg sein
  await pg.evaluate(() => { const p = KB_TEST_API.S().per.find(p => p.id === 'P-2'); p.spitzname = 'Janni'; KB_TEST_API.S().per.push({ id: 'P-9', famId: '', vorname: 'Ute', nachname: 'Neu', kreise: ['Freunde'], kategorie: 'Freunde', status: 'aktiv', tage: [], rel: [] }); });
  D.stoer = [1, 403, 'kein Platz']; await konten(); await pg.click('[data-act="abJetzt"][data-ds="g"]'); await pg.waitForTimeout(400); await ruhe();
  ok(!T.some(t => lab().split('|').includes(t)) && !D.id('P-9'), 'Bruchstücke sind auch nach einer abgebrochenen Übertragung weg: ' + lab());
  ok(lab().split('|').includes('Steuer') && D.per.has(fremd.resourceName) && JSON.stringify([fremd.names, fremd.etag]) === nurAlt && von('P-2') === ['ABC Kontakte', 'Familie', G].sort().join('|'), 'eigene Labels und fremde Kontakte bleiben');
  const kat = await pg.evaluate(() => { const A = KB_TEST_API, t = A.toVcard('P-1'), r = A.parseVcard(t)[0], r2 = A.parseVcard(t.replace(/\\,/g, ','))[0]; return [r.grp, r2.grp].map(g => g.join('|')); }); ok(kat.every(k => k === `${G}|Freunde`), 'vCard hin und zurück, auch ohne Maskierung: ' + kat.join(' / '));
  ok(errs.length === 0, 'keine Fehler im Browser ' + errs.slice(0, 3).join(' | ')); await ctx.close();
};
