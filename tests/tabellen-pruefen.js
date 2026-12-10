/* Wendet die Prüfsammlung (tabellen.js) in der laufenden App an und vergleicht mit den erwarteten Werten. */
module.exports = async function pruefen(pg, faelle) {
  const res = await pg.evaluate(faelle => {
    const T = window.KB_TAB_TEST;
    return faelle.map(f => {
      const roh = f.text != null ? T.textTabelle(f.text.split('\n')) : f.rows;
      if (!roh) return { name: f.name, fehler: 'keine Tabelle erkannt' };
      const rows = T.tabPrep(roh); const au = T.tabAuto(rows);
      const recs = rows.slice(1).map(r => T.tabRec(r, au.map)).map(x => ({
        vn: x.vorname, nn: x.nachname, tit: x.titel, org: x.org, anrede: x.anrede || '', briefanrede: x.briefanrede || '', land: x.land, geb: x.geburtstag,
        adr: (x.adressen[0] || {}).wert || '', adrs: x.adressen.map(a => a.wert + '|' + a.typ),
        tel: x.phones.map(p => p.wert), art: x.phones.map(p => p.art), mail: x.emails.map(e => e.wert), mailTyp: x.emails.map(e => e.typ),
        erw: (x.erwachsene || []).map(p => (p.vorname + ' ' + p.nachname).trim()), kid: (x.kinder || []).map(k => (k.vorname + ' ' + k.nachname + (k.geb ? ' ' + k.geb : '')).trim()),
        zu: { tel: x.phones.map(p => p.zu == null ? '-' : p.zu), mail: x.emails.map(e => e.zu == null ? '-' : e.zu) }, grp: x.grp
      }));
      return { name: f.name, head: rows[0], map: au.map, ok: au.ok, recs };
    });
  }, faelle);
  const fehler = [];
  res.forEach((r, k) => {
    const f = faelle[k]; const bad = [];
    if (r.fehler) { fehler.push(f.name + ': ' + r.fehler); return; }
    if (!r.ok) bad.push('nicht als Liste erkannt');
    Object.entries(f.map || {}).forEach(([h, want]) => { const i = r.head.indexOf(h); const got = i < 0 ? '(Spalte fehlt)' : r.map[i];
      const alt = want.split('|').map(w => w.replace(/^E:/, 'E1:')); if (!alt.includes(got) && !(want.startsWith('E:') && /^E\d:/.test(got) && got.endsWith(want.slice(2).split('|')[0]))) bad.push('„' + h + '“ → ' + got + ' statt ' + want); });
    (f.r || []).filter(e => e.n != null).forEach(e => { if (r.recs.length !== e.n) bad.push(r.recs.length + ' Einträge statt ' + e.n); });
    (f.r || []).filter(e => e.n == null).forEach((e, j) => {
      const x = r.recs[j]; if (!x) { bad.push('Eintrag ' + (j + 1) + ' fehlt'); return; }
      Object.entries(e).forEach(([key, want]) => {
        const got = x[key]; const a = JSON.stringify(got), b = JSON.stringify(want);
        if (key === 'zu') { Object.entries(want).forEach(([kk, w]) => { if (JSON.stringify(got[kk]) !== JSON.stringify(w)) bad.push('Eintrag ' + (j + 1) + ' zu.' + kk + ': ' + JSON.stringify(got[kk]) + ' statt ' + JSON.stringify(w)); }); return; }
        if (a !== b) bad.push('Eintrag ' + (j + 1) + ' ' + key + ': ' + a + ' statt ' + b);
      });
    });
    if (bad.length) fehler.push(f.name + ': ' + bad.join('; '));
  });
  return fehler;
};
