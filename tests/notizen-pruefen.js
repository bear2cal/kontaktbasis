/* Prüft tests/notizen.js im Browser: Vorschlag im Bestand (noteSuggest) und Notiz nach dem Einlesen einer vCard (mkVorg).
 * Platzhalter wie {LEO} gelten in Notiz und Soll. */
module.exports = async (pg, faelle) => {
  const ist = await pg.evaluate(faelle => { const A = window.KB_TEST_API, S = A.S();
    const tm = id => { const g = (S.per.find(x => x.id === id).geburtstag || '').split('-'); return g[2] + '.' + g[1] + '.' + g[0]; };
    const hz = () => { const g = (S.fam.find(x => x.id === 'F-001').hochzeitstag || '').split('-'); return g[2] + '.' + g[1] + '.' + g[0]; };
    const ers = t => t.replace(/\{LEO\}/g, tm('P-003')).replace(/\{LEOJ\}/g, tm('P-003').slice(6)).replace(/\{MIRIAM\}/g, tm('P-001')).replace(/\{HOCHZEIT\}/g, hz()).replace(/\{HOCHZEITJJ\}/g, hz().slice(0, 6) + hz().slice(8));
    const obj = id => [...S.per, ...S.fam, ...(S.org || [])].find(x => x.id === id); const n0 = S.vorg.length;
    const out = faelle.map(f => { try {
      if (f.vcf != null) { A.mkVorg(A.parseVcard(f.vcf)[0], 'Apple Kontakte', 'vCard: Prüfung'); const v = S.vorg[S.vorg.length - 1];
        return v.fam ? (v.fam.items.find(i => i.kind === 'notiz') || {}).wert || '' : (v.items.find(i => i.feld === 'notiz') || {}).neu || ''; }
      const o = obj(f.id); let n = ers(f.notiz); const hh = n.match(/^\{HH:([^}]*)\}/); const fam = o.famId ? obj(o.famId) : null;
      if (hh) { n = n.slice(hh[0].length); fam.notiz = hh[1]; }
      o.notiz = n; const r = A.noteSuggest(o.id).neu; o.notiz = ''; if (fam) fam.notiz = ''; return r;
    } catch (e) { return 'Fehler: ' + e.message; } });
    S.vorg.splice(n0); return { out, soll: faelle.map(f => ers(f.soll)) }; }, faelle);
  const fehler = [];
  faelle.forEach((f, i) => { if (ist.soll[i] !== ist.out[i]) fehler.push(f.name + ': soll ' + JSON.stringify(ist.soll[i]) + ', ist ' + JSON.stringify(ist.out[i])); });
  return fehler;
};
