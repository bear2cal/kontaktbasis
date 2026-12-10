/* Prüft tests/haushalte.js im Browser: Tabellen über tabPrep/tabAuto/tabRec, Texte über parseText, jeweils mkVorg */
module.exports = async (pg, faelle) => {
  const ist = await pg.evaluate(faelle => { const T = window.KB_TAB_TEST, A = window.KB_ANR_TEST, P = window.KB_SIG_TEST.parseText;
    const zeig = v => v.fam ? v.fam.nach + ': ' + v.fam.persons.map(p => (p.kind ? (p.guess ? 'K? ' : 'K ') : '') + p.vorname + (p.nachname && p.nachname !== v.fam.nach ? ' ' + p.nachname : '')).join(', ') : 'P ' + [v.rec.vorname, v.rec.nachname].join(' ');
    const S = A.S(); const n0 = S.vorg.length;
    const out = faelle.map(f => { if (f.text != null) return [zeig(A.mkVorg(P(f.text), 'Text', f.text))];
      const rows = T.tabPrep(f.rows); const au = T.tabAuto(rows); return rows.slice(1).map(r => zeig(A.mkVorg(T.tabRec(r, au.map), 'Excel', 'x'))); });
    S.vorg.splice(n0); return out; }, faelle);
  const fehler = [];
  faelle.forEach((f, i) => { if (JSON.stringify(f.soll) !== JSON.stringify(ist[i])) fehler.push(f.name + ': soll ' + JSON.stringify(f.soll) + ', ist ' + JSON.stringify(ist[i])); });
  return fehler;
};
