/* Prüft tests/namen.js im Browser: Namen zerlegen (nmSplit, Text, Tabelle, vCard) und Haushalte erkennen (hhParse, Text, Tabelle) */
module.exports = async (pg, faelle) => {
  const ist = await pg.evaluate(faelle => { const T = window.KB_TAB_TEST, A = window.KB_ANR_TEST, G = window.KB_SIG_TEST;
    const pers = (vn, nn) => (vn || '') + ' | ' + (nn || '');
    const hhZ = (nach, ps) => nach + ': ' + ps.map(p => (p.kind ? 'K ' : '') + (p.anrede ? '[' + p.anrede + '] ' : '') + (p.vorname || '—') + (p.nachname && p.nachname !== nach ? ' / ' + p.nachname : '')).join(', ');
    const zeig = v => v.fam ? hhZ(v.fam.nach, v.fam.persons.map(p => ({ ...p, anrede: '' }))) : 'P ' + pers(v.rec.vorname, v.rec.nachname);
    const S = A.S(); const n0 = S.vorg.length;
    const out = faelle.map(f => { try {
      if (f.name_ != null) { const r = G.nmSplit(f.name_); return pers(r.vorname, r.nachname); }
      if (f.hh != null) { const h = G.hhParse(f.hh); return h ? hhZ(h.nach, [...h.erwachsene, ...h.kinder.map(k => ({ ...k, kind: true }))]) : 'keiner'; }
      if (f.vcf != null) { const r = G.parseVcard('BEGIN:VCARD\nVERSION:3.0\nFN:' + f.vcf + '\nEND:VCARD')[0]; return pers(r.vorname, r.nachname); }
      if (f.text != null) return zeig(A.mkVorg(G.parseText(f.text), 'Text', f.text));
      const rows = T.tabPrep(f.rows); const au = T.tabAuto(rows); return rows.slice(1).map(r => zeig(A.mkVorg(T.tabRec(r, au.map), 'Excel', 'x'))).join(' ; ');
    } catch (e) { return 'Fehler: ' + e.message; } });
    S.vorg.splice(n0); return out; }, faelle);
  const fehler = [];
  faelle.forEach((f, i) => { if (f.soll !== ist[i]) fehler.push(f.name + ': soll ' + JSON.stringify(f.soll) + ', ist ' + JSON.stringify(ist[i])); });
  return fehler;
};
