/* Prüft tests/signaturen.js im Browser gegen parseText; liefert die Abweichungen als Textzeilen */
module.exports = async (pg, faelle) => {
  const ist = await pg.evaluate(faelle => faelle.map(f => { const r = window.KB_SIG_TEST.parseText(f.text); const d = x => String(x).replace(/\D/g, '');
    return { titel: r.titel, vn: r.vorname, nn: r.nachname, org: r.org, funk: r.funktion, abt: r.abteilung || '', mail: r.emails.map(e => e.wert), tel: r.phones.map(p => (p.typ === 'Zentrale' ? 'Z' : p.art === 'Mobil' ? 'M' : 'T') + ':' + d(p.wert)), adr: (r.adressen[0] || {}).wert || '', web: r.web, geb: r.geburtstag }; }), faelle);
  const fehler = [];
  faelle.forEach((f, i) => { ['titel', 'vn', 'nn', 'org', 'funk', 'abt', 'mail', 'tel', 'adr', 'web', 'geb'].forEach(k => { if (f[k] === undefined) return;
    if (JSON.stringify(f[k]) !== JSON.stringify(ist[i][k])) fehler.push(f.name + ': ' + k + ' soll ' + JSON.stringify(f[k]) + ', ist ' + JSON.stringify(ist[i][k])); }); });
  return fehler;
};
