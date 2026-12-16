/* Prüft tests/geburtstage.js im Browser: Notizen über parseVcard/mkVorg und kidsFromNote, Texte über parseText, Tabellen über tabRec.
 * Liefert die Abweichungen als Textzeilen und die Zahl der geprüften Fälle. */
module.exports = async (pg, P) => {
  const faelle = [];
  P.vornamen.forEach(n => P.schreibweisen.forEach((s, si) => P.ueberschriften.forEach(h => faelle.push({ n, si, note: (h ? h + '\n' : '') + s.f(n), soll: s.soll }))));
  const res = await pg.evaluate(({ faelle, texte, tabellen, karten }) => {
    const A = window.KB_TEST_API, X = window.KB_ANR_TEST, T = window.KB_TAB_TEST, parseText = window.KB_SIG_TEST.parseText;
    const S = A.S(); const n0 = S.vorg.length; const out = [];
    // Bezeichnungen, die nie ein Vorname sein dürfen
    const LBL = /^(\*?birthday|birthdate|bday|b-day|dob|born|geb|geboren|geburtstag|anniversary|anniversaire|cumpleaños|compleanno|verjaardag|urodziny|doğum|günü|födelsedag|fødselsdag|aniversário|syntymäpäivä|happy|children|kids)$/i;
    const esc = t => t.replace(/\\/g, '\\\\').replace(/\n/g, '\\n').replace(/,/g, '\\,').replace(/;/g, '\\;');
    faelle.forEach(f => {
      const card = ['BEGIN:VCARD', 'VERSION:3.0', 'N:Probe;Kai;;;', 'FN:Kai Probe', 'NOTE:' + esc(f.note), 'END:VCARD'].join('\r\n');
      const v = A.mkVorg(A.parseVcard(card)[0], 'Apple Kontakte', 'Test');
      const ps = v.fam ? v.fam.persons : [{ vorname: v.rec.vorname, geb: v.rec.geburtstag }];
      const kids = A.kidsFromNote(f.note, 'Probe');
      const alle = [...ps.map(p => p.vorname), ...kids.map(k => k.vorname)];
      const zeig = f.note.replace(/\n/g, '⏎');
      const bad = alle.filter(x => String(x || '').split(/[\s-]+/).some(w => LBL.test(w)));
      if (bad.length) out.push('„' + zeig + '“: Person „' + bad[0] + '“');
      const kai = v.fam ? (ps.find(p => p.vorname === 'Kai') || {}).geb || '' : v.rec.geburtstag || '';
      if (kai && f.soll !== undefined) out.push('„' + zeig + '“: Geburtstag ' + kai + ' beim Kontakt Kai statt beim Kind');
      if (f.soll) { const vn0 = f.n.split(' ')[0]; const hit = [...ps.map(p => [p.vorname, p.geb || p.teil || '']), ...kids.map(k => [k.vorname, k.geb || k.teil || ''])].some(([n, g]) => String(n).split(' ')[0] === vn0 && g === f.soll);
        if (!hit) out.push('„' + zeig + '“: ' + f.n + ' ohne Geburtstag ' + f.soll + ' (' + kids.map(k => k.vorname + ':' + (k.geb || k.teil || '-')).join(', ') + ')'); }
    });
    texte.forEach(t => { const r = parseText(t.text); const v = X.mkVorg(r, 'Text', t.text);
      if (t.hh != null) { const got = v.fam ? v.fam.nach + ': ' + v.fam.persons.map(p => (p.kind ? 'K ' : '') + p.vorname + (p.geb || p.teil ? ' [' + (p.geb || p.teil) + ']' : '')).join(', ') : 'P ' + r.vorname + ' ' + r.nachname;
        if (got !== t.hh) out.push('Text ' + t.name + ': soll ' + t.hh + ', ist ' + got); return; }
      const got = [r.vorname, r.nachname, r.geburtstag || ''].join('|'), soll = [t.vn, t.nn, t.geb].join('|');
      if (got !== soll) out.push('Text ' + t.name + ': soll ' + soll + ', ist ' + got); });
    tabellen.forEach(t => { const rows = T.tabPrep(t.rows); const au = T.tabAuto(rows);
      const got = rows.slice(1).map(x => { const v = X.mkVorg(T.tabRec(x, au.map), 'Excel', 'x'); return v.fam ? v.fam.nach + ': ' + v.fam.persons.map(p => (p.kind ? 'K ' : '') + p.vorname + (p.geb || p.teil ? ' [' + (p.geb || p.teil) + ']' : '')).join(', ') : 'P ' + v.rec.vorname + ' ' + v.rec.nachname; });
      if (JSON.stringify(got) !== JSON.stringify(t.soll)) out.push('Tabelle ' + t.name + ': soll ' + JSON.stringify(t.soll) + ', ist ' + JSON.stringify(got));
      if (t.geb) { const g = T.tabRec(rows[1], au.map).geburtstag; if (g !== t.geb) out.push('Tabelle ' + t.name + ': Geburtstag soll ' + t.geb + ', ist ' + g); } });
    karten.forEach(k => { const card = ['BEGIN:VCARD', 'VERSION:3.0', 'N:Probe;Kai;;;', 'FN:Kai Probe', ...k.z, 'END:VCARD'].join('\r\n');
      const v = A.mkVorg(A.parseVcard(card)[0], 'Apple Kontakte', 'Test');
      const got = v.fam ? v.fam.persons.map(p => (p.kind ? 'K ' : '') + p.vorname + (p.geb || p.teil ? ' [' + (p.geb || p.teil) + ']' : '')).join(', ') : 'P ' + v.rec.vorname + (v.rec.geburtstag ? ' [' + v.rec.geburtstag + ']' : '');
      if (got !== k.soll) out.push('Karte ' + k.name + ': soll ' + k.soll + ', ist ' + got); });
    S.vorg.splice(n0); return out;
  }, { faelle, texte: P.texte, tabellen: P.tabellen, karten: P.karten || [] });
  return { n: faelle.length + P.texte.length + P.tabellen.length + (P.karten || []).length, fehler: res };
};
