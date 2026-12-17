/* Prüft tests/adressen.js im Browser: Adressen zerlegen (adrParts, adrLand), Adressencheck (normAdrStr), Briefanschrift (postAnschrift),
 * Import aus vCard, Text und Tabellenzelle */
module.exports = async (pg, faelle) => {
  const ist = await pg.evaluate(faelle => { const A = window.KB_TEST_API, G = window.KB_SIG_TEST;
    return faelle.map(f => { try {
      if (f.adr != null) { const a = A.adrParts(f.adr); if (!a) return 'nicht lesbar'; const d = A.adrLand(a);
        return [a.strasse, a.plz, a.ort, a.region || '', (d.sicher ? '' : '?') + d.land].join(' | '); }
      if (f.norm != null) { const n = A.normAdrStr(f.norm); return n ? n.txt : 'nicht lesbar'; }
      if (f.post != null) return A.postAnschrift(f.post, '').zeilen.join(' / ');
      if (f.vcf != null) { const r = G.parseVcard('BEGIN:VCARD\nVERSION:3.0\nN:Beispiel;Eva;;;\nFN:Eva Beispiel\nADR;TYPE=HOME:' + f.vcf + '\nEND:VCARD')[0]; return r.adressen.map(a => a.wert).join(' ; '); }
      if (f.text != null) return G.parseText(f.text).adressen.map(a => a.wert).join(' ; ');
      if (f.zelle != null) { const a = A.tabAdr(f.zelle); return a ? A.adrCompose(Object.assign({}, a, { zusatz: '', land: a.land && a.land !== 'Deutschland' ? a.land : '' })) : 'nicht lesbar'; }
    } catch (e) { return 'Fehler: ' + e.message; } });
  }, faelle);
  const fehler = [];
  faelle.forEach((f, i) => { if (f.soll !== ist[i]) fehler.push(f.name + ': soll ' + JSON.stringify(f.soll) + ', ist ' + JSON.stringify(ist[i])); });
  return fehler;
};
