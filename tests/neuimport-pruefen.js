/* Neuimport: Wie viele Einträge erkennt die App beim zweiten Import vollständig als schon bekannt?
 * Nimmt alle Fälle der Prüfsammlungen (Texte, Tabellen, vCards), bearbeitet sie einmal im Eingang und liest sie noch einmal ein.
 *   weg:      übernommen | verworfen | gemischt (jede zweite Angabe verworfen)
 *   variante: gleich (dieselbe Datei) | schreibweise (andere Schreibweise von Nummern, E-Mails, Straßen) |
 *             apple (Export als vCard, ohne unsere Kennung und ohne Apple-ID) | geaendert (Kontakt danach in der App weitergepflegt) |
 *             unbearbeitet (zweiter Import, bevor der erste bearbeitet ist) | dritter (dieselbe Datei zum dritten Mal) |
 *             neues (Gegenprobe: jeder Eintrag bringt eine neue E-Mail und Nummer mit, „voll“ heißt dann: genau diese beiden werden gefragt;
 *             wurde der ganze Kontakt verworfen, wird er mit allem noch einmal vorgelegt, sonst ließe er sich nicht vollständig anlegen)
 * „vollständig“ heißt: der neue Vorgang hat keine einzige offene Frage. Liefert {n, voll, rest: [Beschreibung]}.
 */
const lade = () => { const f = []; const add = (q, x) => f.push(Object.assign({ q }, x));
  for (const m of ['namen', 'haushalte', 'signaturen', 'adressen']) for (const c of require('./' + m + '.js')) {
    if (c.text != null) add(m, { name: c.name, text: c.text }); else if (c.rows) add(m, { name: c.name, rows: c.rows }); else if (c.vcf && m === 'namen') add(m, { name: c.name, vcf: ['FN:' + c.vcf] });
    else if (c.vcf) add(m, { name: c.name, vcf: ['N:Probe;Kai;;;', 'FN:Kai Probe', 'ADR;TYPE=HOME:' + c.vcf] }); }
  for (const c of require('./tabellen.js')) add('tabellen', { name: c.name, rows: c.rows, tabText: c.text });
  const g = require('./geburtstage.js'); g.texte.forEach(c => add('geburtstage', { name: c.name, text: c.text })); g.tabellen.forEach(c => add('geburtstage', { name: c.name, rows: c.rows })); g.karten.forEach(c => add('geburtstage', { name: c.name, vcf: ['N:Probe;Kai;;;', 'FN:Kai Probe', ...c.z] }));
  return f; };
module.exports = async (pg, weg, variante) => pg.evaluate(({ faelle, weg, variante }) => {
  const A = window.KB_TEST_API, T = window.KB_TAB_TEST, X = window.KB_ANR_TEST, S = A.S(); const urS = JSON.stringify(S); const zurueck = () => { const u = JSON.parse(urS); Object.keys(S).forEach(k => { if (!(k in u)) delete S[k]; }); Object.assign(S, u); };
  const act = (a, d) => { const b = document.createElement('button'); b.dataset.act = a; Object.assign(b.dataset, d); document.body.append(b); b.click(); b.remove(); };
  const tel = w => { const d = w.replace(/[^\d+]/g, ''); return d.startsWith('+49') ? '0' + d.slice(3).replace(/^(\d{3})/, '$1 / ') : d.replace(/(\d{3})/g, '$1 ').trim(); };
  const anders = r => { r.phones.forEach(x => { x.wert = tel(x.wert); }); r.emails.forEach(x => { x.wert = ' ' + x.wert.toUpperCase(); }); r.adressen.forEach(x => { x.wert = x.wert.replace(/straße\b/g, 'str.').replace(/Straße\b/g, 'Str.').replace(/, (\d{5}) /, ',  $1  '); }); if (r.web) r.web = 'https://' + r.web.replace(/^https?:\/\//, '').replace(/^(?!www\.)/, 'www.') + '/'; if (r.org) r.org = r.org.toUpperCase(); return r; };
  const recs = f => { if (f.vcf) return [[A.parseVcard(['BEGIN:VCARD', 'VERSION:3.0', ...f.vcf, 'END:VCARD'].join('\r\n'))[0], 'Apple Kontakte', 'vCard: Test']]; if (f.text != null) return [[window.KB_SIG_TEST.parseText(f.text), 'Mail', f.text]];
    const roh = f.tabText != null ? T.textTabelle(f.tabText.split('\n')) : f.rows; const rows = T.tabPrep(roh), au = T.tabAuto(rows); return rows.slice(1).map((r, i) => [T.tabRec(r, au.map), 'Excel', 'Zeile ' + (i + 2) + ' der importierten Liste: ' + r.filter(Boolean).join(' · ')]); };
  const ein = ([r, q, t]) => A.mkVorg(r, q, t, 'T'); const offen = v => v.status !== 'offen' ? null : v.fam ? (v.fam.entNeu || (!v.fam.items.length && v.fam.persons.every(p => p.pid || p.ent)) ? null : 'Haushalt ' + v.fam.nach + ': ' + v.fam.persons.filter(p => !p.pid && !p.ent).map(p => '+' + p.vorname).concat(v.fam.items.map(i => i.kind + ' ' + i.wert)).join(' | ')) : (l => l.length ? v.ziel + ' (' + v.grund + '): ' + l.map(i => i.label + ' ' + (i.alt || '–') + ' → ' + i.neu).join(' | ') : null)(v.items.filter(i => i.status === 'offen'));
  const fertig = v => { if (v.status !== 'offen') return; if (v.artFrage) act('vArt', { v: v.id, m: v.artFrage.vor || 'P' });
    if (v.fam) { if (weg === 'verworfen') act('famDrop', { v: v.id }); else { if (weg === 'gemischt') v.fam.items.forEach((i, k) => { if (k % 2) i.to = 'x'; }); A.famTake(v, true); } return; }
    if (weg === 'verworfen') { act('vDropAll', { v: v.id }); return; }
    const pre = v.items.find(i => i.status === 'offen' && (i.kind === 'person' || i.kind === 'org' && v.ziel === 'neu-org')); if (pre) A.takeItem(v, pre, true);
    if (weg === 'gemischt') v.items.filter(i => i.status === 'offen').forEach((i, k) => { if (k % 2) act('vDrop', { v: v.id, i: i.id }); });
    for (let n = 0; n < 4; n++) v.items.forEach(i => { if (i.status === 'offen') A.takeItem(v, i, true); }); if (X.vNothing(v)) act('vClose', { v: v.id }); };
  const res = { n: 0, voll: 0, rest: [] };
  faelle.forEach(f => { zurueck(); try { const n0 = S.per.length, o0 = S.org.length; const v1 = recs(f).map(r => { const v = ein(r); if (variante !== 'unbearbeitet') fertig(v); return v; }); A.syncLegacy();
      if (variante === 'geaendert') { S.per.slice(n0).forEach(p => { p.nachname += '-Neu'; if (p.funktion) p.funktion = 'Neu'; if (p.notiz) p.notiz = 'Neu'; if (p.titel) p.titel = 'Prof.'; }); S.org.slice(o0).forEach(o => { o.name += ' Neu'; }); S.kw.filter(k => k.quelle && ['Apple Kontakte', 'Mail', 'Excel'].includes(k.quelle) && k.von === A.U().user && k.status === 'aktiv').forEach(k => { k.status = 'archiviert'; k.bis = '2026-12-23'; }); A.syncLegacy(); }
      if (variante === 'dritter') recs(f).forEach(r => A.entZu(ein(r)));
      const zwei = variante === 'apple' ? [...S.per.slice(n0).map(p => p.id), ...S.org.slice(o0).map(o => o.id)].map(id => [A.parseVcard(A.toVcard(id).split('\n').filter(l => !/^(UID|X-KONTAKTBASIS-ID)/.test(l)).join('\n'))[0], 'Apple Kontakte', 'vCard: x']) : recs(f).map(r => { if (variante === 'schreibweise') anders(r[0]); return r; });
      zwei.forEach(r => { const neu = variante === 'neues' ? ['ganz.neu@example.net', '0999 7654321'] : null; if (neu) { r[0].emails.push({ wert: neu[0], typ: 'privat' }); r[0].phones.push({ wert: neu[1], typ: 'privat' }); }
        const v = ein(r); A.entZu(v); let w = offen(v); if (neu) { const z = x => String(x).replace(/\D/g, '').replace(/^49/, '0'); const l = v.status !== 'offen' ? [] : v.fam ? v.fam.items.filter(i => i.kind === 'kw').map(i => i.wert) : v.items.filter(i => i.status === 'offen' && i.kind === 'kw').map(i => i.neu); w = v.entDop || (weg === 'verworfen' || l.length === 2) && l.includes(neu[0]) && l.some(x => z(x) === z(neu[1])) ? null : 'gefragt: ' + l.join(', ') + ' / ' + w + ' [' + v.status + ']'; } res.n++; if (!w) res.voll++; else res.rest.push('[' + f.q + '] ' + f.name + ' :: ' + w); }); } catch (e) { res.n++; res.rest.push('[' + f.q + '] ' + f.name + ' :: FEHLER ' + e.message + ' ' + String(e.stack).split('\n')[1]); } });
  zurueck(); A.render(); return res; }, { faelle: lade(), weg, variante });
