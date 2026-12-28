#!/usr/bin/env node
/* Sicherheitsprüfung von ABC Kontakte. Läuft bei jedem Pull Request und jeden Montag (.github/workflows/sicherheit.yml)
 * und ist Grundlage des wöchentlichen Sicherheits-Agenten.
 *  1. Mitgelieferte Bibliotheken (vendor/): bekannte Sicherheitslücken laut OSV.dev und neuere Versionen
 *  2. Inhaltsschutz (CSP) in index.html: streng genug, nur bekannte Gegenstellen
 *  3. Microsoft-Berechtigungen in config.js: nur die vereinbarten Rechte
 *  4. Keine Skripte von fremden Adressen, keine Schlüssel im Code
 * Ausgabe: Bericht auf der Konsole und in $GITHUB_STEP_SUMMARY; Exit 1 bei einem Fund der Stufe „kritisch“ oder „hoch“.
 * Aufruf: node tools/sicherheit.js [--offline]   (offline: ohne Abfrage von OSV und npm)
 */
const fs = require('fs'), path = require('path');
const ROOT = path.resolve(__dirname, '..');
const read = f => fs.readFileSync(path.join(ROOT, f), 'utf8');
const OFFLINE = process.argv.includes('--offline');
const funde = []; // {stufe: kritisch|hoch|mittel|hinweis, text}
const fund = (stufe, text) => funde.push({ stufe, text });

// Erlaubte Gegenstellen. Jede Erweiterung muss hier bewusst eingetragen werden.
const CONNECT_OK = ["'self'", 'https://graph.microsoft.com', 'https://login.microsoftonline.com', 'https://login.live.com', 'https://api.onedrive.com',
  'https://*.1drv.com', 'https://*.sharepoint.com', 'https://*.livefilestore.com', 'https://*.microsoftpersonalcontent.com', 'https://*.svc.ms',
  'https://people.googleapis.com', 'https://sheets.googleapis.com', 'https://www.googleapis.com',
  'https://openplzapi.org', 'https://nominatim.openstreetmap.org', 'https://www.wikidata.org', 'https://query.wikidata.org', 'https://commons.wikimedia.org'];
const SCOPES_OK = { scopes: ['User.Read', 'Files.ReadWrite'], scopesWide: ['User.Read', 'Files.ReadWrite.All'], scopesKontakte: ['Contacts.ReadWrite'] };

function bibliotheken() {
  const out = [];
  const x = read('vendor/xlsx.full.min.js').match(/version="(\d+\.\d+\.\d+)"/);
  if (x) out.push({ name: 'SheetJS', npm: 'xlsx', v: x[1], neuest: async () => { const r = await fetch('https://cdn.sheetjs.com/'); const t = await r.text(); const vs = [...t.matchAll(/xlsx-(\d+\.\d+\.\d+)/g)].map(m => m[1]); return vs.sort(cmp).pop(); } });
  else fund('hoch', 'SheetJS: Version in vendor/xlsx.full.min.js nicht erkennbar');
  const m = read('vendor/msal-browser.min.js').match(/msal-browser v(\d+\.\d+\.\d+)/);
  if (m) out.push({ name: 'MSAL (Microsoft-Anmeldung)', npm: '@azure/msal-browser', v: m[1] });
  const l = read('vendor/leaflet/leaflet.js').match(/Leaflet (\d+\.\d+\.\d+)/);
  if (l) out.push({ name: 'Leaflet (Karte)', npm: 'leaflet', v: l[1] });
  return out;
}
const cmp = (a, b) => { const x = a.split('.').map(Number), y = b.split('.').map(Number); for (let i = 0; i < 3; i++) if (x[i] !== y[i]) return x[i] - y[i]; return 0; };
// Liegt die Version in einem der gemeldeten Bereiche? (introduced ≤ v < fixed bzw. ≤ last_affected)
function betroffen(v, name, ver) {
  const aff = (v.affected || []).filter(a => !a.package || a.package.name === name);
  const ranges = aff.flatMap(a => (a.ranges || []).filter(r => r.type === 'SEMVER' || r.type === 'ECOSYSTEM'));
  // GitHub-Meldungen ohne Fix auf npm tragen die Obergrenze nur als Text, z.B. „<= 0.19.2“ oder „< 0.20.2“
  const grenzen = aff.map(a => ((a.database_specific || {}).last_known_affected_version_range || '').trim()).filter(Boolean);
  for (const g of grenzen) { const m = g.match(/^(<=?)\s*(\d+\.\d+\.\d+)$/); if (m && (m[1] === '<=' ? cmp(ver, m[2]) > 0 : cmp(ver, m[2]) >= 0)) return false; }
  if (process.env.SICHERHEIT_DEBUG) console.log('    Bereiche', v.id, JSON.stringify(aff.map(a => ({ r: a.ranges, d: a.database_specific }))));
  if (!ranges.length) return true;
  const ok = x => /^\d+\.\d+\.\d+/.test(x);
  return ranges.some(r => { let drin = false;
    for (const e of r.events || []) {
      if (e.introduced !== undefined) drin = e.introduced === '0' || (ok(e.introduced) && cmp(ver, e.introduced) >= 0) ? true : drin;
      if (e.fixed !== undefined && ok(e.fixed) && cmp(ver, e.fixed) >= 0) drin = false;
      if (e.last_affected !== undefined && ok(e.last_affected) && cmp(ver, e.last_affected) > 0) drin = false;
    }
    return drin; });
}
const stufeVon = v => { const s = ((v.database_specific || {}).severity || '').toUpperCase(); return s === 'CRITICAL' ? 'kritisch' : s === 'HIGH' ? 'hoch' : s === 'MODERATE' || s === 'MEDIUM' ? 'mittel' : 'hinweis'; };

async function pruefeBibliotheken() {
  const libs = bibliotheken();
  for (const b of libs) {
    if (OFFLINE) { fund('hinweis', `${b.name} ${b.v}: ohne Netz nicht gegen OSV geprüft`); continue; }
    try {
      const r = await fetch('https://api.osv.dev/v1/query', { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ version: b.v, package: { name: b.npm, ecosystem: 'npm' } }) });
      const j = await r.json();
      // Bei SheetJS endet npm bei 0.18.5; OSV meldet daher auch spätere Versionen von cdn.sheetjs.com. Deshalb die
      // Versionsbereiche der Meldung selbst nachrechnen und nur wirklich betroffene Versionen melden.
      j.vulns = (j.vulns || []).filter(v => betroffen(v, b.npm, b.v));
      (j.vulns || []).forEach(v => fund(stufeVon(v), `${b.name} ${b.v}: bekannte Lücke ${[v.id, ...(v.aliases || [])].join(' / ')} – ${v.summary || 'siehe osv.dev'}`));
      if (!(j.vulns || []).length) console.log(`  ✓ ${b.name} ${b.v}: keine bekannte Lücke (OSV)`);
    } catch (e) { fund('mittel', `${b.name}: OSV-Abfrage fehlgeschlagen (${e.message})`); }
    try {
      const neu = b.neuest ? await b.neuest() : (await (await fetch('https://registry.npmjs.org/' + encodeURIComponent(b.npm) + '/latest')).json()).version;
      if (neu && cmp(neu, b.v) > 0) fund(neu.split('.')[0] !== b.v.split('.')[0] ? 'hinweis' : 'mittel', `${b.name}: neuere Version ${neu} verfügbar (eingesetzt ${b.v})`);
    } catch (e) { fund('hinweis', `${b.name}: neueste Version nicht ermittelbar (${e.message})`); }
  }
}

function pruefeCsp() {
  const html = read('index.html');
  const m = html.match(/<meta http-equiv="Content-Security-Policy" content="([^"]+)">/);
  if (!m) { fund('kritisch', 'index.html hat keinen Inhaltsschutz (CSP)'); return; }
  const d = Object.fromEntries(m[1].split(';').map(x => x.trim()).filter(Boolean).map(x => { const [k, ...v] = x.split(/\s+/); return [k, v]; }));
  const script = d['script-src'] || [];
  if (script.includes("'unsafe-inline'") || script.includes("'unsafe-eval'") || script.some(s => /^https?:|^\*/.test(s))) fund('hoch', 'CSP script-src erlaubt Inline-, eval- oder fremde Skripte: ' + script.filter(s => !s.startsWith("'sha256")).join(' '));
  for (const k of ['object-src', 'base-uri']) if (!d[k] || d[k][0] !== "'none'") fund('mittel', `CSP ${k} ist nicht 'none'`);
  if (!d['default-src'] || d['default-src'].join(' ') !== "'self'") fund('mittel', "CSP default-src ist nicht 'self'");
  // Die Microsoft-Anmeldung erneuert sich still in einem unsichtbaren Fenster, das am Ende wieder diese Seite lädt
  if (!(d['frame-src'] || []).includes("'self'")) fund('hoch', "CSP frame-src ohne 'self': stilles Erneuern der Microsoft-Anmeldung scheitert (monitor_window_timeout)");
  const neu = (d['connect-src'] || []).filter(h => !CONNECT_OK.includes(h));
  if (neu.length) fund('hoch', 'CSP connect-src enthält nicht freigegebene Gegenstellen: ' + neu.join(' ') + ' (bewusst in tools/sicherheit.js eintragen)');
  if (!funde.some(f => f.text.startsWith('CSP'))) console.log('  ✓ Inhaltsschutz (CSP) streng, nur freigegebene Gegenstellen');
  const ext = [...html.matchAll(/<script[^>]+src="([^"]+)"/g)].map(x => x[1]).filter(s => /^(https?:)?\/\//.test(s));
  if (ext.length) fund('hoch', 'Skripte von fremden Adressen: ' + ext.join(', '));
}

function pruefeRechte() {
  const c = read('config.js');
  for (const [k, soll] of Object.entries(SCOPES_OK)) {
    const m = c.match(new RegExp(k + ":\\s*\\[([^\\]]*)\\]"));
    const ist = m ? [...m[1].matchAll(/'([^']+)'/g)].map(x => x[1]) : [];
    const mehr = ist.filter(s => !soll.includes(s));
    if (mehr.length) fund('hoch', `Microsoft-Berechtigung ${k} erweitert: ${mehr.join(', ')} (vereinbart: ${soll.join(', ')})`);
  }
  if (/Mail\.|Contacts\.(?!ReadWrite'\])|Sites\.|offline_access.*Directory/.test(c)) fund('hoch', 'config.js fordert Rechte außerhalb von Dateien und Kontakten an');
  else console.log('  ✓ Microsoft-Berechtigungen wie vereinbart');
}

// Google: nur Kontakte und die von der App selbst angelegten Dateien, nie das ganze Google Drive
function pruefeGoogle() {
  const ok = ['contacts', 'drive.file'], ist = [...(read('google.js') + read('store-google.js') + read('store.js')).matchAll(/googleapis\.com\/auth\/([\w.]+)/g)].map(m => m[1]).filter(x => !ok.includes(x));
  if (ist.length) fund('hoch', 'Google-Berechtigung erweitert: ' + ist.join(', ')); else console.log('  ✓ Google-Berechtigungen wie vereinbart');
}

function pruefeSchluessel() {
  const muster = [[/AKIA[0-9A-Z]{16}/, 'AWS-Schlüssel'], [/ghp_[A-Za-z0-9]{36}/, 'GitHub-Token'], [/sk-[A-Za-z0-9]{32,}/, 'API-Schlüssel'], [/-----BEGIN [A-Z ]*PRIVATE KEY-----/, 'privater Schlüssel'],
    [/client_secret\s*[:=]\s*['"][^'"]{8,}/i, 'Client-Secret'], [/eyJ[A-Za-z0-9_-]{20,}\.eyJ[A-Za-z0-9_-]{20,}\./, 'Anmelde-Token (JWT)']];
  const dateien = ['index.html', 'store.js', 'google.js', 'store-google.js', 'config.js', 'sw.js', 'i18n.js', 'i18n-en.js', ...fs.readdirSync(path.join(ROOT, 'tools')).map(f => 'tools/' + f).filter(f => /\.(js|py|html)$/.test(f))];
  let n = 0;
  for (const f of dateien) { const t = read(f); for (const [re, was] of muster) if (re.test(t)) { fund('kritisch', `${was} in ${f}`); n++; } }
  if (!n) console.log('  ✓ keine Schlüssel oder Tokens im Code');
}

(async () => {
  console.log('Sicherheitsprüfung ABC Kontakte');
  await pruefeBibliotheken(); pruefeCsp(); pruefeRechte(); pruefeGoogle(); pruefeSchluessel();
  const ord = ['kritisch', 'hoch', 'mittel', 'hinweis'];
  funde.sort((a, b) => ord.indexOf(a.stufe) - ord.indexOf(b.stufe));
  funde.forEach(f => console.log(`  ${f.stufe === 'hinweis' ? 'ℹ' : '✗'} [${f.stufe}] ${f.text}`));
  const ernst = funde.filter(f => f.stufe === 'kritisch' || f.stufe === 'hoch');
  const md = ['## Sicherheitsprüfung ABC Kontakte', '', funde.length ? funde.map(f => `- **${f.stufe}**: ${f.text}`).join('\n') : '- keine Funde', ''].join('\n');
  if (process.env.GITHUB_STEP_SUMMARY) fs.appendFileSync(process.env.GITHUB_STEP_SUMMARY, md);
  if (process.env.SICHERHEIT_BERICHT) fs.writeFileSync(process.env.SICHERHEIT_BERICHT, md);
  console.log(ernst.length ? ernst.length + ' ernste Funde' : 'Keine ernsten Funde');
  process.exit(ernst.length ? 1 : 0);
})();
