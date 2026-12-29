// Nachgebaute Adressbücher von Google (People) und Outlook (Graph) für den Abgleich, samt Google-Anmeldung. Nur für Tests.
const antwort = (route, status, body) => route.fulfill({ status, contentType: 'application/json', headers: { 'access-control-allow-origin': '*', 'access-control-allow-headers': '*', 'access-control-allow-methods': '*' }, body: body === null ? '' : JSON.stringify(body) });
const klon = x => JSON.parse(JSON.stringify(x));
class MockPeople {
  constructor() { this.per = new Map(); this.grp = []; this.n = 0; this.rufe = []; this.anmeldungen = []; this.scope = 'https://www.googleapis.com/auth/contacts'; }
  neu(p) { const rn = 'people/c' + (++this.n); p = klon(p); Object.assign(p, { resourceName: rn, etag: 'e' + this.n, metadata: { sources: [{ type: 'CONTACT', id: String(this.n), etag: 's' + this.n }] } }); this.per.set(rn, p); return this.nach(p); }
  // Google formt manches um, z. B. ergänzt es formattedValue
  nach(p) { (p.addresses || []).forEach(a => { a.formattedValue = [a.streetAddress, a.postalCode, a.city].filter(Boolean).join('\n'); }); if (this.umformen) this.umformen(p); return p; }
  id(abc) { return [...this.per.values()].find(p => (p.clientData || []).some(c => c.key === 'abc-id' && c.value === abc)); }
  handle(m, u, b) { const pfad = decodeURIComponent(u.pathname.slice(4)); this.rufe.push(m + ' ' + pfad); const e = (s, t) => { throw Object.assign(new Error(t || 'x'), { status: s }); };
    if (this.fehler) { const f = this.fehler; this.fehler = null; e(f[0], f[1]); }
    if (pfad === 'contactGroups' && m === 'GET') return { contactGroups: [{ resourceName: 'contactGroups/myContacts', name: 'myContacts', groupType: 'SYSTEM_CONTACT_GROUP' }, ...this.grp] };
    if (pfad === 'contactGroups') { const g = Object.assign(klon(b.contactGroup), { resourceName: 'contactGroups/g' + (++this.n), etag: 'x', groupType: 'USER_CONTACT_GROUP' }); if (this.grp.some(x => x.name === g.name)) e(409, 'exists'); this.grp.push(g); return klon(g); }
    if (/^contactGroups\//.test(pfad)) { if (m === 'DELETE') this.grp = this.grp.filter(g => g.resourceName !== pfad); else this.grp.find(g => g.resourceName === pfad).name = b.contactGroup.name; return {}; }
    if (pfad === 'people/me/connections') { const l = [...this.per.values()], ab = +(u.searchParams.get('pageToken') || 0); return { connections: klon(l.slice(ab, ab + 10)), nextPageToken: l.length > ab + 10 ? String(ab + 10) : undefined }; }
    if (pfad === 'people:batchGet') return { responses: u.searchParams.getAll('resourceNames').map(r => this.per.has(r) ? { requestedResourceName: r, person: klon(this.per.get(r)) } : { requestedResourceName: r, httpStatusCode: 404 }) };
    // Störung: angelegt wird noch, die Antwort kommt aber nicht mehr an
    if (pfad === 'people:batchCreateContacts' && this.stoer) { const [n, s, t] = this.stoer; this.stoer = n > 1 ? [n - 1, s, t] : null; if (s >= 500) b.contacts.forEach(c => this.neu(c.contactPerson)); e(s, t); }
    if (pfad === 'people:batchCreateContacts') return { createdPeople: b.contacts.map(c => ({ person: klon(this.neu(c.contactPerson)) })) };
    if (pfad === 'people:batchUpdateContacts') { const r = {}; for (const [rn, p] of Object.entries(b.contacts)) { const alt = this.per.get(rn); if (!alt) e(404, 'weg'); if (p.etag !== alt.etag) e(400, 'etag'); }
      for (const [rn, p] of Object.entries(b.contacts)) { const alt = this.per.get(rn), maske = (b.updateMask || '').split(','), rest = Object.fromEntries(Object.entries(alt).filter(([k]) => !maske.includes(k))), neu = Object.assign(klon(rest), klon(p), { photos: alt.photos, etag: 'e' + (++this.n), metadata: alt.metadata }); this.per.set(rn, neu); this.nach(neu); r[rn] = { person: klon(neu) }; } return { updateResult: r }; }
    if (pfad === 'people:batchDeleteContacts') { b.resourceNames.forEach(r => this.per.delete(r)); return {}; }
    let x; if (x = pfad.match(/^(people\/\w+):(updateContactPhoto|deleteContactPhoto)$/)) { const p = this.per.get(x[1]); if (x[2][0] === 'u') p.photos = [{ url: 'x', metadata: { source: { type: 'CONTACT' } } }]; else delete p.photos; p.etag = 'e' + (++this.n); return { person: klon({ etag: p.etag, metadata: p.metadata }) }; }
    e(400, 'Mock People: ' + m + ' ' + pfad); }
}
async function attachPeople(page, g) {
  await page.route(/^https:\/\/accounts\.google\.com\//, r => { const q = new URL(r.request().url()).searchParams; g.anmeldungen.push(Object.fromEntries(q)); const a = new URLSearchParams(g.ablehnen ? { error: g.ablehnen, state: q.get('state') } : { access_token: 'gt', expires_in: '3599', scope: g.scope, state: q.get('state') }); r.fulfill({ status: 302, headers: { Location: q.get('redirect_uri') + (g.anhang || '') + '#' + a } }); });
  await page.route(/^https:\/\/people\.googleapis\.com\//, r => { const q = r.request(); if (q.method() === 'OPTIONS') return antwort(r, 200, {}); let b = null; try { b = q.postDataJSON(); } catch (e) {}
    try { return antwort(r, 200, g.handle(q.method(), new URL(q.url()), b)); } catch (e) { return antwort(r, e.status || 500, { error: { message: e.message } }); } });
}
class MockOutlook {
  constructor() { this.per = new Map(); this.n = 0; this.rufe = []; this.fotos = {}; }
  id(abc) { return [...this.per.values()].find(c => (c.singleValueExtendedProperties || []).some(p => / Name abcId$/.test(p.id) && p.value === abc)); }
  neu(c) { c = Object.assign({ emailAddresses: [], homePhones: [], businessPhones: [], children: [], categories: [] }, klon(c), { id: 'AAMk' + (++this.n) + '=' }); this.per.set(c.id, c); return this.nach(c); }
  nach(c) { if (this.umformen) this.umformen(c); return c; }
  handle(m, url, b) { const u = new URL(url), pfad = decodeURIComponent(u.pathname).replace(/^\/v1\.0/, ''); this.rufe.push(m + ' ' + pfad); const e = (s, t) => { throw Object.assign(new Error(t || 'x'), { status: s }); }; let x;
    if (pfad === '/me/contacts' && m === 'GET') { const l = [...this.per.values()], ab = +(u.searchParams.get('$skip') || 0); return { value: klon(l.slice(ab, ab + 10)), '@odata.nextLink': l.length > ab + 10 ? 'https://graph.microsoft.com/v1.0/me/contacts?$skip=' + (ab + 10) : undefined }; }
    if (pfad === '/me/contacts') { if (this.drossel) { this.drossel--; e(429, 'langsamer'); } const c = klon(this.neu(b)); delete c.singleValueExtendedProperties; return c; }
    if (x = pfad.match(/^\/me\/contacts\/([^/]+)\/photo\/\$value$/)) { if (this.ohneBild) e(400, 'keine Bilder'); this.fotos[x[1]] = true; return {}; }
    if (x = pfad.match(/^\/me\/contacts\/([^/]+)$/)) { const c = this.per.get(x[1]); if (!c) e(404, 'weg'); if (m === 'GET') return klon(c); if (m === 'DELETE') { this.per.delete(x[1]); return {}; }
      const ps = Object.fromEntries((c.singleValueExtendedProperties || []).map(p => [p.id, p])); (b.singleValueExtendedProperties || []).forEach(p => { ps[p.id] = p; }); Object.assign(c, b, { singleValueExtendedProperties: Object.values(ps) }); this.nach(c); const r = klon(c); delete r.singleValueExtendedProperties; return r; }
    e(400, 'Mock Outlook: ' + m + ' ' + pfad); }
}
async function attachOutlook(page, o) {
  await page.route(/^https:\/\/graph\.microsoft\.com\/v1\.0\/(me\/contacts|\$batch)/, r => { const q = r.request(); let b = null; try { b = q.postDataJSON(); } catch (e) {}
    if (/\$batch$/.test(q.url())) { if (!b.requests.some(x => /^\/me\/contacts/.test(x.url))) return r.fallback();
      return antwort(r, 200, { responses: b.requests.map(x => { try { return { id: x.id, status: 200, body: o.handle(x.method, 'https://graph.microsoft.com/v1.0' + x.url, x.body) }; } catch (e) { return { id: x.id, status: e.status || 500, headers: { 'Retry-After': '1' }, body: { error: { message: e.message } } }; } }) }); }
    try { return antwort(r, 200, o.handle(q.method(), q.url(), b)); } catch (e) { return antwort(r, e.status || 500, { error: { message: e.message } }); } });
}
module.exports = { MockPeople, attachPeople, MockOutlook, attachOutlook };
