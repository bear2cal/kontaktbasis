/* Google-Anmeldung für ABC Kontakte (gemeinsam für alles, was mit Google spricht).
 *
 * Kein Skript von Google in der App: Die Anmeldung läuft über eine Weiterleitung zur Google-Seite und zurück
 * (OAuth 2.0 für Web-Apps ohne Server), ohne Popup, also auch als App auf dem iPhone-Home-Bildschirm.
 * Google liefert dabei nur einen Zugang für etwa eine Stunde. Er liegt in sessionStorage dieses Fensters (sonst müsste
 * jedes Neuladen über Google laufen) und verschwindet mit dem Schließen. Ist die Person im Browser noch bei Google angemeldet, holt anmelden({still:true}) einen neuen
 * Zugang ohne Rückfrage (prompt=none).
 *
 * Diese Datei muss vor store.js laden: Sie nimmt die Antwort von Google aus der Adresse, bevor die
 * Microsoft-Anmeldung denselben Adressteil auswertet.
 */
(function () {
  'use strict';
  const WEG = 'kb-google-weg', ZUGANG = 'kb-google-zugang', JETZT = 'kb-google-jetzt';
  const RECHT = { kontakte: 'https://www.googleapis.com/auth/contacts', drive: 'https://www.googleapis.com/auth/drive.file' };
  let token = '', bis = 0, rechte = new Set(), rueck = null;
  const heim = () => location.origin + location.pathname.replace(/index\.html$/, '');
  const fehler = (msg, code, status) => Object.assign(new Error(msg), { code, status });
  const pause = ms => new Promise(r => setTimeout(r, ms));

  try { const j = JSON.parse(sessionStorage.getItem(JETZT)); if (j) { rechte = new Set(j.rechte); if (Date.now() < j.bis) { token = j.token; bis = j.bis; } } } catch (e) {}

  // Rückkehr von Google. Nur Antworten auf eine Anfrage aus genau diesem Fenster gelten (state).
  try {
    const q = new URLSearchParams(location.hash.slice(1)), st = q.get('state') || '';
    if (st.startsWith('kbg-')) {
      history.replaceState(null, '', location.pathname + location.search);
      let w = null; try { w = JSON.parse(sessionStorage.getItem(WEG)); sessionStorage.removeItem(WEG); } catch (e) {}
      if (w && w.state === st) {
        rueck = { zweck: w.zweck, ansicht: w.ansicht, fehler: q.get('error') || '' };
        if (q.get('access_token')) {
          token = q.get('access_token'); bis = Date.now() + (+q.get('expires_in') || 3600) * 1000 - 120e3;
          rechte = new Set((q.get('scope') || '').split(' '));
          try { sessionStorage.setItem(JETZT, JSON.stringify({ token, bis, rechte: [...rechte] })); } catch (e) {}
          // Bei Google lassen sich einzelne Rechte abwählen
          if (!w.rechte.every(r => rechte.has(r))) rueck.fehler = 'recht_fehlt';
        } else if (!rueck.fehler) rueck.fehler = 'kein_zugang';
      }
    }
  } catch (e) {}

  window.KB_GOOGLE = {
    RECHT, rueck, heim,
    // Client-ID und Google-Adresse: in der App eingetragen (Zugangs-IDs), sonst fest aus config.js (googleClientId).
    // am: wann die Client-ID eingetragen wurde, damit unter mehreren Geräten die neuere gilt
    zugang() { let z = {}; try { z = JSON.parse(localStorage.getItem(ZUGANG)) || {}; } catch (e) {} const c = window.KB_CONFIG || {}; return { clientId: z.clientId || c.googleClientId || '', email: z.email || '', am: z.clientId && z.am || 0, eigen: !!z.clientId }; },
    setzeZugang(z) { try { if (!z) { localStorage.removeItem(ZUGANG); return; }
      const alt = this.zugang(), id = z.clientId || '';
      localStorage.setItem(ZUGANG, JSON.stringify({ clientId: id, email: z.email || '', am: z.am || (alt.eigen && alt.clientId === id ? alt.am : Date.now()) })); } catch (e) {} },
    // Gibt es gerade einen gültigen Zugang mit diesen Rechten?
    hat(...r) { return !!token && Date.now() < bis && r.every(x => rechte.has(x)); },
    // Wie viele Millisekunden gilt der Zugang noch?
    rest() { return token ? Math.max(0, bis - Date.now()) : 0; },
    vergiss() { token = ''; bis = 0; try { sessionStorage.removeItem(JETZT); } catch (e) {} },
    // Google-Adresse für die nächste stille Anmeldung merken, eine eingetragene Client-ID bleibt unverändert
    merkeKonto(email) { const z = this.zugang(); this.setzeZugang({ clientId: z.eigen ? z.clientId : '', email }); },
    // Verlässt die Seite. Danach steht in KB_GOOGLE.rueck: {zweck, ansicht, fehler}.
    // waehlen: Google zeigt immer die Kontoauswahl (Entsperren, anderes Konto).
    // still: ohne jede Rückfrage; geht das nicht, kommt die Person sofort mit fehler (z. B. login_required) zurück.
    anmelden(o) {
      // Schon erteilte Rechte dieses Fensters mit anfragen, sonst verlöre die Mappe ihren Zugang, wenn die Kontakte einen neuen holen, und umgekehrt
      const z = this.zugang(), noetig = o.rechte || [], wollen = o.waehlen ? noetig : [...new Set([...noetig, ...Object.values(RECHT).filter(r => rechte.has(r))])];
      const state = 'kbg-' + [...crypto.getRandomValues(new Uint8Array(16))].map(x => x.toString(16).padStart(2, '0')).join('');
      sessionStorage.setItem(WEG, JSON.stringify({ state, zweck: o.zweck || '', ansicht: o.ansicht || null, rechte: noetig.filter(r => /^https:/.test(r)) }));
      const p = new URLSearchParams({ client_id: z.clientId, redirect_uri: heim(), response_type: 'token', scope: wollen.join(' '), include_granted_scopes: 'true', state });
      if (z.email) p.set('login_hint', z.email);
      if (o.still) p.set('prompt', 'none'); else if (o.waehlen) p.set('prompt', 'select_account');
      if (this.hinaus) this.hinaus();
      location.assign('https://accounts.google.com/o/oauth2/v2/auth?' + p);
    },
    // roh: Antwort als Bytes (Datei). Aufruf einer Google-Schnittstelle. einmalig: bei unklarem Ausgang nicht wiederholen (Anlegen liefe sonst doppelt)
    async ruf(method, url, body, einmalig, roh) {
      for (let n = 0; ; n++) {
        if (!token || Date.now() >= bis) throw fehler('Die Anmeldung bei Google ist abgelaufen', 'anmelden');
        let r;
        try { r = await fetch(url, { method, headers: Object.assign({ Authorization: 'Bearer ' + token }, body ? { 'Content-Type': 'application/json' } : {}), body: body ? JSON.stringify(body) : undefined }); }
        catch (e) { if (einmalig || n >= 2) throw fehler('Keine Verbindung zu Google', 'netz'); await pause(1500 * (n + 1)); continue; }
        if (r.ok && roh) return r.arrayBuffer();
        if (r.ok) { const t = await r.text(); return t ? JSON.parse(t) : {}; }
        let m = ''; try { m = ((await r.json()).error || {}).message || ''; } catch (e) {}
        if (r.status === 401) { this.vergiss(); throw fehler('Die Anmeldung bei Google ist abgelaufen', 'anmelden', 401); }
        if ((r.status === 429 || (r.status >= 500 && !einmalig)) && n < 6) { await pause(window.KB_TEST_TOKEN ? 20 : Math.min(60, 4 * 2 ** n) * 1000); continue; }
        if (r.status === 403 && /has not been used|is disabled|SERVICE_DISABLED/i.test(m)) throw fehler('Die nötige Schnittstelle ist bei Google noch nicht eingeschaltet', 'api', 403);
        throw fehler('Google meldet: ' + (m || r.status), r.status === 429 ? 'viel' : 'google', r.status);
      }
    }
  };
})();
