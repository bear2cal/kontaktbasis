/* ---------- Sprache der Oberfläche: Deutsch (Standard) oder Englisch, je Gerät gemerkt ----------
   Die App selbst ist auf Deutsch geschrieben. Ist Englisch gewählt, übersetzt diese Datei nur die Anzeige:
   jeder sichtbare Text, Platzhalter, Tooltip und jede Vorlesehilfe wird beim Erscheinen in der Übersetzungstabelle
   (i18n-en.js) nachgeschlagen. Daten werden nie verändert: Mappe, Spaltennamen, Exporte, vCards, Gruppennamen
   und Briefanschriften (Format des Ziellandes) bleiben, wie sie sind.

   Nachschlagen in dieser Reihenfolge:
   1. ganzer Text genau so in der Tabelle
   2. Vorlage mit Lücken, z. B. „{0} Kontakte“ → „{0} contacts“; der Inhalt der Lücke wird selbst nachgeschlagen
   3. Teile zwischen „ · “, „ – “, „ → “, „: “ einzeln
   Nicht übersetzt werden Gruppennamen (protect), Eingabefelder, <address> und alles mit translate="no".
*/
(function () {
  'use strict';
  const KEY = 'kb-lang';
  const LANGS = [['de', 'Deutsch'], ['en', 'English']];
  let lang = 'de';
  try { lang = localStorage.getItem(KEY) === 'en' ? 'en' : 'de'; } catch (e) { /* privat */ }

  const DICT = window.KB_I18N_EN || {};
  const norm = s => String(s).replace(/ /g, ' ').replace(/\s+/g, ' ').trim();
  const exact = new Map();
  const tpls = [];        // [{re, en, order, lit, numOnly}]
  // Vorlagen mit nur einem festen Wort, deren Lücke trotzdem Namen enthalten darf
  const TEXT_OK = new Set(['{0} auswählen', '{1} auswählen', '{2} auswählen', '{3} auswählen', '{0} löschen', '{0} archivieren']);
  const letters = s => (s.match(/[A-Za-zÄÖÜäöüß]/g) || []).length;
  for (const [de, en] of Object.entries(DICT)) {
    if (!en) continue;
    const k = norm(de);
    if (!/\{\d+\}/.test(k)) { exact.set(k, en); continue; }
    // Vorlage: nur mit genug festem Text, sonst würde sie Daten treffen („{1} und {2}“)
    const lit = k.replace(/\{\d+\}/g, '');
    if (letters(lit) < 4) continue;
    const order = [];
    const src = k.split(/(\{\d+\})/).map(p => {
      const m = p.match(/^\{(\d+)\}$/);
      if (m) { order.push(m[1]); return '(.*?)'; }
      return p.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    }).join('');
    // Nur ein festes Wort ohne Satzzeichen („{0} Personen“, „Sprache {7}“): Lücke darf nur Zahlen enthalten
    const words = lit.split(/[^A-Za-zÄÖÜäöüß]+/).filter(w => w.length > 1).length;
    const numOnly = words < 2 && !/[,:;„“"()›→·]/.test(lit) && !TEXT_OK.has(k);
    tpls.push({ re: new RegExp('^' + src + '$'), en, order, lit: letters(lit), numOnly });
  }
  tpls.sort((a, b) => b.lit - a.lit);   // genauere Vorlagen zuerst

  let protectedSet = new Set();
  const cache = new Map();
  const SEP = /( · | – | → |: | \| )/;

  function look(s, depth) {
    if (!s || protectedSet.has(s)) return null;
    const e = exact.get(s);
    if (e !== undefined) return e;
    if (depth > 1) return null;
    for (const t of tpls) {
      const m = t.re.exec(s);
      if (!m) continue;
      if (t.numOnly && m.slice(1).some(v => /[A-Za-zÄÖÜäöüß]/.test(v))) continue;
      const vals = {};
      t.order.forEach((id, i) => { const v = m[i + 1]; vals[id] = v && /[A-Za-zÄÖÜäöüß]/.test(v) ? (trCore(v, depth + 1) || v) : v; });
      return t.en.replace(/\{(\d+)\}/g, (_, id) => vals[id] !== undefined ? vals[id] : '');
    }
    return null;
  }
  const SYM = /^([⚠✓✗★☆⌂▣›‹+•·…✎🗑↑↓→←]+\s*)(.+)$/u;
  function trCore(s, depth) {
    const hit = look(s, depth);
    if (hit !== null) return hit;
    const sym = depth <= 1 && SYM.exec(s);   // „⚠ Änderung …“, „· mit“
    if (sym) { const r = trCore(sym[2], depth + 1); if (r !== null) return sym[1] + r; }
    if (depth > 1 || !SEP.test(s)) return null;
    const parts = s.split(SEP);
    let changed = false;
    const out = parts.map((p, i) => {
      if (i % 2) return p;
      const t = p.trim();
      if (!t) return p;
      const r = look(t, depth + 1);
      if (r === null) return p;
      changed = true;
      return p.replace(t, r);
    });
    return changed ? out.join('') : null;
  }
  /** Übersetzt einen Text der Oberfläche; ohne Treffer kommt er unverändert zurück. */
  function t(text) {
    if (lang !== 'en' || text == null) return text;
    const raw = String(text);
    const k = norm(raw);
    if (!k || !/[A-Za-zÄÖÜäöüß]/.test(k)) return raw;
    let r = cache.get(k);
    if (r === undefined) {
      r = trCore(k, 0);
      // Liegt die Mappe in Google Drive, heißen dieselben Sätze nur anders: über die OneDrive-Fassung nachschlagen
      if (r === null && /Google/.test(k)) { const u = trCore(k.replace(/Google Drive/g, 'OneDrive').replace(/Google/g, 'Microsoft'), 0); if (u !== null) r = u.replace(/OneDrive/g, 'Google Drive').replace(/Microsoft/g, 'Google'); }
      if (cache.size > 20000) cache.clear();
      cache.set(k, r);
    }
    if (r === null) return raw;
    const lead = raw.match(/^\s*/)[0], trail = raw.match(/\s*$/)[0];
    return lead + r + trail;
  }

  /* ---------- DOM ---------- */
  const ATTRS = ['placeholder', 'title', 'aria-label'];
  const SKIP = /^(SCRIPT|STYLE|TEXTAREA|NOSCRIPT|TEMPLATE|ADDRESS|CODE|PRE)$/;
  const DE_TEXT = '__kbDe', DE_ATTR = '__kbDeAttr', EN_TEXT = '__kbEn';
  function skipped(el) {
    for (let e = el; e && e.nodeType === 1; e = e.parentElement) {
      if (SKIP.test(e.tagName) || e.isContentEditable || e.getAttribute('translate') === 'no' || e.classList.contains('notranslate')) return true;
    }
    return false;
  }
  function doText(n) {
    const v = n.nodeValue;
    if (n[EN_TEXT] === v) return;           // haben wir selbst gesetzt
    if (!v || !/[A-Za-zÄÖÜäöüß]/.test(v)) return;
    if (!n.parentElement || skipped(n.parentElement)) return;
    const r = t(v);
    n[DE_TEXT] = v;
    // Auswahllisten ohne eigenes value liefern sonst den übersetzten Text als Wert („private“ statt „privat“) und der landet in den Daten
    const o = n.parentElement; if (r !== v && o && o.tagName === 'OPTION' && !o.hasAttribute('value')) o.setAttribute('value', v.replace(/\s+/g, ' ').trim());
    if (r !== v) { n[EN_TEXT] = r; n.nodeValue = r; } else n[EN_TEXT] = v;
  }
  function doAttrs(el) {
    if (/^(SCRIPT|STYLE|ADDRESS|CODE|PRE)$/.test(el.tagName) || (el.parentElement && skipped(el.parentElement)) || el.getAttribute('translate') === 'no') return;
    for (const a of ATTRS) {
      const v = el.getAttribute(a);
      if (!v) continue;
      const store = el[DE_ATTR] || (el[DE_ATTR] = {});
      if (store[a] && store[a].en === v) continue;
      const r = t(v);
      store[a] = { de: v, en: r };
      if (r !== v) el.setAttribute(a, r);
    }
    if (el.tagName === 'INPUT' && /^(button|submit|reset)$/i.test(el.type) && el.value) {
      const store = el[DE_ATTR] || (el[DE_ATTR] = {});
      if (!(store.value && store.value.en === el.value)) { const v = el.value, r = t(v); store.value = { de: v, en: r }; if (r !== v) el.value = r; }
    }
  }
  function walk(root) {
    if (!root) return;
    if (root.nodeType === 3) { doText(root); return; }
    if (root.nodeType !== 1 && root.nodeType !== 9 && root.nodeType !== 11) return;
    if (root.nodeType === 1) { doAttrs(root); if (skipped(root)) return; }
    const w = document.createTreeWalker(root, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT, {
      acceptNode: n => (n.nodeType === 1 && SKIP.test(n.tagName)) ? (doAttrs(n), NodeFilter.FILTER_REJECT) : NodeFilter.FILTER_ACCEPT
    });
    let n;
    while ((n = w.nextNode())) { if (n.nodeType === 3) doText(n); else doAttrs(n); }
  }
  let obs = null;
  function start() {
    if (obs || !document.body) return;
    walk(document.body);
    if (document.title) document.title = t(document.title);
    obs = new MutationObserver(list => {
      for (const m of list) {
        if (m.type === 'childList') m.addedNodes.forEach(walk);
        else if (m.type === 'characterData') doText(m.target);
        else if (m.type === 'attributes') doAttrs(m.target);
      }
    });
    obs.observe(document.body, { childList: true, subtree: true, characterData: true, attributes: true, attributeFilter: ATTRS });
  }
  function stop() {
    if (obs) { obs.disconnect(); obs = null; }
    // Deutsch wiederherstellen
    const w = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT);
    let n;
    while ((n = w.nextNode())) {
      if (n.nodeType === 3) { if (n[DE_TEXT] !== undefined && n.nodeValue === n[EN_TEXT]) n.nodeValue = n[DE_TEXT]; delete n[DE_TEXT]; delete n[EN_TEXT]; }
      else if (n[DE_ATTR]) {
        for (const [a, v] of Object.entries(n[DE_ATTR])) {
          if (a === 'value') { if (n.value === v.en) n.value = v.de; } else if (n.getAttribute(a) === v.en) n.setAttribute(a, v.de);
        }
        delete n[DE_ATTR];
      }
    }
  }
  function applyLang() {
    document.documentElement.lang = lang;
    if (lang === 'en') start(); else stop();
  }

  window.KB_I18N = {
    get lang() { return lang; },
    LANGS,
    t,
    /** Gruppennamen und andere Daten, die nie übersetzt werden dürfen */
    protect(list) {
      const s = new Set((list || []).map(norm).filter(Boolean));
      if (s.size === protectedSet.size && [...s].every(x => protectedSet.has(x))) return;
      protectedSet = s; cache.clear();
    },
    /** Sprache wechseln und merken (nur dieses Gerät) */
    set(l) {
      lang = l === 'en' ? 'en' : 'de';
      try { localStorage.setItem(KEY, lang); } catch (e) { /* privat */ }
      cache.clear();
      applyLang();
    },
    /** Datumsformat-Gebietsschema passend zur Sprache */
    locale() { return lang === 'en' ? 'en-GB' : 'de-DE'; },
    _stats() { return { exact: exact.size, templates: tpls.length }; }
  };
  if (document.body) applyLang(); else document.addEventListener('DOMContentLoaded', applyLang);
})();
