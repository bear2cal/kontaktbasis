# Regelmäßige Prüfungen von ABC Kontakte

Vier Prüfungen halten die App aktuell, sicher, stimmig und einfach. Jede hat einen eigenen Rhythmus und einen eigenen Agenten.
Vorschläge kommen immer einzeln zum Übernehmen oder Ablehnen. Ohne Freigabe wird nichts in die App übernommen.

| Prüfung | Rhythmus | Wer | Grundlage |
|---|---|---|---|
| Workflow-Prüfung | monatlich, am 2. um 9 Uhr | Workflow-Agent | Monatsbericht aus der App (Blatt „Nutzung“) |
| Sicherheit | laufend bei jeder Änderung, Agent jeden Montag | GitHub-Prüfungen + Sicherheits-Agent | `tools/sicherheit.js`, CodeQL, Dependabot, Secret-Scanning |
| Externe Prüfung mit Benchmarks | vierteljährlich (Jan, Apr, Jul, Okt) | unabhängiger Agent | nur App, Demodaten und Vergleichsprodukte |
| Logik- und Vollständigkeitsprüfung | monatlich, am 16. um 10:41 | Logik-Agent | App, Demo, Tests, getroffene Entscheidungen, Vergleichsprodukte |

## 1. Workflow-Prüfung (monatlich)

**In der App:** Die App zählt, welche Abläufe wie oft genutzt und wie oft abgebrochen werden (Dialog geöffnet und ohne
Speichern geschlossen), dazu Seiten- und Reiterwechsel. Sie speichert nur Ablauf-Namen und Zähler, nie Namen, Kontaktdaten,
Suchbegriffe oder Texte. Die Zähler landen mit dem nächsten ohnehin fälligen Speichern (höchstens alle 30 Minuten) im Blatt
„Nutzung“ der Mappe, eine Zeile je Monat, Gerät und Ablauf. Jedes Gerät schreibt nur seine eigenen Zeilen.
Abschalten je Gerät: Einstellungen › App & Sicherung › Nutzung der Abläufe › „Nicht mehr zählen“.

**Monatsbericht:** Einstellungen › App & Sicherung › „Monatsbericht … laden“ erzeugt `ABC-Kontakte-Nutzung-JJJJ-MM.md`
(Zähler aller Geräte, Eingang-Stau, Tage seit Wochenrunde und Sicherung). Diese Datei im Projekt hochladen.

**Agent:** wertet den Bericht aus (wenig genutzte Kernabläufe, hohe Abbruchquoten, Stau im Eingang, ausgelassene
Wochenrunden, Umwege über viele Klicks), vergleicht mit dem Vormonat und legt höchstens fünf Vorschläge einzeln vor.
Freigegebene Vorschläge setzt er als Pull Request um.

## 2. Sicherheit (laufend und wöchentlich)

Automatisch auf GitHub bei jedem Pull Request und jede Woche:

- **Sicherheit** (`.github/workflows/sicherheit.yml`, `tools/sicherheit.js`): mitgelieferte Bibliotheken (SheetJS, MSAL,
  Leaflet) gegen bekannte Lücken bei OSV.dev und auf neuere Versionen; Inhaltsschutz (CSP) streng und nur freigegebene
  Gegenstellen; Microsoft-Berechtigungen nur wie vereinbart; keine Schlüssel im Code. Bei einem ernsten Fund im Wochenlauf
  öffnet sie ein Issue „Sicherheitswarnung“ mit dem Label `sicherheit`.
- **Code-Scan** (`.github/workflows/codeql.yml`): CodeQL für JavaScript und die GitHub-Abläufe.
- **Dependabot** (`.github/dependabot.yml`): Updates für GitHub-Abläufe und Test-Werkzeuge.
- **Secret-Scanning mit Push-Schutz**: in den Repository-Einstellungen aktiv.

**Sicherheits-Agent (montags):** liest die Ergebnisse dieser Prüfungen, offene Sicherheits-Issues, Dependabot- und
Code-Scan-Warnungen, prüft neue Meldungen zu SheetJS, MSAL, Leaflet und Microsoft Graph sowie die Domains in der CSP.
Bei einem kritischen oder hohen Fund bereitet er sofort einen Korrektur-PR vor und meldet sich. Ohne Fund gibt es nur eine
kurze Notiz.

Neue Gegenstelle oder neues Recht? Erst bewusst in `tools/sicherheit.js` (`CONNECT_OK`, `SCOPES_OK`) eintragen, sonst
schlägt die Prüfung an.

## 3. Externe Prüfung mit Benchmarks (vierteljährlich)

Ein zweiter, unabhängiger Agent prüft die App mit frischem Blick. Er bekommt bewusst **nicht** die Projekt-Notizen und
bisherigen Entscheidungen, sondern nur:

- die App selbst (dieses Repository, Demo mit `?demo=1`),
- die erfundenen Demodaten,
- aktuelle Vergleichsprodukte, die er selbst recherchiert (z.B. Apple Kontakte, BusyContacts, Cardhop, Contacts+,
  Covve, Dex, Clay, Monica, Google Contacts, Outlook-Kontakte) sowie aktuelle Maßstäbe zu Sicherheit (OWASP ASVS),
  Barrierefreiheit (WCAG 2.2) und Datenschutz.

Er schreibt einen Bericht mit Bewertung je Bereich und höchstens zehn Vorschlägen, die er als Karten einzeln zum
Übernehmen oder Ablehnen vorlegt. Erst danach gleicht der Projekt-Thread ab, was davon schon entschieden war.

## 4. Logik- und Vollständigkeitsprüfung (monatlich)

**Abgrenzung:** Die Workflow-Prüfung am 2. wertet aus, wie die App genutzt wird. Die Quartalsprüfung schaut bewusst ohne
Vorwissen auf die App. Diese Prüfung kennt die getroffenen Entscheidungen und sucht jeden Monat gezielt nach Logikbrüchen:
gleiche Sache an zwei Stellen verschieden, Sackgassen, Daten, die beim Zusammenführen, Löschen oder beim Austausch mit
Apple Kontakte und BusyContacts verloren gehen, Zählungen, die nicht stimmen, fehlende oder überflüssige Rückfragen.
Dazu vergleicht sie den Funktionsumfang mit Apple Kontakte, BusyContacts, Cardhop, Contacts+, Covve und Google Kontakte.

**Agent:** baut die App, lässt `tests/run.js` laufen, spielt alle Abläufe in der Demo durch, prüft besonders die seit dem
letzten Lauf gemergten Änderungen und legt die Befunde priorisiert (hoch, mittel, niedrig) als Bericht
`kontaktpflege/logik-pruefung/JJJJ-MM.md` vor. Die Person wählt aus, was umgesetzt wird; danach folgt ein Pull Request mit
Tests für jeden behobenen Befund (Abschnitt „Logikprüfung“ in `tests/run.js`). Lief die Prüfung im selben Monat schon von
Hand, entfällt der Lauf.
