# Kontaktbasis: Testbetrieb einrichten

Die App ist eine Web-App. Sie läuft im Browser auf dem Mac und als Symbol auf dem iPhone. Sie liest und schreibt eine Excel-Mappe in eurem OneDrive. Die Mappe ist die einzige Datenquelle. Die App speichert keine Kontaktdaten auf einem fremden Server.

Ohne Anmeldung läuft die App im **Demo-Modus** mit erfundenen Beispieldaten. Was ihr dort ändert, bleibt nur im jeweiligen Browser.

Schritte mit 👤 könnt nur ihr selbst erledigen. Alles andere übernimmt Claude.

## Überblick

| # | Schritt | Wer | Dauer |
|---|---|---|---|
| 1 | Neue Version freigeben (Pull Request zusammenführen) | 👤 | 2 Min. |
| 2 | App bei Microsoft registrieren, Client-ID schicken | 👤 | 20 Min. |
| 3 | Client-ID eintragen | Claude | 5 Min. |
| 4 | Testmappe in OneDrive ablegen | 👤 | 5 Min. |
| 5 | App auf iPhone und Mac installieren, Mappe verbinden | 👤 | 10 Min. |
| 6 | Testweise befüllen (Apple Kontakte, Excel-Listen) | 👤 | 30 Min. |
| 7 | Rückmeldung geben | 👤 | |

## 1. 👤 Neue Version freigeben

Auf GitHub den Pull Request „App Version 2 für den Testbetrieb“ öffnen und **Merge pull request** klicken. Er enthält auch das neue Logo, der ältere Pull Request zum Logo kann danach geschlossen werden.

GitHub Pages ist für das Repository schon eingeschaltet. Die App liegt danach unter
**https://bear2cal.github.io/kontaktbasis/** (es kann ein paar Minuten dauern).

Falls die Adresse nicht erreichbar ist: **Settings › Pages**, bei „Source“ **Deploy from a branch** wählen, Branch **main**, Ordner **/ (root)**, **Save**.

## 2. 👤 Registrierung bei Microsoft

Damit die App nach eurer Anmeldung auf OneDrive zugreifen darf, braucht sie eine **Client-ID** von Microsoft.

Wichtig vorab: Mit einem reinen Privatkonto (wie Microsoft 365 Family) kann man keine App ohne eigenes „Verzeichnis“ registrieren. Den einfachsten Weg dorthin bietet ein kostenloses Azure-Konto. Microsoft prüft dabei meist die Identität per Kreditkarte. Die App-Registrierung selbst kostet nichts.

1. Auf https://azure.microsoft.com/free ein kostenloses Azure-Konto mit dem gemeinsamen Microsoft-Konto der Eltern anlegen.
2. https://entra.microsoft.com öffnen, dann **Anwendungen › App-Registrierungen › Neue Registrierung**.
3. Name: `Kontaktbasis`.
4. Unterstützte Kontotypen: **Konten in einem beliebigen Organisationsverzeichnis und persönliche Microsoft-Konten**.
5. Umleitungs-URI: Plattform **Single-Page-Anwendung (SPA)**, Adresse `https://bear2cal.github.io/kontaktbasis/` (mit Schrägstrich am Ende).
6. **Registrieren** klicken. Die **Anwendungs-ID (Client-ID)** kopieren und an Claude schicken. Sie ist kein Geheimnis.
7. Unter **API-Berechtigungen › Berechtigung hinzufügen › Microsoft Graph › Delegierte Berechtigungen** `Files.ReadWrite.All` hinzufügen (`User.Read` ist schon da).

## 3. Client-ID eintragen (Claude)

Erledigt: Die Client-ID steht in `config.js`. Die App zeigt unter **Einstellungen › Konten** die Anmeldung.

### Eigene Adresse (optional, z. B. `kontakte.stoffels.name`)

Die App nimmt als Rücksprung-Adresse nach der Anmeldung immer die Adresse, unter der sie gerade läuft. Für eine eigene Adresse ist im Code nichts zu ändern. Nötig sind drei Schritte:

1. 👤 Beim Anbieter von `stoffels.name` einen DNS-Eintrag anlegen: Typ **CNAME**, Name `kontakte` (oder der gewählte Name), Ziel `bear2cal.github.io`.
2. 👤 Auf GitHub **Settings › Pages › Custom domain** die Adresse eintragen, speichern und danach **Enforce HTTPS** einschalten (sobald GitHub das Zertifikat ausgestellt hat).
3. 👤 In Entra bei der App-Registrierung unter **Authentifizierung › Single-Page-Anwendung** die neue Adresse zusätzlich als Umleitungs-URI eintragen, z. B. `https://kontakte.stoffels.name/` (mit Schrägstrich am Ende).

Die alte Adresse leitet GitHub dann auf die neue um. Die Verbindung zur Mappe merkt sich jeder Browser je Adresse, nach dem Umzug also einmal neu anmelden und die Mappe verbinden. Die App auf iPhone und Mac einmal neu zum Home-Bildschirm bzw. Dock hinzufügen.

## 4. 👤 Testmappe in OneDrive ablegen

1. Die Datei `vorlage/Kontaktbasis_Test.xlsx` (leer) herunterladen. Sie liegt auch in der Projekt-Ablage unter `kontaktpflege/testbetrieb/`.
2. In OneDrive einen Ordner `Kontaktbasis` anlegen und die Datei hochladen.
3. Bei der Datei **Teilen › Link kopieren**.

Für einen ersten Blick mit Beispieldaten gibt es `Kontaktbasis_Demo.xlsx`. Die Personen darin sind erfunden.

**Im Test bitte keine Echtdaten-Mappe verwenden.** Die Testmappe ist eine Kopie, die ihr nach dem Test löschen oder als Start für den Echtbetrieb behalten könnt.

## 5. 👤 Installieren und verbinden

**Mac:** Die Adresse in Safari öffnen, **Ablage › Zum Dock hinzufügen**.
**iPhone:** Die Adresse in Safari öffnen, **Teilen › Zum Home-Bildschirm**.

Dann auf jedem Gerät einmal:

1. **Einstellungen › Konten › Mit Microsoft anmelden** (gemeinsames Konto der Eltern). Microsoft fragt einmal um Zustimmung.
2. Den Link aus Schritt 4 einfügen, **Mappe verbinden**.
3. **Einstellungen › Personen**: die Namen der Bearbeitenden eintragen. Sie stehen danach bei jeder Änderung im Protokoll.

Der Test läuft zuerst nur mit den Eltern. Clara kommt später dazu, weil ihre eigenen Kontakte sonst in der gemeinsamen Mappe sichtbar wären.

## 6. 👤 Testweise befüllen

Alles Neue läuft über den **Eingang** und wird dort freigegeben. Nichts landet ungefragt in der Mappe.

**Apple Kontakte (Mac):**
1. App **Kontakte** öffnen, links **Alle Kontakte**, dann **⌘A** (alle markieren).
2. **Ablage › Exportieren › vCard exportieren …** und speichern.
3. In der Kontaktbasis **Eingang › Apple / vCard**, Datei wählen, **Vorschläge erstellen**.
4. **Neue übernehmen** legt alle Kontakte an, die es noch nicht gibt. Doppelte Namen und unklare Fälle bleiben einzeln zur Prüfung stehen.
5. **Eindeutige übernehmen** übernimmt Änderungen an schon vorhandenen Kontakten, wenn E-Mail, Nummer oder Name eindeutig passen.

**Excel-Listen:** **Eingang › Excel / CSV**, Datei wählen. Die App ordnet bekannte Spalten selbst zu, den Rest wählt ihr. Treffer auf vorhandene Kontakte erscheinen als Änderungsvorschlag.

**Hinweise aus WhatsApp oder Mail (iPhone-Kurzbefehl, optional):**
1. In der App Kurzbefehle einen neuen Kurzbefehl „An Kontaktbasis“ anlegen. In den Details **Im Share-Sheet anzeigen** einschalten, Eingabe **Text**.
2. Aktion **Text codieren** (URL-Codierung) mit der Kurzbefehl-Eingabe.
3. Aktion **URL öffnen** mit `https://bear2cal.github.io/kontaktbasis/?kanal=WhatsApp&hinweis=` und direkt dahinter dem codierten Text.
4. In WhatsApp oder Mail Text markieren, **Teilen › An Kontaktbasis**. Der Hinweis landet im Eingang.

Im Test schreibt die App **nichts** zurück nach Apple Kontakte. Apple Kontakte bleibt unverändert.

## 7. 👤 Worauf ihr im Test achtet

- Stimmen die übernommenen Kontakte (Namen, Adressen, Familien)?
- Was ist umständlich oder fehlt?
- Ändert jemand die Mappe direkt in Excel, sieht die App das beim nächsten Öffnen. Gleichzeitige Änderungen an verschiedenen Zeilen gehen nicht verloren.

## Sicherung

**Einstellungen › App & Sicherung › Jetzt sichern** legt eine Kopie der Mappe im OneDrive-Ordner `Kontaktbasis Sicherungen` an. Die App sichert außerdem nach eurem eingestellten Rhythmus und behält die letzten Kopien. Ältere Stände findet ihr zusätzlich in OneDrive unter **Versionsverlauf**.

## Noch nicht getestet

Die Firmendaten aus Wikidata und die Postleitzahlen-Prüfung über OpenPLZ konnten vorab nicht online getestet werden. Fallen sie aus, arbeitet die App ohne sie weiter.

## Wie die Mappe aufgebaut ist

- Ein Blatt mit Tabelle je Bereich: Familien, Personen, Firmen, Kontaktwege, Anlässe, Eingang, Eigene Kontakte, Protokoll, Einstellungen.
- Je Anlass ein eigenes Blatt (Tabelle `tblA_…`) mit Ebene, Versanddatum, Rückmeldung und Notiz.
- Spalten mit „(App)“ zeigt die App nur an und überschreibt sie. Die Spalte „Weitere Daten“ enthält übrige Angaben und sollte nicht von Hand geändert werden.
- Die App schreibt nur geänderte Zeilen, erkennt sie an der ID und liest die Tabelle vorher neu. Das Protokoll wird nur ergänzt.

## Dateien

| Datei | Zweck |
|---|---|
| `index.html` | die App (aus `tools/prototyp.html` und `tools/app-real.js` gebaut) |
| `store.js` | Lesen und Schreiben der Mappe über Microsoft Graph, Demo-Modus |
| `config.js` | Client-ID |
| `version.json`, `sw.js` | Update-Erkennung, Offline-Start |
| `vendor/msal-browser.min.js` | Microsoft-Anmeldebibliothek (MSAL 3.28.1, MIT-Lizenz) |
| `manifest.webmanifest`, `icons/` | Installation als App, Logo |
| `vorlage/` | leere Testmappe und Demo-Mappe |
| `tools/build.py` | baut `index.html` und `version.json`: `python3 tools/build.py` |
