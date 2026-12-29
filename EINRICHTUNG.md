# ABC Kontakte: Testbetrieb einrichten

Die App ist eine Web-App. Sie läuft im Browser auf dem Mac und als Symbol auf dem iPhone. Sie liest und schreibt eine Excel-Mappe in eurem OneDrive. Die Mappe ist die einzige Datenquelle. Die App speichert keine Kontaktdaten auf einem fremden Server.

Beim ersten Öffnen zeigt die App die Anmeldung. Über „Demo mit erfundenen Beispieldaten ansehen“ lässt sie sich auch ohne Anmeldung ausprobieren. Was ihr in der Demo ändert, bleibt nur im jeweiligen Browser.

Schritte mit 👤 könnt nur ihr selbst erledigen. Alles andere übernimmt Claude.

## Überblick

| # | Schritt | Wer | Dauer |
|---|---|---|---|
| 1 | Neue Version freigeben (Pull Request zusammenführen) | 👤 | 2 Min. |
| 2 | App bei Microsoft registrieren | 👤 | 20 Min. |
| 3 | Client-ID in der App eintragen | 👤 | 5 Min. |
| 4 | Testmappe in OneDrive ablegen | 👤 | 5 Min. |
| 5 | App auf iPhone und Mac installieren, Mappe verbinden | 👤 | 10 Min. |
| 6 | Testweise befüllen (Apple Kontakte, Excel-Listen) | 👤 | 30 Min. |
| 7 | Rückmeldung geben | 👤 | |

## 1. 👤 Neue Version freigeben

Auf GitHub den Pull Request „App Version 2 für den Testbetrieb“ öffnen und **Merge pull request** klicken. Er enthält auch das neue Logo, der ältere Pull Request zum Logo kann danach geschlossen werden.

GitHub Pages ist für das Repository schon eingeschaltet. Die App liegt danach unter
**https://kontakte.stoffels.name/** (es kann ein paar Minuten dauern). Die Adresse ist in der Datei `CNAME` hinterlegt; bei IONOS zeigt ein CNAME-Eintrag `kontakte` auf `bear2cal.github.io`. In **Settings › Pages** steht sie als Custom domain, mit **Enforce HTTPS**.

Falls die Adresse nicht erreichbar ist: **Settings › Pages**, bei „Source“ **Deploy from a branch** wählen, Branch **main**, Ordner **/ (root)**, **Save**.

## 2. 👤 Registrierung bei Microsoft

Damit die App nach eurer Anmeldung auf OneDrive zugreifen darf, braucht sie eine **Client-ID** von Microsoft.

Wichtig vorab: Mit einem reinen Privatkonto (wie Microsoft 365 Family) kann man keine App ohne eigenes „Verzeichnis“ registrieren. Den einfachsten Weg dorthin bietet ein kostenloses Azure-Konto. Microsoft prüft dabei meist die Identität per Kreditkarte. Die App-Registrierung selbst kostet nichts.

1. Auf https://azure.microsoft.com/free ein kostenloses Azure-Konto mit dem gemeinsamen Microsoft-Konto der Eltern anlegen.
2. https://entra.microsoft.com öffnen, dann **Anwendungen › App-Registrierungen › Neue Registrierung**.
3. Name: `Kontaktbasis` (interner Name bei Microsoft, die App heißt ABC Kontakte).
4. Unterstützte Kontotypen: **Konten in einem beliebigen Organisationsverzeichnis und persönliche Microsoft-Konten**.
5. Umleitungs-URI: Plattform **Single-Page-Anwendung (SPA)**, Adresse `https://kontakte.stoffels.name/` (mit Schrägstrich am Ende).
6. **Registrieren** klicken. Die **Anwendungs-ID (Client-ID)** kopieren. Sie ist kein Geheimnis und wird in Schritt 3 eingetragen.
7. Unter **API-Berechtigungen › Berechtigung hinzufügen › Microsoft Graph › Delegierte Berechtigungen** `Files.ReadWrite` und `Files.ReadWrite.All` hinzufügen (`User.Read` ist schon da). Die App fragt beim Anmelden nur `Files.ReadWrite` an, also die eigenen Dateien. `Files.ReadWrite.All` (auch Dateien, die andere Konten freigegeben haben) fordert sie erst an, wenn jemand den Auszug für Clara einrichtet, Vorschläge von Clara liest oder eine fremde Mappe öffnet. Microsoft fragt dann einmal zusätzlich um Zustimmung.

## 3. Zugangs-IDs in der App eintragen

Erledigt: Die IDs von Microsoft und Google stehen als Vorgabe in `config.js` und gelten auf jedem Gerät. Wer die App selbst neu registriert hat, trägt die eigene ID in der App ein:

- Vor der Anmeldung: auf der Startseite **Zugangs-IDs eintragen oder ändern**.
- Später: **Einstellungen › Konten › Zugangs-IDs ansehen und ändern**.

Die App prüft die Form der ID und führt im selben Fenster durch das Anlegen, mit der genauen Weiterleitungsadresse zum Kopieren. Kennt Microsoft oder Google eine neue ID nicht, gilt beim nächsten Öffnen von selbst wieder die vorige. Passwörter und Clientschlüssel gehören nicht in die App.

**Weitere Geräte:** Hat die Anmeldung bei Google einmal geklappt, steht die Google-ID auch in der Mappe. Geräte, die dieselbe Mappe öffnen, übernehmen sie von selbst. Für ein ganz neues Gerät gibt es im selben Fenster **Einrichtungslink kopieren**. In der App auf dem iPhone-Home-Bildschirm den Link in eines der beiden Felder einsetzen, denn Safari und die App dort haben getrennte Speicher. Eine eigene Microsoft-ID gilt je Gerät und kommt ebenfalls mit dem Link mit.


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
2. Die App zeigt die Mappen, die sie in diesem OneDrive findet, mit Ordner, Zahl der Personen und letztem Eintrag im Verlauf. Die aktuelle steht oben. Auf jedem Gerät **dieselbe** Mappe öffnen. Welche ein schon verbundenes Gerät benutzt, steht dort unter **Einstellungen › Konten**. Wird keine gefunden: den Link aus Schritt 4 einfügen, **Verbinden**.
3. **Einstellungen › Familie & Rechte**: Namen eintragen. Wer etwas geändert hat, steht danach unter **Verlauf**.

Der Test läuft zuerst nur mit den Eltern. Clara bekommt eine eigene Mappe und liest die Familienkontakte nur (siehe nächster Abschnitt).

**Mehrere Personen gleichzeitig:** Alle, die mit dem gemeinsamen Konto angemeldet sind, können zugleich arbeiten. Was andere ändern, erscheint nach spätestens einer Minute von selbst. Ändern zwei denselben Kontakt an verschiedenen Stellen, gilt beides. Nur wenn beide dasselbe Feld verschieden ändern, fragt die App, welche Fassung gilt.

Öffnet jemand mit einem anderen Microsoft-Konto die Mappe der Eltern, zeigt die App alle Kontakte, Gruppen, Übersichten und Ehrentage **nur zum Lesen**. Exportieren geht, ändern nicht. Nach 15 Minuten ohne Eingabe sperrt sich die App und fragt beim Entsperren erneut bei Microsoft an.

## 5a. 👤 Clara einrichten (eigene Mappe, Familienkontakte nur lesen)

Clara arbeitet mit ihrem **eigenen Microsoft-Konto** und ihrer **eigenen Mappe**. Die Mappe der Eltern sieht sie nicht. Sie bekommt nur einen Auszug der Familienkontakte zum Lesen, und Änderungswünsche schickt sie als Vorschlag.

**Eltern (einmal):**
1. **Einstellungen › Familie & Rechte › Auszug für Clara**: Gruppen wählen (z. B. „Familie“), **Auszug anlegen**. Die App legt in eurem OneDrive die Datei „ABC Kontakte Familie für Clara (nur lesen).xlsx“ an und hält sie bei jeder Änderung aktuell.
2. **Mit Clara teilen**, Claras E-Mail-Adresse eintragen, **Jetzt teilen**. Microsoft schickt Clara einen Link, nur zum Lesen und nur mit Anmeldung.
3. Unter **Zugriff auf die Mappe** seht ihr, wer eure Mappe öffnen kann. Ein offener Link oder Schreibrecht für Clara wird rot markiert und lässt sich dort entfernen.

**Clara (einmal, auf ihrem iPhone oder Mac):**
1. Eine leere Mappe aus `vorlage/` in ihr eigenes OneDrive legen und den Link kopieren.
2. App öffnen, **Mit Microsoft anmelden** (ihr eigenes Konto), Link einfügen, **Meine eigene Mappe (Kind)** wählen, **Mappe verbinden**.
3. **Einstellungen › Familienkontakte**: den Link aus der E-Mail von Microsoft einfügen, **Laden**.
4. **Einstellungen › Vorschläge an die Eltern**: die E-Mail-Adresse der Eltern eintragen, **Teilen**. Die Eltern bekommen einen Link.

**Eltern (einmal):** **Einstellungen › Familie & Rechte › Vorschläge von Clara**: den Link aus Claras Mail einfügen, **Verbinden**. Danach holt **Jetzt abholen** Claras Vorschläge in den Eingang, und ihr gebt jeden einzeln frei.

## 5b. 👤 Mappe in Google Drive statt in OneDrive (wahlweise)

OneDrive bleibt der Standard. Wer möchte, legt die Mappe stattdessen in Google Drive ab. Sie ist dort eine Google-Tabelle mit denselben Blättern und Spalten.

**Einmal einrichten:** Damit die App sich bei Google anmelden darf, braucht sie eine Client-ID von Google. Sie ist angelegt und hinterlegt. Die Schritte 2 bis 4 müssen dazu bei Google vollständig erledigt sein.

1. https://console.cloud.google.com mit dem Google-Konto öffnen, in dem die Kontakte liegen sollen, und ein Projekt anlegen (Name z. B. `ABC Kontakte`).
2. Unter **APIs & Dienste › Bibliothek** die **Google Drive API** und die **Google Sheets API** einschalten, für den Abgleich mit Google Kontakte auch die **People API**.
3. Unter **Google Auth Platform** die Anmeldung einrichten (App-Name, E-Mail-Adresse, Zielgruppe **Extern**) und unter **Zielgruppe** das eigene Google-Konto als Testnutzer eintragen.
4. Unter **Google Auth Platform › Clients › Client erstellen** den Typ **Webanwendung** wählen. Als **autorisierte Weiterleitungs-URI** `https://kontakte.stoffels.name/` eintragen (mit Schrägstrich am Ende).
5. Die **Client-ID** in der App eintragen (Abschnitt 3). „Mit Google anmelden“ fragt von selbst danach, solange sie fehlt. Sie ist kein Geheimnis. Den Clientschlüssel braucht die App nicht.

Liegt die Mappe schon in Google Drive, darf die Client-ID nicht zu einem anderen Google-Projekt gehören, weil Google der App dann ihre eigene Mappe nicht mehr zeigt. Dafür zuerst zurück nach OneDrive umziehen.

**Umziehen:** **Einstellungen › Konten › Nach Google Drive umziehen**. Die App legt in Google Drive eine neue Mappe an, kopiert alles und vergleicht danach jede Zelle. Was unterwegs verloren ging oder abweicht, trägt sie selbst nach und prüft noch einmal. Erst wenn alles übereinstimmt, wechselt sie zur neuen Mappe. Bricht der Umzug ab, bleibt alles in OneDrive. Die alte Mappe ändert die App nicht. Daneben legt sie nur eine kleine Datei `ABC Kontakte Umzug.json` ab, damit andere Geräte vom Umzug erfahren und dort „Umstellen“ anbieten. Zurück nach OneDrive geht es auf demselben Weg.

**Gut zu wissen:**
- Die App sieht in Google Drive nur Dateien, die sie selbst angelegt hat, nie eure übrigen Dateien. Deshalb arbeiten alle mit **demselben Google-Konto**, andere Konten können die Mappe in der App nicht öffnen.
- Google gibt Web-Apps nur für etwa eine Stunde Zugang. Danach lädt die App in einer Arbeitspause kurz neu und holt einen neuen Zugang. Offene Änderungen bleiben dabei erhalten.
- Beim Entsperren nach 15 Minuten zeigt Google die Kontoauswahl. Ein Passwort verlangt Google dabei nicht jedes Mal.
- Der Auszug für Clara und ihre Vorschläge funktionieren nur mit einer Mappe in OneDrive.
- Es kommen die Tabellen der App mit, auch eigene Spalten darin. Eigene Blätter ohne Tabelle, Formeln, Farben und Diagramme aus Excel bleiben in der alten Mappe.
- Sicherungen liegen im Ordner `Kontaktbasis Sicherungen` in Google Drive. Google Drive legt auf dem Mac nur Verweise ab, Time Machine sichert die Kontakte dort also nicht mit. Die monatliche Kopie auf den Mac bleibt deshalb wichtig.

## 5c. 👤 Abgleich mit Google Kontakte und Outlook (freiwillig)

Beides steht in der App unter Einstellungen › Konten und lässt sich dort verbinden, starten, automatisch schalten und trennen.

- **Outlook:** „Outlook verbinden“ antippen und bei Microsoft einmal zustimmen (Recht `Contacts.ReadWrite`). An der Registrierung aus Schritt 2 ist nichts zu ändern.
- **Google:** „Google verbinden“ antippen, die Google-Adresse eintragen und bei Google einmal zustimmen. Es gilt dieselbe Client-ID wie für die Mappe in Google Drive (Abschnitt 5b), dort muss auch die **People API** eingeschaltet sein. Liegt die Mappe in Google Drive, muss es dasselbe Google-Konto sein.

So arbeitet der Abgleich:

- Jede Person, jeder Haushalt und jede Organisation wird dort ein eigener Kontakt, zugeordnet über eine unsichtbare Kennung. Outlook-Kontakte ohne diese Kennung fasst die App nie an.
- Kontakte, die schon bei Google liegen: Stimmen Name und dazu Nummer, E-Mail, Adresse oder Geburtstag überein, werden sie verknüpft statt doppelt angelegt. Ist nur der Name gleich, fragt der Eingang, und bis dahin entsteht bei Google nichts doppelt. Angaben, die nur bei Google stehen, kommen als Vorschlag und bleiben dort erhalten. Gelöscht werden solche Kontakte bei Google nie, auch nicht beim Trennen.
- Kontakte, die es nur bei Google gibt, erscheinen im Eingang. Übernommene sind danach verknüpft, verworfene bleiben bei Google unverändert und werden nicht noch einmal gefragt. In der Vorschau zum ersten Abgleich lässt sich das für den Altbestand abwählen. Bilder kommen von Google nicht mit.
- Verglichen wird je Angabe. Was unterwegs nur verloren ging oder verstümmelt wurde, stellt die App still wieder her. Echte Änderungen von dort kommen als Vorschlag in den Eingang.
- Angaben ohne eigenes Feld stehen bei Google in eigenen Feldern, bei Outlook als lesbare Zeilen am Ende der Notiz (z. B. „Namenstag: 15.08.“). Von dort finden sie allein ins richtige Feld zurück.
- Automatisch läuft er nur, solange die App offen ist.

## 6. 👤 Testweise befüllen

Alles Neue läuft über den **Eingang** und wird dort freigegeben. Nichts landet ungefragt in der Mappe.

**Apple Kontakte (Mac):**
1. App **Kontakte** öffnen, links **Alle Kontakte**, dann **⌘A** (alle markieren).
2. **Ablage › Exportieren › vCard exportieren …** und speichern.
3. In ABC Kontakte **Eingang › Apple Kontakte**, Datei wählen, **Vorschläge erstellen**.
4. **Neue übernehmen** legt alle Kontakte an, die es noch nicht gibt. Doppelte Namen und unklare Fälle bleiben einzeln zur Prüfung stehen.
5. **Eindeutige übernehmen** übernimmt Änderungen an schon vorhandenen Kontakten, wenn E-Mail, Nummer oder Name eindeutig passen.

**Excel-Listen:** **Eingang › Datei**, Liste wählen. Die App ordnet bekannte Spalten selbst zu, den Rest wählt ihr. Treffer auf vorhandene Kontakte erscheinen als Änderungsvorschlag.

**Hinweise aus WhatsApp oder Mail (iPhone-Kurzbefehl, optional):**
1. In der App Kurzbefehle einen neuen Kurzbefehl „An ABC Kontakte“ anlegen. In den Details **Im Share-Sheet anzeigen** einschalten, Eingabe **Text**.
2. Aktion **Text codieren** (URL-Codierung) mit der Kurzbefehl-Eingabe.
3. Aktion **URL öffnen** mit `https://kontakte.stoffels.name/?kanal=WhatsApp&hinweis=` und direkt dahinter dem codierten Text.
4. In WhatsApp oder Mail Text markieren, **Teilen › An ABC Kontakte**. Der Hinweis landet im Eingang.

Im Test schreibt die App **nichts** zurück nach Apple Kontakte. Apple Kontakte bleibt unverändert.

## 7. 👤 Worauf ihr im Test achtet

- Stimmen die übernommenen Kontakte (Namen, Adressen, Familien)?
- Was ist umständlich oder fehlt?
- Ändert jemand die Mappe direkt in Excel, sieht die App das beim nächsten Öffnen. Gleichzeitige Änderungen gehen nicht verloren.

## Sicherung

**Einstellungen › App & Sicherung › Jetzt sichern** legt eine Kopie der Mappe im OneDrive-Ordner `Kontaktbasis Sicherungen` an. Die App sichert außerdem von selbst beim Öffnen, wenn die letzte Sicherung älter als 7 Tage ist, und behält die letzten Kopien. Jede Kopie enthält die ganze Mappe, also auch archivierte Kontakte und den Papierkorb. Ältere Stände findet ihr zusätzlich in OneDrive unter **Versionsverlauf**.

## Noch nicht getestet

Der Abgleich mit Google Kontakte und Outlook ist gegen nachgebaute Schnittstellen geprüft (`tests/abgleich.js`), noch nicht mit echten Konten.

Die Organisationsdaten aus Wikidata und die Postleitzahlen-Prüfung über OpenPLZ konnten vorab nicht online getestet werden. Fallen sie aus, arbeitet die App ohne sie weiter.

## Wie die Mappe aufgebaut ist

- Ein Blatt mit Tabelle je Bereich: Familien, Personen, Firmen (in der App „Organisationen“), Kontaktwege, Anlässe, Eingang, Eigene Kontakte, Protokoll, Bilder, Papierkorb, Einstellungen.
- Archivierte Kontakte bleiben in ihren Blättern (Familien, Personen, Firmen, Kontaktwege) und tragen in „Weitere Daten“ den Vermerk `archiv` mit Datum, Bearbeiter und Grund. Die App zeigt sie nur unter **Einstellungen › Archiv**.
- Gelöschte Kontakte stehen mit allen Angaben im Blatt **Papierkorb** (Tabelle `tblPapierkorb`), bis sie dort endgültig gelöscht werden. Die App legt das Blatt beim ersten Öffnen selbst an.
- Je Anlass ein eigenes Blatt (Tabelle `tblA_…`) mit Ebene, Versanddatum, Rückmeldung und Notiz.
- Spalten mit „(App)“ zeigt die App nur an und überschreibt sie. Die Spalte „Weitere Daten“ enthält übrige Angaben und sollte nicht von Hand geändert werden.
- Die App schreibt nur geänderte Zeilen, erkennt sie an der ID und liest die Tabelle vorher neu. Das Protokoll wird nur ergänzt.

## Dateien

| Datei | Zweck |
|---|---|
| `index.html` | die App (aus `tools/prototyp.html` und `tools/app-real.js` gebaut) |
| `store.js` | Lesen und Schreiben der Mappe über Microsoft Graph, Demo-Modus |
| `google.js` | Google-Anmeldung (gemeinsam für Google Drive und Google Kontakte) |
| `store-google.js` | Mappe als Google-Tabelle in Google Drive |
| `config.js` | Vorgabe für die Client-IDs (in der App änderbar) |
| `tools/abgleich.js` | Abgleich mit Google Kontakte und Outlook (Teil von `index.html`) |
| `i18n.js`, `i18n-en.js` | Sprache der Oberfläche (Einstellungen › App & Sicherung › Sprache · Language): übersetzt nur die Anzeige, Tabelle Deutsch → Englisch in `i18n-en.js` |
| `version.json`, `sw.js` | Update-Erkennung, Offline-Start |
| `vendor/msal-browser.min.js` | Microsoft-Anmeldebibliothek (MSAL 3.28.1, MIT-Lizenz) |
| `manifest.webmanifest`, `icons/` | Installation als App, Logo |
| `vorlage/` | leere Testmappe und Demo-Mappe |
| `tools/build.py` | baut `index.html` und `version.json`: `python3 tools/build.py` |
