# Kontaktbasis-App einrichten

Die App ist eine Web-App. Sie läuft im Browser am Rechner und als Symbol auf dem iPhone-Home-Bildschirm. Sie liest und schreibt direkt die Excel-Mappe in OneDrive. Die Mappe bleibt die einzige Datenquelle, und die App speichert keine Kontaktdaten auf einem Server.

Ohne Einrichtung läuft die App im **Demo-Modus** mit den erfundenen Beispieldaten aus der Vorlage.

## Was einmal nötig ist

1. **Die App bekommt eine Webadresse.** Das übernimmt Claude, sobald entschieden ist, wo sie liegt (z. B. GitHub Pages).
2. **Die App wird bei Microsoft registriert.** Dafür vergibt Microsoft eine Client-ID. Nur mit ihr darf die App nach der Anmeldung auf OneDrive zugreifen.
3. **Die Client-ID kommt in `config.js`.** Das übernimmt Claude.
4. **Jede Person verbindet die App einmal mit der Mappe** (siehe unten).

## Schritt 2: Registrierung bei Microsoft

Wichtig vorab: Seit 2024 kann man mit einem reinen Privatkonto (wie Microsoft 365 Family) keine App mehr ohne eigenes „Verzeichnis“ registrieren. Man braucht dafür ein kostenloses Microsoft-Entra-Verzeichnis. Den einfachsten Weg dorthin bietet ein kostenloses Azure-Konto. Microsoft prüft dabei in der Regel die Identität, meist per Kreditkarte. Die App-Registrierung selbst kostet nichts. Kosten entstehen nur, wenn man in Azure andere, kostenpflichtige Dienste nutzt. Ob das Verzeichnis nach Ende der Azure-Testphase dauerhaft ohne Abo nutzbar bleibt, beschreibt Microsoft nicht eindeutig. Ein Verzeichnis, das länger ungenutzt bleibt, kann gelöscht werden. Die App nutzt es aber bei jeder Anmeldung.

1. Auf https://azure.microsoft.com/free ein kostenloses Azure-Konto mit dem gemeinsamen Microsoft-Konto der Eltern anlegen.
2. https://entra.microsoft.com öffnen, dann **Anwendungen › App-Registrierungen › Neue Registrierung**.
3. Name: `Kontaktbasis`.
4. Unterstützte Kontotypen: **Konten in einem beliebigen Organisationsverzeichnis und persönliche Microsoft-Konten**.
5. Umleitungs-URI: Plattform **Single-Page-Anwendung (SPA)**, Adresse = die Webadresse der App, `https://bear2cal.github.io/kontaktbasis/`. Den Schrägstrich am Ende mit eintragen.
6. **Registrieren** klicken. Die **Anwendungs-ID (Client-ID)** kopieren und an Claude schicken. Sie ist kein Geheimnis.
7. Unter **API-Berechtigungen** prüfen, dass `User.Read` vorhanden ist. Mit **Berechtigung hinzufügen › Microsoft Graph › Delegierte Berechtigungen** zusätzlich `Files.ReadWrite.All` hinzufügen. Beim ersten Anmelden fragt Microsoft jede Person einmal um Zustimmung.

`Files.ReadWrite.All` ist nötig, damit auch Clara die Mappe bearbeiten kann, die im OneDrive der Eltern liegt. Die App öffnet trotzdem nur die eine Mappe, deren Link ihr eintragt.

## Schritt 4: Jede Person verbindet sich einmal

1. Die Mappe in OneDrive mit Clara teilen (**Teilen › bestimmte Personen › kann bearbeiten**).
2. In OneDrive bei der Mappe **Teilen › Link kopieren**.
3. Die App öffnen, **Einstellungen › Mit Microsoft anmelden**, dann den Link einfügen und **Mappe verbinden** tippen.
4. Unter **Ich bearbeite als** den eigenen Namen wählen. Er steht danach bei jeder Änderung in „bearbeitet von“. Die Namen kommen aus dem Blatt **Listen**, Spalte **Bearbeiter**. Dort „Elternteil A/B“ durch eure Namen ersetzen.

## Auf dem iPhone

1. Die App in Safari öffnen, **Teilen › Zum Home-Bildschirm**.
2. Kurzbefehl „An Kontaktbasis“ anlegen:
   - In den Details **Im Share-Sheet anzeigen** einschalten, Eingabe: **Text**.
   - Aktion **Text codieren** (Modus: URL-Codierung) mit der Kurzbefehl-Eingabe.
   - Aktion **URL öffnen** mit `https://<adresse-der-app>/?hinweis=` und direkt dahinter dem codierten Text.
   - Optional die Quelle mitgeben: `…?kanal=WhatsApp&hinweis=…`
3. In WhatsApp oder Mail einen Text markieren, **Teilen › An Kontaktbasis**. Die App öffnet sich mit dem Text, und du tippst auf **In den Eingang legen**.

Damit ersetzt die App die Textdatei `Kontaktbasis_Eingang.txt` aus der bisherigen Anleitung. Hinweise landen direkt im Blatt **Eingang**.

## Was die App in der Mappe schreibt

- Nur in Eingabespalten. Die grauen Formelspalten bleiben unberührt.
- Neue Familien, Personen, Anlässe, Eingänge und Protokollzeilen kommen jeweils in die erste Zeile mit leerer ID der Tabellen `tblFamilien`, `tblPersonen`, `tblAnlaesse`, `tblEingang` und `tblProtokoll`.
- Jede Änderung an Familien und Personen setzt „bearbeitet von“ und „Zuletzt geprüft“ und schreibt eine Zeile ins Protokoll (alter und neuer Wert).
- Ein neuer Anlass legt einen Tab nach `Vorlage_Familie` bzw. `Vorlage_Person` an (Formeln und Zahlenformate). Die Auswahllisten (Datenüberprüfung) und Farben der Vorlage kann die Microsoft-Schnittstelle nicht kopieren. Danach trägt die App den Anlass im Blatt **Anlässe** ein und schreibt den Tab-Namen in **Historie Personen** und bei Familien-Anlässen auch in **Historie Familien**.
- Wer in Excel arbeitet, kann das wie bisher weiter tun. App und Excel sehen dieselben Daten. Nach Änderungen in Excel in der App **Einstellungen › Daten neu laden** tippen.

## Dateien

| Datei | Zweck |
|---|---|
| `index.html`, `styles.css`, `app.js` | Oberfläche |
| `store.js` | Lesen und Schreiben der Mappe über Microsoft Graph, Demo-Modus |
| `config.js` | Client-ID |
| `demo-data.js` | erfundene Beispieldaten für den Demo-Modus |
| `vendor/msal-browser.min.js` | Microsoft-Anmeldebibliothek (MSAL 3.28.1, MIT-Lizenz) |
| `manifest.webmanifest`, `sw.js`, `icons/` | Installation als App auf dem Home-Bildschirm |
