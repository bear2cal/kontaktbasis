/* Prüfsammlung: Geburtstage und Vornamen aus Notizen, Text und Tabellen. Nur erfundene Daten.
 * Gemeldet: „*Birthday“ wurde wiederholt als Name gelesen, Geburtstage landeten bei der falschen Person.
 * Bei neuen Fehlerfällen hier nachbauen (mit geänderten Namen).
 *
 * matrix: jeder Vorname × jede Schreibweise × mit und ohne Abschnitt „Kinder:“, als Notiz einer vCard von „Kai Probe“.
 *   Erwartet: der Vorname bekommt das Datum, niemand heißt wie eine Bezeichnung, Kai bekommt den Geburtstag nicht.
 * texte: Text einlesen (Visitenkarte, Nachricht) → Name und Geburtstag des Kontakts bzw. Personen im Haushalt.
 * tabellen: Excel/CSV mit Spalten „Geburtstag“/„Birthday“ und „Kinder“.
 */
const vornamen = [
  'Lotte', 'Anton', 'Søren', 'Bjørn', 'Åsa', 'Łukasz', 'Mikołaj', 'Çağla', 'Ömer', 'Şebnem', 'Zoë', 'Noé', 'Anaïs', 'Raphaël',
  'Siobhán', 'Ciarán', "O'Brien", "D'Angelo", 'Jean-Luc', 'Ana-María', 'María José', 'Íñigo', 'Jiří', 'Kateřina', 'Žofia', 'Đorđe',
  'Nguyễn Lan', 'Thành', 'Chukwuemeka', 'Ngozi', 'Kwame', 'Aiko', 'Wei', 'Li', 'Yusuf', 'Fatima', 'Ioana', 'Mia-Sophie', 'Matéo'
];
// Schreibweisen: {f: Name → Notizzeilen, soll: erwartetes Datum (1900- = ohne Jahr)}
const D = '2015-03-12';
const schreibweisen = [
  { f: n => n + '\n*Birthday 12.03.2015', soll: D },
  { f: n => n + ' *Birthday 12.03.2015', soll: D },
  { f: n => n + '\nBirthday 12.03.2015', soll: D },
  { f: n => n + ' Birthday: 12.03.2015', soll: D },
  { f: n => n + ' (*Birthday 12.03.2015)', soll: D },
  { f: n => n + ', *Birthday 12.03.2015', soll: D },
  { f: n => n + ' - *Birthday: 12.03.2015', soll: D },
  { f: n => n + ': *Birthday 12.03.2015', soll: D },
  { f: n => '*Birthday ' + n + ' 12.03.2015', soll: D },
  { f: n => n + "'s Birthday: 12.03.2015", soll: D },
  { f: n => n + ' *Birthday 2015-03-12', soll: D },
  { f: n => n + ' *Birthday 12/03/2015', soll: D },
  { f: n => n + ' *Birthday March 12, 2015', soll: D },
  { f: n => n + ' *Birthday 12th March 2015', soll: D },
  { f: n => n + ' *Birthday 12. März 2015', soll: D },
  { f: n => n + '\n* Birthday 12.03.2015', soll: D },
  { f: n => n + '\n**Birthday** 12.03.2015', soll: D },
  { f: n => n + '\nBIRTHDAY 12.03.2015', soll: D },
  { f: n => n + '\n*birthday 12.03.2015', soll: D },
  { f: n => n + '\nBday 12.03.2015', soll: D },
  { f: n => n + '\nB-Day 12.03.2015', soll: D },
  { f: n => n + '\nBirthdate 12.03.2015', soll: D },
  { f: n => n + '\nDate of birth: 12.03.2015', soll: D },
  { f: n => n + '\nDOB 12.03.2015', soll: D },
  { f: n => n + '\n🎂 12.03.2015', soll: D },
  { f: n => n + '\n🎂 Birthday 12.03.2015', soll: D },
  { f: n => n + '\n*Geburtstag 12.03.2015', soll: D },
  { f: n => n + '\nGeburtstag: 12.03.2015', soll: D },
  { f: n => n + '\nGeb. 12.03.2015', soll: D },
  { f: n => n + '\ngeboren am 12.03.2015', soll: D },
  { f: n => n + '\n* 12.03.2015', soll: D },
  { f: n => n + '\n*Birthday 12.03.', soll: '1900-03-12' },
  { f: n => n + '\n*Birthday\n12.03.2015', soll: D },
  { f: n => n + '\n✱ Birthday 12.03.2015', soll: D },
  { f: n => n + ' ★Birthday 12.03.2015', soll: D },
  { f: n => n + '\nCumpleaños: 12 de marzo de 2015', soll: D },
  { f: n => n + '\nAnniversaire 12 mars 2015', soll: D },
  { f: n => n + '\nCompleanno 12 marzo 2015', soll: D },
  { f: n => n + '\nVerjaardag 12-03-2015', soll: D },
  { f: n => n + '\nUrodziny 12 marca 2015', soll: D },
  { f: n => n + '\nDoğum günü 12.03.2015', soll: D },
  { f: n => n + '\nFödelsedag 2015-03-12', soll: D },
  { f: n => n + '\nFødselsdag 12.03.2015', soll: D },
  { f: n => n + '\nAniversário 12/03/2015', soll: D },
  { f: n => n + '\nSyntymäpäivä 12.03.2015', soll: D },
  { f: n => n + '\n*Birthday', soll: '' },
  { f: n => n + '\n*Anniversary 12.03.2015', soll: null }, // Hochzeitstag, kein Geburtstag, keine Person „Anniversary“
];
const ueberschriften = ['Kinder:', '', 'Children:', 'Kids:'];

// Text einlesen: vn/nn des Kontakts, geb des Kontakts, hh = Haushalt „Nachname: Person [Datum], K Kind [Datum]“
const texte = [
  { name: 'polnischer Name, *Birthday darunter', text: 'Łukasz Kowalski\n*Birthday 03.04.1980\nlukasz@example.org', vn: 'Łukasz', nn: 'Kowalski', geb: '1980-04-03' },
  { name: 'türkische Bezeichnung', text: 'Çağla Yılmaz\nDoğum günü: 12.03.1990\ncagla@example.org', vn: 'Çağla', nn: 'Yılmaz', geb: '1990-03-12' },
  { name: 'irischer Name mit Apostroph, Datum eine Zeile tiefer', text: "Siobhán O'Brien\nBirthday\n12.03.1985\n+353 1 000 0000", vn: 'Siobhán', nn: "O'Brien", geb: '1985-03-12' },
  { name: 'spanisches Datum', text: 'María José García\nCumpleaños: 12 de marzo de 1990\nmaria@example.org', vn: 'María José', nn: 'García', geb: '1990-03-12' },
  { name: 'französisch', text: 'Jean-Luc Moreau\nAnniversaire : 3 mars 1975\njl@example.org', vn: 'Jean-Luc', nn: 'Moreau', geb: '1975-03-03' },
  { name: 'englisch DOB', text: 'Ngozi Okafor\nDOB: 12/03/1988\nngozi@example.org', vn: 'Ngozi', nn: 'Okafor', geb: '1988-03-12' },
  { name: 'polnisches Datum', text: 'Mikołaj Nowak\nUrodziny: 12 marca 1985', vn: 'Mikołaj', nn: 'Nowak', geb: '1985-03-12' },
  { name: 'B-Day', text: 'Ömer Şahin\nB-Day: 12.03.1985', vn: 'Ömer', nn: 'Şahin', geb: '1985-03-12' },
  { name: 'amerikanisches Datum', text: 'Zhang Wei\nBirthday: March 12, 1985\nwei@example.org', vn: 'Zhang', nn: 'Wei', geb: '1985-03-12' },
  { name: 'Titel und Funktion vor Geburtstag', text: 'Dr. Kai Probe\nGeschäftsführer\nGeburtstag: 3.4.1975\nkai@probe.example', vn: 'Kai', nn: 'Probe', geb: '1975-04-03' },
  { name: 'Glückwunsch ist kein Name', text: 'Happy Birthday Lotte! 🎂\nLiebe Grüße\nKai Probe\n0170 1234567', vn: 'Kai', nn: 'Probe', geb: '' },
  { name: 'Geburtstag des Kindes nicht beim Kontakt', text: 'Kai Probe\nSøren\n*Birthday 12.03.2015\nkai@probe.example', vn: 'Kai', nn: 'Probe', geb: '' },
  { name: 'Haushalt mit unbekannten Vornamen und Kinderzeile', text: 'Søren und Åsa Lindqvist\nKinder: Bjørn, Ingrid\nStorgatan 5\n11122 Stockholm\nSchweden', hh: 'Lindqvist: Søren, Åsa, K Bjørn, K Ingrid' },
  { name: 'Kinderzeile mit *Birthday je Kind', text: 'Kai Probe\nGeburtstag: 3.4.1975\nKinder: Lotte *Birthday 12.03.2015, Søren *Birthday 4.5.2017', hh: 'Probe: Kai, K Lotte [2015-03-12], K Søren [2017-05-04]' },
  { name: 'Kinderzeile mit Datum in Klammern ist keine Telefonnummer', text: 'Kai und Mira Probe\nKinder: Zoë (12.03.2015), Noé\nLindenweg 3, 50667 Köln', hh: 'Probe: Kai, Mira, K Zoë [2015-03-12], K Noé' },
];
const tabellen = [
  { name: 'Kinderspalte mit *Birthday, Spalte „Birthday“ für die Person der Zeile',
    rows: [['Vorname', 'Nachname', 'Birthday', 'Kinder'], ['Søren', 'Lindqvist', '12.03.1980', 'Bjørn *Birthday 12.03.2015, Ingrid *Birthday 4.5.2017']],
    soll: ['Lindqvist: Søren [1980-03-12], K Bjørn [2015-03-12], K Ingrid [2017-05-04]'] },
  { name: '„Birthday Datum“ allein in der Kinderspalte ist kein Kind',
    rows: [['Vorname', 'Nachname', 'Geburtstag', 'Kinder'], ['Łukasz', 'Kowalski', '1980-04-03', 'Birthday 12.03.2015']],
    soll: ['P Łukasz Kowalski'] },
  { name: 'irische Namen mit Jahrgang',
    rows: [['Name', 'Geburtstag', 'Kinder'], ["Siobhán O'Brien", '12.03.1985', 'Aoife (2015), Ciarán']],
    soll: ["O'Brien: Siobhán [1985-03-12], K Aoife [Jahrgang 2015], K Ciarán"] },
];
module.exports = { vornamen, schreibweisen, ueberschriften, texte, tabellen };
