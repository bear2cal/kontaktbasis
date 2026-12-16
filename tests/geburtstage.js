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
  { name: 'Kinderzeile mit *Birthday je Kind', text: 'Kai Probe\nGeburtstag: 3.4.1975\nKinder: Lotte *Birthday 12.03.2015, Søren *Birthday 4.5.2017', hh: 'Probe: Kai [1975-04-03], K Lotte [2015-03-12], K Søren [2017-05-04]' },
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
// Notizen und vCard-Felder einer Karte von „Kai Probe“ (16.12.2026: Geburtstage und Kinder weiter nicht durchgehend erkannt).
// soll: „Kai, K Kind [Datum]“ (Haushalt) oder „P Kai [Datum]“ (Einzelperson); Partner/in ohne K.
// vCard-Notiz: erst Backslash, dann Zeilenumbruch, Komma, Semikolon maskieren
const N = s => ['NOTE:' + s.replace(/\\/g, '\\\\').replace(/\n/g, '\\n').replace(/,/g, '\\,').replace(/;/g, '\\;')];
const karten = [
  { name: 'Kind mit Komma vor geb.', z: N('Tochter Anna, geb. 12.3.2010'), soll: 'Kai, K Anna [2010-03-12]' },
  { name: 'Kinder untereinander, Datum je in der Zeile darunter', z: N('Kinder\nAnna\n12.03.2010\nMax\n04.05.2012'), soll: 'Kai, K Anna [2010-03-12], K Max [2012-05-04]' },
  { name: 'Doppelvorname mit Monatsnamen (Jan)', z: N('Kinder: Anna-Lena (2010), Jan Philipp (2012)'), soll: 'Kai, K Anna-Lena [2010], K Jan Philipp [2012]' },
  { name: 'Juli und August sind Vornamen', z: N('Kinder: Juli 12.03.2010, August 04.05.2012'), soll: 'Kai, K Juli [2010-03-12], K August [2012-05-04]' },
  { name: 'Erwachsene nach Alter, nicht als Kind', z: N('Kai 03.04.1975, Mira 05.06.1977, Anna 12.03.2010'), soll: 'Kai [1975-04-03], Mira [1977-06-05], K Anna [2010-03-12]' },
  { name: 'Ehefrau ist kein Name und kein Kind', z: N('Ehefrau Mira *05.06.1977\nTochter Anna *12.03.2010'), soll: 'Kai, Mira [1977-06-05], K Anna [2010-03-12]' },
  { name: 'Frau: als Partnerin', z: N('Frau: Mira\nKinder: Anna, Max'), soll: 'Kai, Mira, K Anna, K Max' },
  { name: 'Jg. ist kein Kind', z: N('Kinder: Anna, Jg. 2010'), soll: 'Kai, K Anna [2010]' },
  { name: '(Tochter) hinter dem Namen', z: N('Anna (Tochter) 12.03.2010\nMax (Sohn), *04.05.2012'), soll: 'Kai, K Anna [2010-03-12], K Max [2012-05-04]' },
  { name: 'eigener Vorname mit Geburtstag', z: N('Kai\n*Birthday 03.04.1975'), soll: 'P Kai [1975-04-03]' },
  { name: 'geb. am', z: N('Kinder: Anna geb. am 12.03.2010'), soll: 'Kai, K Anna [2010-03-12]' },
  { name: 'vCard 4 ohne Jahr', z: ['BDAY:--0403'], soll: 'P Kai [1900-04-03]' },
  { name: 'vCard Geburtstag als TT.MM.JJJJ', z: ['BDAY:03.04.1975'], soll: 'P Kai [1975-04-03]' },
  { name: 'Apple: verwandter Name „Kind“', z: ['item1.X-ABRELATEDNAMES:Anna', 'item1.X-ABLabel:_$!<Child>!$_'], soll: 'Kai, K Anna' },
  { name: 'Apple: Tochter, Sohn und Ehepartner', z: ['item1.X-ABRELATEDNAMES:Mira', 'item1.X-ABLabel:_$!<Spouse>!$_', 'item2.X-ABRELATEDNAMES:Anna Probe', 'item2.X-ABLabel:_$!<Daughter>!$_', 'item3.X-ABRELATEDNAMES:Max', 'item3.X-ABLabel:_$!<Son>!$_'], soll: 'Kai, Mira, K Anna, K Max' },
  { name: 'vCard 4 RELATED child', z: ['RELATED;TYPE=child;VALUE=text:Anna'], soll: 'Kai, K Anna' },
  { name: 'Apple: Datum „Geburtstag Anna“ beim Kind', z: ['item1.X-ABRELATEDNAMES:Anna', 'item1.X-ABLabel:_$!<Daughter>!$_', 'item2.X-ABDATE:2010-03-12', 'item2.X-ABLabel:Geburtstag Anna'], soll: 'Kai, K Anna [2010-03-12]' },
];
texte.push(
  { name: 'Tochter mit geb. nicht beim Kontakt', text: 'Kai Probe\nGeburtstag 3.4.1975\nTochter Anna, geb. 12.3.2010\nkai@probe.example', hh: 'Probe: Kai [1975-04-03], K Anna [2010-03-12]' },
  { name: 'Kinderabschnitt mit einem Kind je Zeile', text: 'Kai und Mira Probe\nKinder:\nAnna 12.03.2010\nMax 04.05.2012\nLindenweg 3, 50667 Köln', hh: 'Probe: Kai, Mira, K Anna [2010-03-12], K Max [2012-05-04]' },
  { name: 'Datum mit Stern unter dem Namen', text: 'Kai Probe\n*03.04.1975\nkai@probe.example', vn: 'Kai', nn: 'Probe', geb: '1975-04-03' },
  { name: 'Geburtstag in Klammern hinter dem Namen', text: 'Kai Probe (geb. 3.4.1975)\nkai@probe.example', vn: 'Kai', nn: 'Probe', geb: '1975-04-03' },
  { name: 'Stern-Datum hinter dem Namen', text: 'Kai Probe *3.4.1975\nkai@probe.example', vn: 'Kai', nn: 'Probe', geb: '1975-04-03' },
  { name: 'Familie mit Geburtstagen je Person', text: 'Familie Probe\nKai *3.4.1975, Mira *5.6.1977\nAnna *12.3.2010, Max *4.5.2012\nLindenweg 3, 50667 Köln', hh: 'Probe: Kai [1975-04-03], Mira [1977-06-05], K Anna [2010-03-12], K Max [2012-05-04]' },
  { name: 'mit Kindern und Daten in der Namenszeile', text: 'Kai und Mira Probe mit Anna (12.03.2010) und Max (04.05.2012)\nLindenweg 3, 50667 Köln', hh: 'Probe: Kai, Mira, K Anna [2010-03-12], K Max [2012-05-04]' },
  { name: 'Geb.-Datum', text: 'Kai Probe\nGeb.-Datum: 03.04.1975', vn: 'Kai', nn: 'Probe', geb: '1975-04-03' },
  { name: 'geb. am', text: 'Kai Probe\ngeb. am 03.04.1975', vn: 'Kai', nn: 'Probe', geb: '1975-04-03' },
);
tabellen.push(
  { name: 'Kind 1, Geburtstag Kind 1, Kind 2 …', rows: [['Vorname', 'Nachname', 'Geburtstag', 'Kind 1', 'Geburtstag Kind 1', 'Kind 2', 'Geburtstag Kind 2'], ['Kai', 'Probe', '03.04.1975', 'Anna', '12.03.2010', 'Max', '04.05.2012']], soll: ['Probe: Kai [1975-04-03], K Anna [2010-03-12], K Max [2012-05-04]'] },
  { name: 'Spalte „Geburtstage Kinder“ neben „Kinder“', rows: [['Vorname', 'Nachname', 'Kinder', 'Geburtstage Kinder'], ['Kai', 'Probe', 'Anna, Max', '12.03.2010, 04.05.2012']], soll: ['Probe: Kai, K Anna [2010-03-12], K Max [2012-05-04]'] },
  { name: 'Partner mit eigenem Geburtstag', rows: [['Vorname', 'Nachname', 'Partner', 'Geburtstag Partner', 'Kinder'], ['Kai', 'Probe', 'Mira', '05.06.1977', 'Anna']], soll: ['Probe: Kai, Mira [1977-06-05], K Anna'] },
  { name: 'Geburtstag ohne Jahr', rows: [['Vorname', 'Nachname', 'Geburtstag'], ['Kai', 'Probe', '03.04.']], soll: ['P Kai Probe'], geb: '1900-04-03' },
  { name: 'Tag, Monat, Jahr in eigenen Spalten', rows: [['Vorname', 'Nachname', 'Tag', 'Monat', 'Jahr'], ['Kai', 'Probe', '3', 'April', '1975']], soll: ['P Kai Probe'], geb: '1975-04-03' },
);
module.exports = { vornamen, schreibweisen, ueberschriften, texte, tabellen, karten };
