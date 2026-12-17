/* Prüfsammlung: Notizen redundanzfrei (Bestand › Notizen und Einlesen). Alle Namen, Daten und Anschriften sind erfunden.
 * Bezug sind die Demodaten: Miriam Brandt (P-001) im Haushalt Brandt (F-001) mit Jonas (P-002, Partner) und Leo (P-003, Kind),
 * Hochzeit 28.12.2011, Haushalt: Lindenallee 7, 01099 Dresden, Telefon +49 351 000101, familie.brandt@example.org;
 * Miriam: miriam.brandt@example.org, Mobil +49 151 0000101, archiviert miriam.b@altmail.example.
 * {LEO}, {MIRIAM} und {HOCHZEIT} (F-001, {HOCHZEITJJ} mit zweistelligem Jahr) stehen für die Geburtstage aus den Demodaten (TT.MM.JJJJ), weil diese vom heutigen Datum abhängen.
 * Je Fall:
 *   B(name, id, notiz, soll): Vorschlag im Bestand (noteSuggest(id).neu)
 *   V(name, vcard, soll):     Notiz im Vorgang nach dem Einlesen einer vCard
 * Regeln (seit 17.12.2026): nur Wiederholungen innerhalb der Notiz entfallen, Varianten zusammengeführt (die genaueste bleibt).
 * Was auch in Feldern, bei Personen im Haushalt, in der Notiz des Haushalts oder im Archiv steht, bleibt in der Notiz.
 * Absätze bleiben Absätze: zwischen Einträgen, die im Original durch Leerzeilen getrennt sind, steht genau eine Leerzeile;
 * Abschnitte („Kinder:“, „Alt:“) sind eigene Blöcke ohne Leerzeilen; die Reihenfolge der Notiz bleibt.
 */
const B = (name, id, notiz, soll) => ({ name, id, notiz, soll });
const V = (name, vcf, soll) => ({ name, vcf, soll });
const vc = (n, note, extra = '') => 'BEGIN:VCARD\nVERSION:3.0\nPRODID:-//Apple Inc.//iPhone OS 27.2.1//EN\nN:' + n + ';;;\nFN:' + n.split(';').reverse().join(' ') + '\n' + extra + 'NOTE:' + note.replace(/\n/g, '\\n') + '\nEND:VCARD';
module.exports = [
  // 1. Apple synchronisiert Abschnitte mehrfach, mit vielen Leerzeilen, eine Fassung hat ein Kind mehr
  B('Apple: Abschnitte dreifach, ein Kind mehr', 'P-004', 'Hochzeit Juni 2007\n\nKinder:\n\nJohanna 8-12-2010\n\nEmanuel 22-8-2014\n\n\n\nKinder:\nJohanna 8-12-2010\nEmanuel 22-8-2014\nTheresa 27.04.2018\n\n\nKinder:\n\nJohanna 8-12-2010\n\nEmanuel 22-8-2014\n\n\n\n', 'Hochzeit Juni 2007\n\nKinder:\nJohanna 08.12.2010\nEmanuel 22.08.2014\nTheresa 27.04.2018'),
  B('Apple: ganze Notiz doppelt', 'P-004', 'Kennen uns aus dem Studium in Leipzig.\nIst Vegetarierin.\n\n\n\nKennen uns aus dem Studium in Leipzig.\nIst Vegetarierin.\n\n\n\n', 'Kennen uns aus dem Studium in Leipzig.\nIst Vegetarierin.'),
  B('Apple: Leerzeilen zwischen jeder Zeile', 'P-004', 'Spielt Cello\n\n\nSingt im Kirchenchor\n\n\n\nFährt im Sommer nach Kroatien', 'Spielt Cello\n\nSingt im Kirchenchor\n\nFährt im Sommer nach Kroatien'),
  B('Apple: Leerzeichen, Tab und geschütztes Leerzeichen', 'P-004', 'Kinder: \n\tJohanna 8-12-2010 \n \nKinder:\nJohanna 08.12.2010\n\n \n \nHund: Bello', 'Kinder:\nJohanna 08.12.2010\n\nHund: Bello'),
  // 2. Kinder in verschiedenen Schreibweisen und Genauigkeiten: die genaueste Angabe bleibt
  B('Kinder: Jahr in Klammern und volles Datum', 'P-004', 'Kinder: Johanna (2010), Emanuel (2014)\n\nKinder:\nJohanna 8.12.2010\nEmanuel 22.8.2014\nTheresa 27.4.2018', 'Kinder:\nJohanna 08.12.2010\nEmanuel 22.08.2014\nTheresa 27.04.2018'),
  B('Kinder: nur Namen, später mit Datum', 'P-004', 'Kinder: Anna, Ben\n\nAnna 12.3.2015\nBen 4.5.2016', 'Kinder:\nAnna 12.03.2015\nBen 04.05.2016'),
  B('Kinder: Datum mit Monatsnamen, Stern, Klammern', 'P-004', 'Johanna *8.12.2010\nJohanna 08.12.2010\nJohanna, 8. Dezember 2010\nJohanna (8.12.2010)', 'Johanna 08.12.2010'),
  B('Kinder: Monat und Jahr, dann volles Datum', 'P-004', 'Kinder:\nIda Mai 2019\nIda 14.05.2019', 'Kinder:\nIda 14.05.2019'),
  B('Kinder: ca. Jahr und genaues Datum', 'P-004', 'Tochter \nMarietta geb. ca 2023\n\nKinder:\nMarietta 3.2.2023\nIsabella 9.9.2025', 'Kinder:\nMarietta 03.02.2023\nIsabella 09.09.2025'),
  B('Kinder: Alter statt Datum bleibt neben anderem Kind', 'P-004', 'Kinder:\nMax (5)\nLena 12.03.2015\nKinder:\nLena 12.03.2015', 'Kinder:\nMax (5)\nLena 12.03.2015'),
  B('Kinder: gleicher Name, anderes Jahr bleibt', 'P-004', 'Kinder:\nAnna 2015\nAnna 2017', 'Kinder:\nAnna 2015\nAnna 2017'),
  B('Kinder: verschiedene Überschriften', 'P-004', 'Kids:\nAnna 2015\nBen 2016\n\nKinder:\nAnna 2015\nBen 2016', 'Kids:\nAnna 2015\nBen 2016'),
  B('Kinder: Überschrift klein und groß', 'P-004', 'kinder:\nAnna 2015\n\nKINDER\nAnna 2015\nBen 2016', 'kinder:\nAnna 2015\nBen 2016'),
  B('Kinder: „Tochter“ über zwei Kindern', 'P-004', 'Tochter \nMarietta geb. ca 2023\nIsabella 9.9.2025\n\nTochter\nMarietta geb. ca 2023', 'Kinder:\nMarietta geb. ca 2023\nIsabella 09.09.2025'),
  B('Kinder: *Birthday in eigener Zeile, mehrfach', 'P-004', 'Lotte\n*Birthday 12.03.2015\n\nLotte\n*Birthday 12.03.2015\n\nAnton\n*Birthday 4.5.2017', 'Lotte, geb. 12.03.2015\n\nAnton, geb. 04.05.2017'),
  B('Kinder: Zeile mit zwei Kindern und Liste', 'P-004', 'Kinder: Anna 2015 und Ben 2016\n\nKinder:\nAnna 2015\nBen 2016', 'Kinder:\nAnna 2015\nBen 2016'),
  // 3. Personen, die schon im Haushalt gespeichert sind, bleiben stehen; nur Wiederholungen in der Notiz entfallen
  B('Haushalt: Mann, Sohn, Partner', 'P-001', 'Mann: Jonas\nSohn: Leo\nPartner Jonas Brandt', 'Sohn: Leo\n\nPartner Jonas Brandt'),
  B('Haushalt: Kind mit Datum aus den Demodaten', 'P-001', 'Kinder: Leo {LEO}', 'Kinder:\nLeo {LEO}'),
  B('Haushalt: Kind nur mit Jahr', 'P-001', 'Kinder:\nLeo ({LEOJ})\n\nHobby: Klettern', 'Kinder:\nLeo ({LEOJ})\n\nHobby: Klettern'),
  B('Haushalt: eigener Geburtstag in der Notiz', 'P-001', 'Miriam {MIRIAM}\nArbeitet als Lehrerin', 'Miriam {MIRIAM}\nArbeitet als Lehrerin'),
  B('Haushalt: Notiz des Haushalts mit Kindern und Hochzeit', 'F-001', 'Hochzeit {HOCHZEIT}\n\nKinder:\nLeo {LEO}\nEmil 22-8-2018\n\nKinder:\nLeo {LEO}\nEmil 22-8-2018\nMila 27.04.2020', 'Hochzeit {HOCHZEIT}\n\nKinder:\nLeo {LEO}\nEmil 22.08.2018\nMila 27.04.2020'),
  B('Haushalt: Hochzeit in zwei Schreibweisen', 'P-001', 'Hochzeit {HOCHZEIT}\nHochzeitstag {HOCHZEITJJ}', 'Hochzeit {HOCHZEIT}'),
  B('Haushalt: Zeile steht schon in der Notiz des Haushalts', 'P-001', '{HH:Ferienhaus in Prerow}Ferienhaus in Prerow\nSingt im Chor', 'Ferienhaus in Prerow\nSingt im Chor'),
  // 4. Angaben, die auch in Feldern stehen, bleiben stehen
  B('Felder: Adresse, Telefon, E-Mail', 'P-001', 'Lindenallee 7\n01099 Dresden\n\nTel 0351/000101\nfamilie.brandt@example.org\nMobil +49 151 0000101', 'Lindenallee 7\n01099 Dresden\n\nTel 0351/000101\nfamilie.brandt@example.org\nMobil +49 151 0000101'),
  B('Felder: Name und Firma wiederholt', 'P-001', 'Miriam Brandt\nDresden\nMag Jazz', 'Miriam Brandt\nDresden\nMag Jazz'),
  B('Archiv: alte E-Mail und neue Telefonnummer, doppelt', 'P-001', 'Alt:\nmiriam.b@altmail.example\nTel. 0351 123456\n\nAlt:\nmiriam.b@altmail.example\n0351/123456', 'Alt:\nmiriam.b@altmail.example\nTel. 0351 123456'),
  B('Archiv: Adresse in zwei Schreibweisen', 'P-004', 'Alt:\nBahnhofstr. 3, 01067 Dresden\n\nAlt: Bahnhofstraße 3\n01067 Dresden', 'Alt:\nBahnhofstr. 3, 01067 Dresden'),
  B('Archiv: zwei verschiedene frühere Adressen', 'P-004', 'Alt:\nBahnhofstr. 3\n01067 Dresden\nGartenweg 9\n04109 Leipzig', 'Alt:\nBahnhofstr. 3\n01067 Dresden\nGartenweg 9\n04109 Leipzig'),
  // 5. Freier Text: Wiederholungen in vielen Formen
  B('Text: Satz zweimal in einer Zeile und klein', 'P-004', 'Kennen uns vom Chor. Kennen uns vom Chor.\nkennen uns  vom chor', 'Kennen uns vom Chor.'),
  B('Text: längere Fassung bleibt', 'P-004', 'Lernten uns 2005 auf Mallorca kennen. Er spielt Golf.\n\nLernten uns 2005 auf Mallorca kennen. Er spielt Golf. Sie malt.', 'Lernten uns 2005 auf Mallorca kennen. Er spielt Golf. Sie malt.'),
  B('Text: mit und ohne Punkt', 'P-004', 'Hat ein Ferienhaus an der Ostsee\n\nhat ein ferienhaus an der ostsee.\n\nFerienhaus Ostsee', 'Hat ein Ferienhaus an der Ostsee'),
  B('Text: Abschnitt und Zeile mit gleicher Angabe', 'P-004', 'Hobbys: Tennis, Lesen\n\nHOBBYS:\nTennis, Lesen\nLesen', 'Hobbys: Tennis, Lesen'),
  B('Text: verschiedene Angaben bleiben', 'P-004', 'Mag keine Anrufe vor 9 Uhr.\nMag keine Anrufe vor 10 Uhr.', 'Mag keine Anrufe vor 9 Uhr.\nMag keine Anrufe vor 10 Uhr.'),
  B('Text: Leerzeilen nur zwischen Blöcken', 'P-004', 'Erste Zeile\n\n\n\nZweite Zeile\n\n\n\nKinder:\n\nAnna 2015\n\n\n\nfährt gern Rad', 'Erste Zeile\n\nZweite Zeile\n\nKinder:\nAnna 2015\n\nfährt gern Rad'),
  B('Text: Reisen mit Jahr bleiben', 'P-004', 'Urlaub in Rom 2019\nUrlaub in Rom 2021', 'Urlaub in Rom 2019\nUrlaub in Rom 2021'),
  B('Haushalt: Name im Haushalt, aber anderes Jahr bleibt', 'P-001', 'Kinder:\nLeo 1999', 'Kinder:\nLeo 1999'),
  B('Text: Absätze bleiben, Reihenfolge bleibt', 'P-004', 'Hobbys: Tennis\nBeruf: Lehrer\n\n\n\nKennen uns vom Chor.\n\nKinder:\nAnna 2015\n\nTelefoniert lieber abends.', 'Hobbys: Tennis\nBeruf: Lehrer\n\nKennen uns vom Chor.\n\nKinder:\nAnna 2015\n\nTelefoniert lieber abends.'),
  B('Text: Partner beendet den Abschnitt Kinder', 'P-004', 'Kinder:\nAnna 2015\nPartner Jonas Brandt', 'Kinder:\nAnna 2015\n\nPartner Jonas Brandt'),
  B('Text: saubere Notiz bleibt gleich', 'P-004', 'Mag keine Anrufe vor 9 Uhr.', 'Mag keine Anrufe vor 9 Uhr.'),
  B('Text: Satz mit Kindernamen bleibt', 'P-001', 'Leo spielt Fußball im Verein.', 'Leo spielt Fußball im Verein.'),
  // 6. Einlesen: auch was der Vorgang als Feld, Person oder Archiv übernimmt, bleibt in der Notiz, nur ohne Wiederholungen
  V('vCard: Apple-Haushalt dreifach synchronisiert', vc('Probe;Anna und Paul', 'Hochzeit Juni 2007\n\nKinder:\n\nJohanna 8-12-2010\n\nEmanuel 22-8-2014\n\n\n\nAlt:\n\nBeispielweg 18\n\n12345 Musterstadt\n\n\n\n\nKinder:\nJohanna 8-12-2010\nEmanuel 22-8-2014\nTheresa 27.04.2018\n\nAlt:\nBeispielweg 18\n12345 Musterstadt\n\n\nKinder:\n\nJohanna 8-12-2010\n\nEmanuel 22-8-2014\n\n\n\n', 'TEL;type=HOME:+49 89 1112223\n'), 'Hochzeit Juni 2007\n\nKinder:\nJohanna 08.12.2010\nEmanuel 22.08.2014\nTheresa 27.04.2018\n\nAlt:\nBeispielweg 18\n12345 Musterstadt'),
  V('vCard: Tochter mit ungefährem Jahr', vc('Stamm;Maria und Viktor', 'Tochter \nMarietta geb. ca 2023\nIsabella 9.9.2025', 'item1.ADR;type=HOME:;;Feldweg 6;Kleinstadt;;84000;Germany\n'), 'Kinder:\nMarietta geb. ca 2023\nIsabella 09.09.2025'),
  V('vCard: Person, Notiz wiederholt Felder', vc('Huber;Karin', 'Geburtstag 4.5.1970\nkarin@example.org\nHandy 0171-5556667\n\n\nKennen uns vom Yoga\n\n\n\nKennen uns vom Yoga', 'EMAIL;type=HOME:karin@example.org\nTEL;type=CELL:0171 5556667\nBDAY:1970-05-04\n'), 'Geburtstag 04.05.1970\nkarin@example.org\nHandy 0171-5556667\n\nKennen uns vom Yoga'),
  V('vCard: Person mit Kindern in zwei Genauigkeiten (Kinder werden angelegt)', vc('Ober;Petra', 'Kinder: Lisa (2012), Tom (2014)\n\nKinder:\nLisa 3.3.2012\nTom 7.7.2014\n\nTrifft sich gern zum Wandern'), 'Kinder:\nLisa 03.03.2012\nTom 07.07.2014\n\nTrifft sich gern zum Wandern'),
];
