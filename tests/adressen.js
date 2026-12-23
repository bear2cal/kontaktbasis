/* Prüfsammlung: Adressen im In- und Ausland erkennen, einheitlich schreiben und für Briefe aufbereiten.
 * Alle Straßen, Hausnummern und Namen sind erfunden; Postleitzahlen und Orte nur so, wie sie im jeweiligen Land aussehen.
 * Je Fall eine Eingabe und soll:
 *   adr:  Adresse zerlegen → „Straße | PLZ | Ort | Region | Land“ (Land mit ? = nur vermutet), „nicht lesbar“
 *   norm: Adressencheck → einheitliche Schreibweise (gleich bleiben = keine Änderung)
 *   post: Anschrift für Briefe → Zeilen mit „ / “ getrennt
 *   vcf:  ADR-Feld aus Apple Kontakte (vCard) → gespeicherte Adresse
 *   text: eingefügter Text (Signatur, Briefkopf) → gespeicherte Adresse
 *   zelle: Tabellenzelle mit ganzer Anschrift → gespeicherte Adresse
 */
const A = (name, adr, soll) => ({ name, adr, soll });
const N = (name, norm, soll) => ({ name, norm, soll });
const B = (name, post, soll) => ({ name, post, soll });
const V = (name, vcf, soll) => ({ name, vcf, soll });
const X = (name, text, soll) => ({ name, text, soll });
const Z = (name, zelle, soll) => ({ name, zelle, soll });
module.exports = [
  // 1. Inland und Europa mit PLZ vor dem Ort
  A('de: bekannte PLZ', 'Beispielgasse 3, 80333 München', 'Beispielgasse 3 | 80333 | München |  | Deutschland'),
  A('de: unbekannte PLZ, vermutet', 'Musterweg 5, 12345 Beispielstadt', 'Musterweg 5 | 12345 | Beispielstadt |  | ?Deutschland'),
  A('de: zweizeilig', 'Musterweg 5\n12345 Beispielstadt', 'Musterweg 5 | 12345 | Beispielstadt |  | ?Deutschland'),
  A('fr: Hausnummer mit Komma, Land', '20, rue des Exemples, 92220 Bagneux, France', '20, rue des Exemples | 92220 | Bagneux |  | Frankreich'),
  A('fr: Kürzel F-', '20, rue des Exemples, F-92220 Bagneux', '20, rue des Exemples | 92220 | Bagneux |  | Frankreich'),
  A('fr: Kürzel F ohne Bindestrich', '20, rue des Exemples, F 92220 Bagneux', '20, rue des Exemples | 92220 | Bagneux |  | Frankreich'),
  A('fr: ohne Komma', '12 rue de l’Exemple 75002 Paris', '12 rue de l’Exemple | 75002 | Paris |  | Frankreich'),
  A('fr: Département hinter dem Ort', 'Le Bourg, 24250 Domme, Dordogne, France', 'Le Bourg | 24250 | Domme |  | Frankreich'),
  A('fr: Cedex', '8 avenue de l’Exemple, 69003 Lyon Cedex 03', '8 avenue de l’Exemple | 69003 | Lyon Cedex 03 |  | ?Deutschland'),
  A('gr: PLZ ohne Leerzeichen', 'Odos Paradeigmatos 58, 15561 Athen', 'Odos Paradeigmatos 58 | 15561 | Athen |  | Griechenland'),
  A('gr: PLZ mit Leerzeichen', 'Odos Paradeigmatos 58, 155 61 Athen', 'Odos Paradeigmatos 58 | 155 61 | Athen |  | Griechenland'),
  A('se: PLZ mit Leerzeichen', 'Exempelgatan 1, 114 55 Stockholm', 'Exempelgatan 1 | 114 55 | Stockholm |  | Schweden'),
  A('it: Provinz hinter dem Ort, Land', 'Via Esempio 1, 40016 San Giorgio di Piano BO, Italia', 'Via Esempio 1 | 40016 | San Giorgio di Piano BO |  | Italien'),
  A('es: Ort bekannt', 'Calle Ejemplo 5, 28013 Madrid', 'Calle Ejemplo 5 | 28013 | Madrid |  | Spanien'),
  A('nl: PLZ mit Buchstaben', 'Voorbeeldstraat 1, 1015 CJ Amsterdam', 'Voorbeeldstraat 1 | 1015 | CJ Amsterdam |  | Niederlande'),
  A('at: Kürzel A-', 'Beispielgasse 2, A-1010 Wien', 'Beispielgasse 2 | 1010 | Wien |  | Österreich'),
  A('pl: PLZ mit Bindestrich', 'ul. Przykładowa 7, 00-950 Warszawa', 'ul. Przykładowa 7 | 00-950 | Warszawa |  | Polen'),
  A('pt: PLZ mit Bindestrich', 'Rua do Exemplo 9, 1000-001 Lisboa', 'Rua do Exemplo 9 | 1000-001 | Lisboa |  | Portugal'),
  A('br: PLZ 5-3', 'Rua Exemplo 100, 01310-100 São Paulo', 'Rua Exemplo 100 | 01310-100 | São Paulo |  | Brasilien'),
  A('ch: Land am Ende, Landessprache', 'Beispielweg 4, 8001 Zürich, Suisse', 'Beispielweg 4 | 8001 | Zürich |  | Schweiz'),
  // 2. Ort vor der Postleitzahl: Vereinigtes Königreich, Irland, USA, Kanada, Australien
  A('gb: Ort und Postcode', '12 Example Road, Oxford OX1 2AB', '12 Example Road | OX1 2AB | Oxford |  | Vereinigtes Königreich'),
  A('gb: Postcode eigene Zeile, Land', '12 Example Road\nOxford\nOX1 2AB\nUnited Kingdom', '12 Example Road | OX1 2AB | Oxford |  | Vereinigtes Königreich'),
  A('gb: Wohnung und Haus', 'Flat 2, 10 Sample Street, London SW1A 2AA', 'Flat 2, 10 Sample Street | SW1A 2AA | London |  | Vereinigtes Königreich'),
  A('gb: Stadtteil vor dem Ort', '7 Example Close, Headington, Oxford OX3 9ZZ, UK', '7 Example Close, Headington | OX3 9ZZ | Oxford |  | Vereinigtes Königreich'),
  A('gb: Postcode klein geschrieben', '12 Example Road, Oxford ox1 2ab', '12 Example Road | OX1 2AB | Oxford |  | Vereinigtes Königreich'),
  A('gb: früherer vCard-Import (PLZ vor dem Ort)', '12 Example Road, OX1 2AB Oxford, Vereinigtes Königreich', '12 Example Road | OX1 2AB | Oxford |  | Vereinigtes Königreich'),
  A('gb: ohne Komma', '10 Sample Street London SW1A 2AA', '10 Sample Street London | SW1A 2AA |  |  | Vereinigtes Königreich'),
  A('ie: Eircode', '5 Sample Lane, Dublin D02 X285', '5 Sample Lane | D02 X285 | Dublin |  | Irland'),
  A('ie: Eircode, Land', '5 Sample Lane, Dublin, D02 X285, Ireland', '5 Sample Lane | D02 X285 | Dublin |  | Irland'),
  A('us: Stadt, Staat ZIP', '2814 N Example Street, El Paso, TX 79902', '2814 N Example Street | 79902 | El Paso | TX | USA'),
  A('us: ZIP+4 und Land', '1 Sample Ave, Springfield, IL 62701-1234, USA', '1 Sample Ave | 62701-1234 | Springfield | IL | USA'),
  A('us: ohne Komma vor dem Staat', '400 Example Blvd, Austin TX 78701', '400 Example Blvd | 78701 | Austin | TX | USA'),
  A('us: Ort ZIP ohne Staat, Land am Ende', '1085 Sample Ridge Rd, Moscow 83843, USA', '1085 Sample Ridge Rd | 83843 | Moscow |  | USA'),
  A('au: Ort PLZ ohne Bundesstaat, Land am Ende', '7 Sample Street, Sydney 2000, Australia', '7 Sample Street | 2000 | Sydney |  | Australien'),
  A('us: früherer vCard-Import ohne Staat', '2814 N Example Street, 79902 El Paso, USA', '2814 N Example Street | 79902 | El Paso |  | USA'),
  A('ca: Provinz und Postal Code', '100 Example St, Toronto ON M5V 2T6', '100 Example St | M5V 2T6 | Toronto | ON | Kanada'),
  A('ca: mit Komma', '100 Example St, Toronto, ON M5V 2T6, Canada', '100 Example St | M5V 2T6 | Toronto | ON | Kanada'),
  A('au: Bundesstaat', '1 Sample Street, Sydney NSW 2000', '1 Sample Street | 2000 | Sydney | NSW | Australien'),
  // 3. Nicht lesbar
  A('nur Text', 'bei Familie Beispiel', 'nicht lesbar'),
  // 4. Adressencheck: einheitliche Schreibweise im Format des Landes
  N('gb: Reihenfolge wie in GB', '12 Example Road, OX1 2AB Oxford, Vereinigtes Königreich', '12 Example Road, Oxford OX1 2AB, Vereinigtes Königreich'),
  N('gb: Land ergänzt, Postcode groß', '12 Example Road, Oxford ox1 2ab', '12 Example Road, Oxford OX1 2AB, Vereinigtes Königreich'),
  N('gb: Land englisch → deutsch', 'Flat 2, 10 Sample Street, London SW1A 2AA, United Kingdom', 'Flat 2, 10 Sample Street, London SW1A 2AA, Vereinigtes Königreich'),
  N('us: Staat bleibt', '2814 N Example Street, El Paso, TX 79902', '2814 N Example Street, El Paso, TX 79902, USA'),
  N('us: Ort ZIP ohne Staat bleibt', '9038 Sample Lane, Irving 75063, USA', '9038 Sample Lane, Irving 75063, USA'),
  N('us: ohne Staat', '2814 N Example Street, 79902 El Paso, USA', '2814 N Example Street, El Paso 79902, USA'),
  N('ca: Provinz', '100 Example St, Toronto ON M5V 2T6', '100 Example St, Toronto, ON M5V 2T6, Kanada'),
  N('ie: Eircode', '5 Sample Lane, Dublin d02x285', '5 Sample Lane, Dublin D02 X285, Irland'),
  N('gr: Land ergänzt', 'Odos Paradeigmatos 58, 15561 Athen', 'Odos Paradeigmatos 58, 15561 Athen, Griechenland'),
  N('fr: Département bleibt', 'Le Bourg, 24250 Domme, Dordogne, France', 'Le Bourg, 24250 Domme, Dordogne, Frankreich'),
  N('fr: schon einheitlich', '20, rue des Exemples, 92220 Bagneux, Frankreich', '20, rue des Exemples, 92220 Bagneux, Frankreich'),
  N('de: bleibt', 'Beispielgasse 3, 80333 München', 'Beispielgasse 3, 80333 München'),
  // 5. Anschrift für Briefe (Deutsche Post: Ort und Land groß, Land deutsch in der letzten Zeile)
  B('gb', '12 Example Road, Oxford OX1 2AB', '12 Example Road / OXFORD / OX1 2AB / VEREINIGTES KÖNIGREICH'),
  B('gb: früheres Format', '12 Example Road, OX1 2AB Oxford, Vereinigtes Königreich', '12 Example Road / OXFORD / OX1 2AB / VEREINIGTES KÖNIGREICH'),
  B('us', '2814 N Example Street, El Paso, TX 79902', '2814 N Example Street / EL PASO TX 79902 / USA'),
  B('ca', '100 Example St, Toronto ON M5V 2T6', '100 Example St / TORONTO ON M5V 2T6 / KANADA'),
  B('au', '1 Sample Street, Sydney NSW 2000', '1 Sample Street / SYDNEY NSW 2000 / AUSTRALIEN'),
  B('gr', 'Odos Paradeigmatos 58, 155 61 Athen', 'Odos Paradeigmatos 58 / 155 61 ATHINA / GRIECHENLAND'),
  B('fr: Département', 'Le Bourg, 24250 Domme, Dordogne, France', 'Le Bourg / Dordogne / 24250 DOMME / FRANKREICH'),
  // 6. Apple Kontakte (vCard ADR: Postfach;Zusatz;Straße;Ort;Region;PLZ;Land)
  V('gb mit Land', ';;12 Example Road;Oxford;;OX1 2AB;United Kingdom', '12 Example Road, Oxford OX1 2AB, Vereinigtes Königreich'),
  V('gb ohne Land', ';;12 Example Road;Oxford;;OX1 2AB;', '12 Example Road, Oxford OX1 2AB, Vereinigtes Königreich'),
  V('gb zweizeilige Straße', ';;Flat 2\\n10 Sample Street;London;;SW1A 2AA;UK', 'Flat 2, 10 Sample Street, London SW1A 2AA, Vereinigtes Königreich'),
  V('us mit Staat', ';;2814 N Example Street;El Paso;TX;79902;USA', '2814 N Example Street, El Paso, TX 79902, USA'),
  V('ca', ';;100 Example St;Toronto;ON;M5V 2T6;Canada', '100 Example St, Toronto, ON M5V 2T6, Kanada'),
  V('fr', ';;Le Bourg;Domme;;24250;France', 'Le Bourg, 24250 Domme, Frankreich'),
  V('fr ohne Straße', ';;;Domme;;24250;France', '24250 Domme, Frankreich'),
  V('it mit Provinz', ';;Via Esempio 1;San Giorgio di Piano;BO;40016;Italy', 'Via Esempio 1, 40016 San Giorgio di Piano BO, Italien'),
  V('gr', ';;Odos Paradeigmatos 58;Athen;;155 61;Greece', 'Odos Paradeigmatos 58, 155 61 Athen, Griechenland'),
  V('de', ';;Musterweg 5;Beispielstadt;;12345;Deutschland', 'Musterweg 5, 12345 Beispielstadt'),
  // 7. Eingefügter Text
  X('gb: Signatur', 'Jane Example\n12 Example Road\nOxford OX1 2AB\nUnited Kingdom\njane@example.org', '12 Example Road, Oxford OX1 2AB, Vereinigtes Königreich'),
  X('gb: eine Zeile', 'Jane Example\n12 Example Road, Oxford OX1 2AB\njane@example.org', '12 Example Road, Oxford OX1 2AB, Vereinigtes Königreich'),
  X('us: Signatur', 'John Sample\n2814 N Example Street\nEl Paso, TX 79902\nUSA', '2814 N Example Street, El Paso, TX 79902, USA'),
  X('ca: ohne Land', 'Anne Sample\n100 Example St\nToronto ON M5V 2T6', '100 Example St, Toronto, ON M5V 2T6, Kanada'),
  X('fr: Hausnummer vorn', 'Marie Exemple\n12 rue de l’Exemple\n92220 Bagneux\nFrance', '12 rue de l’Exemple, 92220 Bagneux, Frankreich'),
  X('gr: PLZ mit Leerzeichen', 'Eleni Paradeigma\nOdos Paradeigmatos 58\n155 61 Athen', 'Odos Paradeigmatos 58, 155 61 Athen'),
  X('de: bleibt wie bisher', 'Max Muster\nMusterweg 5\n12345 Beispielstadt', 'Musterweg 5, 12345 Beispielstadt'),
  X('de: Ort endet wie eine englische Straßenabkürzung (Köln, „ln“)', 'Max Muster\nMusterweg 5\n50667 Köln', 'Musterweg 5, 50667 Köln'),
  // 8. Tabellenzelle mit ganzer Anschrift
  Z('gb', '12 Example Road\nOxford OX1 2AB', '12 Example Road, Oxford OX1 2AB, Vereinigtes Königreich'),
  Z('us', '2814 N Example Street, El Paso, TX 79902', '2814 N Example Street, El Paso, TX 79902, USA'),
  Z('de', 'Musterweg 5, 12345 Beispielstadt', 'Musterweg 5, 12345 Beispielstadt'),
  // 9. Mauritius: Ort vor der PLZ („Moka 80813“), Rodrigues mit R vor der PLZ, oft auch ohne PLZ
  A('mu: Ort vor PLZ', '12 Example Road, Moka 80813, Mauritius', '12 Example Road | 80813 | Moka |  | Mauritius'),
  A('mu: französischer Landesname', '12 Example Road, Grand Baie 30510, Maurice', '12 Example Road | 30510 | Grand Baie |  | Mauritius'),
  A('mu: bekannter Ort ohne Land', '12 Example Road, Grand Baie 30510', '12 Example Road | 30510 | Grand Baie |  | Mauritius'),
  A('mu: Rodrigues', 'Rue Exemple, Port Mathurin R1234, Rodrigues, Mauritius', 'Rue Exemple | R1234 | Port Mathurin |  | Mauritius'),
  A('mu: ohne PLZ', 'Villa 3, Example Road, Grand Baie, Mauritius', 'Villa 3, Example Road |  | Grand Baie |  | Mauritius'),
  // Groß- und Kleinschreibung im Ortsnamen: richtig Geschriebenes bleibt, Zusatz in Klammern groß
  N('de: Zusatz in Klammern bleibt groß', 'Musterweg 5, 87435 Kempten (Allgäu)', 'Musterweg 5, 87435 Kempten (Allgäu)'),
  N('de: Zusatz in Klammern wird groß', 'Musterweg 5, 87435 Kempten (allgäu)', 'Musterweg 5, 87435 Kempten (Allgäu)'),
  N('de: alles klein', 'Musterweg 5, 87435 kempten (allgäu)', 'Musterweg 5, 87435 Kempten (Allgäu)'),
  N('de: alles groß', 'Musterweg 5, 87435 KEMPTEN (ALLGÄU)', 'Musterweg 5, 87435 Kempten (Allgäu)'),
  N('de: kleine Wörter klein', 'Musterweg 5, 87547 MUSTERSTADT IM ALLGÄU', 'Musterweg 5, 87547 Musterstadt im Allgäu'),
  N('de: (im Allgäu)', 'Musterweg 5, 87547 Musterstadt (im Allgäu)', 'Musterweg 5, 87547 Musterstadt (im Allgäu)'),
  N('de: vor der Höhe', 'Musterweg 5, 61348 Bad Homburg vor der Höhe', 'Musterweg 5, 61348 Bad Homburg vor der Höhe'),
  N('de: ob der Tauber', 'Musterweg 5, 91541 Rothenburg Ob Der Tauber', 'Musterweg 5, 91541 Rothenburg ob der Tauber'),
  N('de: Abkürzung bleibt', 'Musterweg 5, 97616 Bad Neustadt a.d. Saale', 'Musterweg 5, 97616 Bad Neustadt a.d. Saale'),
  N('de: Schrägstrich', 'Musterweg 5, 06108 Halle/Saale', 'Musterweg 5, 06108 Halle/Saale'),
  N('de: Bindestrich', 'Musterweg 5, 44575 castrop-rauxel', 'Musterweg 5, 44575 Castrop-Rauxel'),
  N('mu: PLZ vor dem Ort wird umgestellt', '12 Example Road, 80813 Moka, Mauritius', '12 Example Road, Moka 80813, Mauritius'),
  N('mu: bleibt', '12 Example Road, Moka 80813, Mauritius', '12 Example Road, Moka 80813, Mauritius'),
  B('mu: Brief', '12 Example Road, Moka 80813, Mauritius', '12 Example Road / MOKA 80813 / MAURITIUS'),
  B('mu: Brief ohne PLZ', 'Villa 3, Example Road, Grand Baie, Mauritius', 'Villa 3, Example Road / GRAND BAIE / MAURITIUS'),
  V('mu: Apple Kontakte', ';;12 Example Road;Moka;;80813;Mauritius', '12 Example Road, Moka 80813, Mauritius'),
  X('mu: Signatur', 'Eva Example\n12 Example Road\nMoka 80813\nMauritius', '12 Example Road, Moka 80813, Mauritius'),
  Z('mu', '12 Example Road\nMoka 80813\nMauritius', '12 Example Road, Moka 80813, Mauritius'),
  N('de: 5-stellige PLZ bleibt deutsch', 'Musterweg 5, 30510 Beispielstadt', 'Musterweg 5, 30510 Beispielstadt'),
  // 10. Réunion (und die anderen französischen Überseedepartements): eigenes Land für die Post, PLZ 974…
  A('re: Land Réunion', '12 rue de l’Exemple, 97400 Saint-Denis, Réunion', '12 rue de l’Exemple | 97400 | Saint-Denis |  | Réunion'),
  A('re: „La Réunion“', '12 rue de l’Exemple, 97400 Saint-Denis, La Réunion', '12 rue de l’Exemple | 97400 | Saint-Denis |  | Réunion'),
  A('re: mit „France“', '12 rue de l’Exemple, 97434 Saint-Gilles-les-Bains, France', '12 rue de l’Exemple | 97434 | Saint-Gilles-les-Bains |  | Réunion'),
  A('re: bekannter Ort ohne Land', '12 rue de l’Exemple, 97434 Saint-Gilles-les-Bains', '12 rue de l’Exemple | 97434 | Saint-Gilles-les-Bains |  | Réunion'),
  A('de: PLZ 974.. bleibt deutsch', 'Musterweg 5, 97421 Schweinfurt', 'Musterweg 5 | 97421 | Schweinfurt |  | ?Deutschland'),
  A('fr: Saint-Denis bei Paris bleibt Frankreich', '12 rue de l’Exemple, 93200 Saint-Denis, France', '12 rue de l’Exemple | 93200 | Saint-Denis |  | Frankreich'),
  N('re: „Reunion, France“ einheitlich', '12 rue de l’Exemple, 97400 Saint-Denis, Reunion, France', '12 rue de l’Exemple, 97400 Saint-Denis, Réunion'),
  B('re: Brief', '12 rue de l’Exemple, 97400 Saint-Denis, Réunion', '12 rue de l’Exemple / 97400 SAINT-DENIS / RÉUNION'),
  V('re: Apple Kontakte', ';;12 rue de l’Exemple;Saint-Denis;;97400;France', '12 rue de l’Exemple, 97400 Saint-Denis, Réunion'),
];
