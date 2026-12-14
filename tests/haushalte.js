/* Prüfsammlung: Haushalte und Kinder beim Einlesen erkennen (Text und Tabellen). Alle Namen sind erfunden.
 * Je Fall: text (eingefügter Text) oder rows (Tabelle) und soll: „Nachname: Erwachsene, K Kind …“ je Eintrag
 * (Person mit eigenem Nachnamen als „Vorname Nachname“, ? = Kind unsicher). Einzelpersonen: „P Vorname Nachname“.
 */
module.exports = [
  { name: 'Vornamen-Spalte mit „und“', rows: [['Vorname', 'Nachname', 'E-Mail'], ['Anna und Peter', 'Probst', 'a@probst.example']], soll: ['Probst: Anna, Peter'] },
  { name: 'Name ganz mit „&“', rows: [['Name', 'Ort'], ['Anna & Peter Probst', 'Köln']], soll: ['Probst: Anna, Peter'] },
  { name: 'Nachname zuerst', rows: [['Name', 'E-Mail'], ['Probst, Anna und Peter', 'a@probst.example']], soll: ['Probst: Anna, Peter'] },
  { name: 'Familie mit Vornamen', rows: [['Name', 'Adresse'], ['Familie Anna und Peter Probst', 'Lindenweg 3, 50667 Köln']], soll: ['Probst: Anna, Peter'] },
  { name: 'Verschiedene Nachnamen', rows: [['Name', 'Adresse'], ['Anna Probst und Peter Kühn', 'Lindenweg 3, 50667 Köln']], soll: ['Probst: Anna, Peter Kühn'] },
  { name: 'Spalten Familie, Eltern, Kinder', rows: [['Familie', 'Eltern', 'Kinder', 'Ort'], ['Probst', 'Anna und Peter', 'Ida, Mats', 'Köln'], ['Kühn', 'Lea', 'Tom (2016)', 'Bonn']], soll: ['Probst: Anna, Peter, K Ida, K Mats', 'Kühn: Lea, K Tom'] },
  { name: 'Kinder mit Geburtsjahr', rows: [['Name', 'Vornamen', 'Kinder'], ['Probst', 'Anna, Peter', 'Ida (2015), Mats (2018)']], soll: ['Probst: Anna, Peter, K Ida, K Mats'] },
  { name: 'Partner-Spalte und Kinder', rows: [['Nachname', 'Vorname', 'Partner', 'Kinder'], ['Probst', 'Anna', 'Peter', 'Ida und Mats']], soll: ['Probst: Anna, Peter, K Ida, K Mats'] },
  { name: 'Kinder in Klammern im Namen', rows: [['Name', 'Ort'], ['Anna und Peter Probst (Ida, Mats)', 'Köln']], soll: ['Probst: Anna, Peter, K Ida, K Mats'] },
  { name: 'Einzelperson bleibt Einzelperson', rows: [['Vorname', 'Nachname'], ['Anna', 'Probst']], soll: ['P Anna Probst'] },
  { name: 'Firma mit „&“ ist kein Haushalt', rows: [['Firma', 'Ort'], ['Schmidt & Partner', 'Köln']], soll: ['P  '] },
  { name: 'Text: Paar mit Nachname', text: 'Anna und Peter Probst\nLindenweg 3\n50667 Köln', soll: ['Probst: Anna, Peter'] },
  { name: 'Text: Paar mit Kindern', text: 'Anna & Peter Probst mit Ida und Mats\nLindenweg 3, 50667 Köln', soll: ['Probst: Anna, Peter, K Ida, K Mats'] },
  { name: 'Text: Familie und Vornamenzeile', text: 'Familie Probst\nAnna, Peter, Ida und Mats\nLindenweg 3, 50667 Köln', soll: ['Probst: Anna, Peter, K? Ida, K? Mats'] },
  { name: 'Text: verschiedene Nachnamen', text: 'Peter Probst und Anna Kühn\nLindenweg 3, 50667 Köln', soll: ['Probst: Peter, Anna Kühn'] },
  { name: 'Text: Person mit Kinderzeile', text: 'Anna Probst\nKinder: Ida (2015), Mats\nanna.probst@example.org', soll: ['Probst: Anna, K Ida, K Mats'] },
  { name: 'Text: Eheleute', text: 'Eheleute Anna und Peter Probst\nLindenweg 3\n50667 Köln', soll: ['Probst: Anna, Peter'] },
  { name: 'Text: Signatur bleibt Person', text: 'Tim Becker\nOrbitlabs GmbH\ntim.becker@orbitlabs.example', soll: ['P Tim Becker'] },
  { name: 'Text: Kanzlei & Partner bleibt Firma', text: 'Herr Thomas Schmidt\nSchmidt & Partner\nHauptstr. 5\n12345 Musterstadt', soll: ['P Thomas Schmidt'] },
  { name: 'Text: „*Birthday“ je Person ist keine weitere Person', text: 'Kai und Mira Probe\nKai *Birthday 03.04.1975\nMira *Birthday 05.06.1977\nLindenweg 3, 50667 Köln', soll: ['Probe: Kai, Mira'] },
];
