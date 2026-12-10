/* Prüfsammlung für die automatische Tabellen-Erkennung (tabPrep → tabAuto → tabRec).
 * Aufbau der Tabellen nach öffentlich dokumentierten Formaten: Outlook- und Google-Kontakte-Export, Thunderbird,
 * Vereinsverwaltungen (netXP-Verein, DFBnet), Schulverwaltung (ASV Bayern, Schülerimport), Deutsche Post / Serienbrief,
 * LinkedIn, Mailchimp; dazu typische selbstgemachte Listen (Klassen-, Kita-, Weihnachts-, Gäste-, Vereinslisten),
 * Tabellen ohne Kopfzeile, mit Titelzeilen, mit wiederholtem Kopf und Folgezeilen sowie Text aus Live Text.
 * Alle Namen, Anschriften, Nummern und Adressen sind erfunden (Domains .example, Nummern mit 0000).
 *
 * Je Fall: rows (Tabelle) oder text (eingefügter Text); map: erwartete Zuordnung je Spaltenkopf;
 * r: erwartete Werte je Eintrag (Index nach der Kopfzeile). Nur angegebene Werte werden verglichen.
 *   vn/nn: Vor-/Nachname, erw: Erwachsene „Vorname Nachname“, kid: Kinder, adr: erste Anschrift, tel/mail: alle Werte,
 *   zu: Zuordnung der Telefone und E-Mails zum Elternteil (Index, - = Haushalt), n: Anzahl Einträge
 */
module.exports = [
  { name: 'Klassenliste wie aus der Schule (Kind, Eltern je Zeile, Anschrift mit Zeilenumbruch, mehrere Nummern je Zelle)',
    rows: [['Name', 'Vorname', 'Name Eltern', 'Adresse', 'Telefon', 'E-Mail'],
      ['Albers', 'Ida', 'Jana Albers\nOlaf Albers', 'Lindenstr. 4\n70000 Musterstadt', '0711-0000101\n0170-0000102', 'jana.albers@example.org\nolaf.albers@example.org'],
      ['Brandt', 'Mats', 'Svenja Kühn', '', '0711-0000201', 'svenja.kuehn@example.com'],
      ['Celik', 'Emre', '', '', '', ''],
      ['Dorn', 'Lea', 'Karin Dorn-Weber\nPeter Weber', 'Am Gänsberg 12a, 70000 Musterstadt', '0171-0000301', 'familie.dorn@example.net']],
    map: { 'Name': 'K:nachname', 'Vorname': 'K:vorname', 'Name Eltern': 'erw', 'Adresse': 'adresse', 'Telefon': 'tel', 'E-Mail': 'email' },
    r: [{ nn: 'Albers', erw: ['Jana Albers', 'Olaf Albers'], kid: ['Ida Albers'], adr: 'Lindenstr. 4, 70000 Musterstadt', tel: ['0711-0000101', '0170-0000102'], zu: { tel: [0, 1], mail: [0, 1] } },
      { nn: 'Brandt', erw: ['Svenja Kühn'], kid: ['Mats Brandt'], tel: ['0711-0000201'], mail: ['svenja.kuehn@example.com'], zu: { mail: [0] } },
      { nn: 'Celik', erw: [], kid: ['Emre Celik'] },
      { nn: 'Dorn', erw: ['Karin Dorn-Weber', 'Peter Weber'], adr: 'Am Gänsberg 12a, 70000 Musterstadt', tel: ['0171-0000301'], zu: { mail: ['-'] } }] },

  { name: 'Klassenliste mit Titelzeilen, wiederholtem Kopf und Folgezeilen (wie aus PDF)',
    rows: [['Klasse 5b – Elternliste Schuljahr 2026/27', '', '', '', ''], ['', '', '', '', ''],
      ['Nr.', 'Schüler/in', 'Erziehungsberechtigte', 'Telefon', 'E-Mail'],
      ['1', 'Fuchs, Paul', 'Anna Fuchs', '0170 0000401', 'anna.fuchs@example.org'],
      ['', '', 'Bernd Fuchs', '0170 0000402', 'bernd.fuchs@example.org'],
      ['Nr.', 'Schüler/in', 'Erziehungsberechtigte', 'Telefon', 'E-Mail'],
      ['2', 'Graf, Mila', 'Tina Graf', '0170 0000501', '']],
    map: { 'Nr.': '', 'Schüler/in': 'K:name', 'Erziehungsberechtigte': 'erw', 'Telefon': 'tel', 'E-Mail': 'email' },
    r: [{ n: 2 }, { nn: 'Fuchs', kid: ['Paul Fuchs'], erw: ['Anna Fuchs', 'Bernd Fuchs'], zu: { tel: [0, 1], mail: [0, 1] } }, { nn: 'Graf', kid: ['Mila Graf'], erw: ['Tina Graf'] }] },

  { name: 'Schulverwaltung (ASV-Bayern-Schülerimport): Erziehungsberechtigte 1 und 2 in eigenen Spalten',
    rows: [['Klasse', 'Name', 'Vornamen', 'Rufname', 'Geburtstag', 'Straße', 'Hausnummer', 'Postleitzahl', 'Ort', 'Erziehungsberechtigter 1 Anrede', 'Erziehungsberechtigter 1 Name', 'Erziehungsberechtigter 1 Vorname', 'Erziehungsberechtigter 1 Handy', 'Erziehungsberechtigter 1 Email', 'Erziehungsberechtigter 2 Name', 'Erziehungsberechtigter 2 Vorname', 'Erziehungsberechtigter 2 Telefon', 'Erziehungsberechtigter 2 Email'],
      ['6a', 'Hahn', 'Lina Marie', 'Lina', '14.03.2015', 'Bergweg', '7', '80000', 'Musterhausen', 'Frau', 'Hahn', 'Petra', '0151 0000601', 'petra.hahn@example.org', 'Yilmaz', 'Can', '089 0000602', 'can.yilmaz@example.org']],
    map: { 'Klasse': 'gruppe', 'Name': 'K:nachname', 'Vornamen': 'K:vorname', 'Geburtstag': 'K:geb', 'Straße': 'strasse', 'Hausnummer': 'hausnr', 'Postleitzahl': 'plz', 'Ort': 'ort', 'Erziehungsberechtigter 1 Name': 'E1:nachname', 'Erziehungsberechtigter 1 Vorname': 'E1:vorname', 'Erziehungsberechtigter 1 Handy': 'E1:mobil', 'Erziehungsberechtigter 1 Email': 'E1:email', 'Erziehungsberechtigter 2 Name': 'E2:nachname', 'Erziehungsberechtigter 2 Telefon': 'E2:tel' },
    r: [{ nn: 'Hahn', kid: ['Lina Marie Hahn 2015-03-14'], erw: ['Petra Hahn', 'Can Yilmaz'], adr: 'Bergweg 7, 80000 Musterhausen', zu: { tel: [0, 1], mail: [0, 1] }, grp: ['6a'] }] },

  { name: 'Kita-Liste: Kind, Geburtstag, Mutter, Vater, Telefon je Elternteil',
    rows: [['Kind', 'Geburtstag', 'Mutter', 'Vater', 'Handy Mutter', 'Handy Vater', 'Anschrift'],
      ['Nele Ivanova', '02.11.2021', 'Olga Ivanova', 'Sergej Ivanov', '0160 0000701', '0160 0000702', 'Wiesenweg 3, 12000 Musterdorf']],
    map: { 'Kind': 'K:name', 'Geburtstag': 'K:geb', 'Mutter': 'E1:name', 'Vater': 'E2:name', 'Handy Mutter': 'E1:mobil', 'Handy Vater': 'E2:mobil', 'Anschrift': 'adresse' },
    r: [{ nn: 'Ivanova', kid: ['Nele Ivanova 2021-11-02'], erw: ['Olga Ivanova', 'Sergej Ivanov'], zu: { tel: [0, 1] }, adr: 'Wiesenweg 3, 12000 Musterdorf' }] },

  { name: 'Sportverein Jugend: Spieler, Jahrgang, Eltern, Handy Eltern',
    rows: [['Spieler', 'Jahrgang', 'Eltern', 'Handy Eltern', 'E-Mail Eltern'],
      ['Jonas Keller', '2014', 'Mia und Tom Keller', '0172 0000801 / 0172 0000802', 'keller@example.de']],
    map: { 'Spieler': 'K:name', 'Jahrgang': 'K:gebj', 'Eltern': 'erw', 'Handy Eltern': 'E:mobil|mobil', 'E-Mail Eltern': 'E:email|email' },
    r: [{ nn: 'Keller', kid: ['Jonas Keller'], erw: ['Mia Keller', 'Tom Keller'], tel: ['0172 0000801', '0172 0000802'] }] },

  { name: 'Outlook-Export (deutsch)',
    rows: [['Anrede', 'Vorname', 'Weitere Vornamen', 'Nachname', 'Suffix', 'Firma', 'Abteilung', 'Position', 'Straße geschäftlich', 'Ort geschäftlich', 'Postleitzahl geschäftlich', 'Land/Region geschäftlich', 'Straße privat', 'Ort privat', 'Postleitzahl privat', 'Land/Region privat', 'Telefon geschäftlich', 'Telefon privat', 'Mobiltelefon', 'E-Mail-Adresse', 'E-Mail 2: Adresse', 'Geburtstag', 'Notizen', 'Kategorien', 'Webseite'],
      ['Herr', 'Lars', 'Johann', 'Möller', '', 'Möller Bau GmbH', 'Einkauf', 'Leiter Einkauf', 'Industriestr. 9', 'Hamburg', '20000', 'Deutschland', 'Elbchaussee 100', 'Hamburg', '22000', 'Deutschland', '040 0000901', '040 0000902', '0175 0000903', 'l.moeller@moeller-bau.example', 'lars.moeller@example.org', '5.7.1980', 'Kunde seit 2010', 'Geschäftlich; Weihnachtspost', 'www.moeller-bau.example']],
    map: { 'Anrede': 'anredeK', 'Vorname': 'vorname', 'Weitere Vornamen': '', 'Nachname': 'nachname', 'Firma': 'firma', 'Position': 'funktion', 'Straße geschäftlich': 'G:strasse', 'Ort geschäftlich': 'G:ort', 'Postleitzahl geschäftlich': 'G:plz', 'Straße privat': 'strasse', 'Ort privat': 'ort', 'Postleitzahl privat': 'plz', 'Telefon geschäftlich': 'G:tel', 'Telefon privat': 'tel', 'Mobiltelefon': 'mobil', 'E-Mail-Adresse': 'email', 'Geburtstag': 'geb', 'Notizen': 'notiz', 'Kategorien': 'gruppe', 'Webseite': 'web' },
    r: [{ vn: 'Lars', nn: 'Möller', org: 'Möller Bau GmbH', geb: '1980-07-05', adrs: ['Elbchaussee 100, 22000 Hamburg|privat', 'Industriestr. 9, 20000 Hamburg|geschäftlich'], tel: ['040 0000902', '0175 0000903', '040 0000901'], grp: ['Geschäftlich', 'Weihnachtspost'] }] },

  { name: 'Google-Kontakte-Export (englisch, mit Label-Spalten)',
    rows: [['First Name', 'Middle Name', 'Last Name', 'Name Prefix', 'Organization Name', 'Organization Title', 'Birthday', 'Notes', 'Labels', 'E-mail 1 - Label', 'E-mail 1 - Value', 'Phone 1 - Label', 'Phone 1 - Value', 'Address 1 - Label', 'Address 1 - Formatted', 'Address 1 - Street', 'Address 1 - City', 'Address 1 - Postal Code', 'Address 1 - Country'],
      ['Sophie', '', 'Lang', 'Dr.', '', '', '1979-04-23', '', '* myContacts', 'Home', 'sophie.lang@example.com', 'Mobile', '+49 152 0001001', 'Home', 'Rosenweg 2\n50000 Köln\nDeutschland', 'Rosenweg 2', 'Köln', '50000', 'Germany']],
    map: { 'First Name': 'vorname', 'Middle Name': '', 'Last Name': 'nachname', 'Name Prefix': 'titel', 'E-mail 1 - Label': '', 'E-mail 1 - Value': 'email', 'Phone 1 - Label': '', 'Phone 1 - Value': 'mobil|tel', 'Address 1 - Street': 'strasse', 'Address 1 - City': 'ort', 'Address 1 - Postal Code': 'plz', 'Address 1 - Country': 'land' },
    r: [{ vn: 'Sophie', nn: 'Lang', tit: 'Dr.', geb: '1979-04-23', adr: 'Rosenweg 2, 50000 Köln', tel: ['+49 152 0001001'], art: ['Mobil'] }] },

  { name: 'Thunderbird-Export (deutsch, Geburtstag in drei Spalten)',
    rows: [['Vorname', 'Nachname', 'Anzeigename', 'Spitzname', 'Primäre E-Mail-Adresse', 'Sekundäre E-Mail-Adresse', 'Tel. dienstlich', 'Tel. privat', 'Fax-Nummer', 'Mobil-Tel.-Nr.', 'Privat: Adresse', 'Privat: Ort', 'Privat: PLZ', 'Privat: Land', 'Geburtsjahr', 'Geburtsmonat', 'Geburtstag', 'Notizen'],
      ['Greta', 'Wolf', 'Greta Wolf', 'Gretl', 'greta.wolf@example.net', '', '030 0001101', '030 0001102', '030 0001109', '0176 0001103', 'Kastanienallee 5', 'Berlin', '10000', 'Deutschland', '1990', '8', '17', '']],
    map: { 'Vorname': 'vorname', 'Nachname': 'nachname', 'Primäre E-Mail-Adresse': 'email', 'Tel. dienstlich': 'G:tel', 'Tel. privat': 'tel', 'Fax-Nummer': '', 'Mobil-Tel.-Nr.': 'mobil', 'Privat: Adresse': 'strasse', 'Privat: Ort': 'ort', 'Privat: PLZ': 'plz', 'Geburtsjahr': 'gebj', 'Geburtsmonat': 'gebm', 'Geburtstag': 'gebt' },
    r: [{ vn: 'Greta', nn: 'Wolf', geb: '1990-08-17', adr: 'Kastanienallee 5, 10000 Berlin', tel: ['030 0001102', '0176 0001103', '030 0001101'] }] },

  { name: 'Vereinsverwaltung (netXP-Verein-Import)',
    rows: [['Nr.', 'Anrede', 'Titel', 'Vorname', 'Nachname', 'Straße', 'PLZ', 'Ort', 'LKZ', 'Geburtsdatum', 'Telefon Privat', 'Telefon Arbeit', 'Handy', 'Email Privat', 'Email Arbeit', 'Briefanrede', 'Eintrittsdatum', 'IBAN'],
      ['17', 'Frau', 'Dr.', 'Ursula', 'Kern', 'Rosengasse 23', '34000', 'Kassel', 'D', '03.02.1961', '0561 0001201', '0561 0001202', '0171 0001203', 'ursula.kern@example.org', 'u.kern@klinik.example', 'Liebe Ursula', '01.01.1999', 'DE00 0000 0000 0000 0000 00']],
    map: { 'Nr.': '', 'Anrede': 'anredeK', 'Titel': 'titel', 'Vorname': 'vorname', 'Nachname': 'nachname', 'Straße': 'strasse', 'PLZ': 'plz', 'Ort': 'ort', 'LKZ': 'land', 'Geburtsdatum': 'geb', 'Telefon Privat': 'tel', 'Telefon Arbeit': 'G:tel', 'Handy': 'mobil', 'Email Privat': 'email', 'Email Arbeit': 'G:email', 'Briefanrede': 'anrede', 'Eintrittsdatum': '', 'IBAN': '' },
    r: [{ vn: 'Ursula', nn: 'Kern', tit: 'Dr.', anrede: 'Frau', geb: '1961-02-03', adr: 'Rosengasse 23, 34000 Kassel', mailTyp: ['privat', 'geschäftlich'], briefanrede: 'Liebe Ursula' }] },

  { name: 'Vereinsverwaltung (DFBnet-Import)',
    rows: [['Mitglieds-Nr', 'Anrede', 'Titel', 'Vorname', 'Nachname', 'Straße', 'Zusatzadresse', 'PLZ', 'Ort', 'Land', 'Geburtsdatum', 'Geschlecht', 'Telefon', 'Fax', 'Mobil', 'E-Mail', 'Web', 'Eintrittsdatum', 'Status'],
      ['A-0042', 'Herr', '', 'Kevin', 'Nowak', 'Sportplatzweg 1', '', '44000', 'Dortmund', 'Deutschland', '1995-09-30', 'm', '0231 0001301', '', '0157 0001302', 'kevin.nowak@example.com', '', '2005-08-01', 'aktiv']],
    map: { 'Mitglieds-Nr': '', 'Anrede': 'anredeK', 'Vorname': 'vorname', 'Nachname': 'nachname', 'Straße': 'strasse', 'PLZ': 'plz', 'Ort': 'ort', 'Land': 'land', 'Geburtsdatum': 'geb', 'Telefon': 'tel', 'Fax': '', 'Mobil': 'mobil', 'E-Mail': 'email', 'Eintrittsdatum': '', 'Status': '' },
    r: [{ vn: 'Kevin', nn: 'Nowak', geb: '1995-09-30', adr: 'Sportplatzweg 1, 44000 Dortmund' }] },

  { name: 'Serienbrief / Deutsche Post (Name = Nachname, Hausnummer getrennt)',
    rows: [['Anrede', 'Titel', 'Vorname', 'Name', 'Firma', 'Straße', 'Hausnummer', 'PLZ', 'Ort', 'Land'],
      ['Herr', 'Prof. Dr.', 'Jonas', 'von Albrecht', '', 'Lindenallee', '12', '04000', 'Leipzig', ''],
      ['', '', '', '', 'Elbe Solar GmbH', 'Kamenzer Straße', '20', '01000', 'Dresden', '']],
    map: { 'Anrede': 'anredeK', 'Titel': 'titel', 'Vorname': 'vorname', 'Name': 'nachname', 'Firma': 'firma', 'Straße': 'strasse', 'Hausnummer': 'hausnr', 'PLZ': 'plz', 'Ort': 'ort', 'Land': 'land' },
    r: [{ vn: 'Jonas', nn: 'von Albrecht', tit: 'Prof. Dr.', adr: 'Lindenallee 12, 04000 Leipzig' }, { org: 'Elbe Solar GmbH', adr: 'Kamenzer Straße 20, 01000 Dresden' }] },

  { name: 'Weihnachtskarten: Familie, Straße, PLZ/Ort',
    rows: [['Familie', 'Straße', 'PLZ/Ort'], ['Familie Hofmann', 'Am Mühlbach 7', '79000 Freiburg'], ['Anna und Bernd Roth', 'Talweg 2', '79000 Freiburg']],
    map: { 'Familie': 'name', 'Straße': 'strasse', 'PLZ/Ort': 'plzort' },
    r: [{ nn: 'Familie Hofmann', adr: 'Am Mühlbach 7, 79000 Freiburg' }, { vn: 'Anna und Bernd', nn: 'Roth', adr: 'Talweg 2, 79000 Freiburg' }] },

  { name: 'Hochzeitsgäste: Gast, Begleitung, Adresse, Zusage, Menü',
    rows: [['Gast', 'Begleitung', 'Adresse', 'Zusage', 'Menü'], ['Clara Stein', 'Felix Berger', 'Uferweg 9, 60000 Frankfurt', 'ja', 'vegetarisch']],
    map: { 'Gast': 'name', 'Begleitung': 'P:name', 'Adresse': 'adresse', 'Zusage': '', 'Menü': '' },
    r: [{ erw: ['Clara Stein', 'Felix Berger'], adr: 'Uferweg 9, 60000 Frankfurt' }] },

  { name: 'LinkedIn Connections.csv (englisch)',
    rows: [['First Name', 'Last Name', 'URL', 'Email Address', 'Company', 'Position', 'Connected On'], ['Tobias', 'Krause', 'https://www.linkedin.com/in/tkrause-example', 't.krause@elbe-solar.example', 'Elbe Solar GmbH', 'Projektleiter', '12 Mar 2023']],
    map: { 'First Name': 'vorname', 'Last Name': 'nachname', 'Email Address': 'email', 'Company': 'firma', 'Position': 'funktion', 'Connected On': '' },
    r: [{ vn: 'Tobias', nn: 'Krause', org: 'Elbe Solar GmbH', mailTyp: ['geschäftlich'] }] },

  { name: 'Mailchimp-Export',
    rows: [['Email Address', 'First Name', 'Last Name', 'Address', 'Phone Number', 'Birthday', 'TAGS'], ['nina.ruf@example.org', 'Nina', 'Ruf', 'Hafenstraße 3, 28000 Bremen', '0421 0001401', '07/14', 'Newsletter']],
    map: { 'Email Address': 'email', 'First Name': 'vorname', 'Last Name': 'nachname', 'Address': 'adresse', 'Phone Number': 'tel' },
    r: [{ vn: 'Nina', nn: 'Ruf', adr: 'Hafenstraße 3, 28000 Bremen', tel: ['0421 0001401'] }] },

  { name: 'Telefonliste (FRITZ!Box-Stil): Name ganz, mehrere Nummern',
    rows: [['Name', 'Telefon privat', 'Mobil', 'Telefon geschäftlich'], ['Weber, Henrike', '0761 0001501', '0151 0001502', '0761 0001503']],
    map: { 'Name': 'name', 'Telefon privat': 'tel', 'Mobil': 'mobil', 'Telefon geschäftlich': 'G:tel' },
    r: [{ vn: 'Henrike', nn: 'Weber', tel: ['0761 0001501', '0151 0001502', '0761 0001503'] }] },

  { name: 'Ohne Kopfzeile: Name, Straße, PLZ Ort, Telefon, E-Mail',
    rows: [['Müller, Anna', 'Hauptstr. 5', '12000 Musterstadt', '0171 0001601', 'anna.mueller@example.org'], ['Schulz, Peter', 'Birkenweg 1a', '12000 Musterstadt', '030 0001602', 'peter.schulz@example.org'], ['Yildiz, Elif', 'Markt 3', '12000 Musterstadt', '0176 0001603', '']],
    map: { 'Spalte 1': 'name', 'Spalte 2': 'strasse', 'Spalte 3': 'plzort', 'Spalte 4': 'mobil|tel', 'Spalte 5': 'email' },
    r: [{ vn: 'Anna', nn: 'Müller', adr: 'Hauptstr. 5, 12000 Musterstadt' }, { vn: 'Peter', nn: 'Schulz' }, { vn: 'Elif', nn: 'Yildiz' }] },

  { name: 'Ohne Kopfzeile: Vorname und Nachname getrennt, E-Mail',
    rows: [['Anna', 'Becker', 'anna.becker@example.org'], ['Jonas', 'Wagner', 'jonas.wagner@example.org'], ['Fatma', 'Arslan', 'fatma.arslan@example.org']],
    map: { 'Spalte 1': 'vorname', 'Spalte 2': 'nachname', 'Spalte 3': 'email' },
    r: [{ vn: 'Anna', nn: 'Becker' }, { vn: 'Jonas', nn: 'Wagner' }] },

  { name: 'Ohne Kopfzeile: Nachname vor Vorname',
    rows: [['Becker', 'Anna', '0170 0001701'], ['Wagner', 'Jonas', '0170 0001702'], ['Arslan', 'Fatma', '0170 0001703']],
    map: { 'Spalte 1': 'nachname', 'Spalte 2': 'vorname', 'Spalte 3': 'mobil|tel' },
    r: [{ vn: 'Anna', nn: 'Becker' }] },

  { name: 'Schweiz: PLZ/Ort mit 4 Stellen, Natel',
    rows: [['Name', 'Vorname', 'Adresse', 'PLZ/Ort', 'Natel'], ['Meier', 'Reto', 'Bahnhofstrasse 1', '8000 Zürich', '079 000 18 01']],
    map: { 'Name': 'nachname', 'Vorname': 'vorname', 'Adresse': 'strasse', 'PLZ/Ort': 'plzort', 'Natel': 'mobil' },
    r: [{ vn: 'Reto', nn: 'Meier', adr: 'Bahnhofstrasse 1, 8000 Zürich' }] },

  { name: 'Österreich: Anschrift in einer Zelle mit A- und Land',
    rows: [['Name', 'Anschrift'], ['Peter Gruber', 'Hauptplatz 3\nA-8010 Graz\nÖsterreich']],
    map: { 'Name': 'name', 'Anschrift': 'adresse' },
    r: [{ vn: 'Peter', nn: 'Gruber', adr: 'Hauptplatz 3, 8010 Graz, Österreich', land: 'Österreich' }] },

  { name: 'Englisches Adressbuch: Full Name, Street Address, City, ZIP',
    rows: [['Full Name', 'Street Address', 'City', 'ZIP', 'Phone', 'Email'], ['Emma Clark', 'Rheinallee 8', 'Mainz', '55000', '06131 0001901', 'emma.clark@example.com']],
    map: { 'Full Name': 'name', 'Street Address': 'strasse', 'City': 'ort', 'ZIP': 'plz', 'Phone': 'tel', 'Email': 'email' },
    r: [{ vn: 'Emma', nn: 'Clark', adr: 'Rheinallee 8, 55000 Mainz' }] },

  { name: 'Kopf passt nicht zum Inhalt: „Kontakt“ enthält E-Mails, „Info“ Telefonnummern',
    rows: [['Person', 'Kontakt', 'Info'], ['Mara Engel', 'mara.engel@example.org', '0170 0002001'], ['Udo Frank', 'udo.frank@example.org', '0170 0002002']],
    map: { 'Person': 'name', 'Kontakt': 'email', 'Info': 'mobil|tel' },
    r: [{ vn: 'Mara', nn: 'Engel', tel: ['0170 0002001'] }] },

  { name: 'Geschlecht m/w und Ansprache',
    rows: [['Vorname', 'Nachname', 'Geschlecht', 'Ansprache', 'E-Mail'], ['Lukas', 'Pohl', 'm', 'Lieber Lukas', 'lukas.pohl@example.org']],
    map: { 'Geschlecht': 'anredeK', 'Ansprache': 'anrede' },
    r: [{ anrede: 'Herr', briefanrede: 'Lieber Lukas' }] },

  { name: 'Mehrere Telefone in einer Zelle mit Bezeichnung',
    rows: [['Name', 'Telefon'], ['Iris Lorenz', 'privat: 0221 0002101 / mobil: 0160 0002102']],
    r: [{ tel: ['0221 0002101', '0160 0002102'], art: ['Telefon', 'Mobil'] }] },

  { name: 'Haushaltsliste: Vornamen (Haushalt) + Nachname',
    rows: [['Nachname', 'Vornamen Eltern', 'Straße', 'PLZ', 'Ort'], ['Roth', 'Anna und Bernd', 'Talweg 2', '79000', 'Freiburg']],
    map: { 'Nachname': 'nachname', 'Vornamen Eltern': 'eltern', 'Straße': 'strasse' },
    r: [{ vn: 'Anna und Bernd', nn: 'Roth' }] },

  { name: 'Excel-Datumszellen im US-Format und Kategorie',
    rows: [['Vorname', 'Nachname', 'Geburtstag', 'Kategorie'], ['Paula', 'Seidel', '6/12/98', 'Freunde']],
    r: [{ geb: '1998-06-12', grp: ['Freunde'] }] },

  { name: 'Text mit Tabulatoren (Live Text aus dem Foto einer Liste)',
    text: 'Name\tTelefon\tE-Mail\nRuth Haas\t0170 0002201\truth.haas@example.org\nOtto Vogt\t0170 0002202\totto.vogt@example.org\nZoe Brand\t0170 0002203\t',
    map: { 'Name': 'name', 'Telefon': 'tel', 'E-Mail': 'email' },
    r: [{ vn: 'Ruth', nn: 'Haas' }, { vn: 'Otto', nn: 'Vogt' }] },

  { name: 'Text mit Semikolon',
    text: 'Vorname;Nachname;Straße;PLZ;Ort\nKai;Busch;Feldweg 4;30000;Hannover\nEva;Ernst;Moorweg 6;30000;Hannover',
    r: [{ vn: 'Kai', nn: 'Busch', adr: 'Feldweg 4, 30000 Hannover' }] },

  { name: 'Text ohne Kopf, durch Kommas getrennt',
    text: 'Anna Müller, Hauptstr. 5, 12000 Musterstadt, 0171 0002301\nPeter Schulz, Birkenweg 1a, 12000 Musterstadt, 030 0002302\nElif Yildiz, Markt 3, 12000 Musterstadt, 0176 0002303',
    r: [{ vn: 'Anna', nn: 'Müller', adr: 'Hauptstr. 5, 12000 Musterstadt', tel: ['0171 0002301'] }] },

  { name: 'Text mit breiten Lücken (aus PDF kopiert)',
    text: 'Name                 Telefon            E-Mail\nRuth Haas            0170 0002401       ruth.haas@example.org\nOtto Vogt            0170 0002402       otto.vogt@example.org\nZoe Brand            0170 0002403       zoe.brand@example.org',
    r: [{ vn: 'Ruth', nn: 'Haas', mail: ['ruth.haas@example.org'] }] },

  { name: 'Leere Spalten, Nummernspalte und Zwischenüberschriften',
    rows: [['lfd. Nr.', '', 'Name', 'Vorname', '', 'Telefon'], ['Gruppe A', '', '', '', '', ''], ['1', '', 'Engel', 'Mara', '', '0170 0002501'], ['2', '', 'Frank', 'Udo', '', '0170 0002502']],
    r: [{ n: 2 }, { vn: 'Mara', nn: 'Engel' }] },

  { name: 'Firmenliste: Firma, Ansprechpartner, Zentrale',
    rows: [['Firma', 'Ansprechpartner', 'Straße', 'PLZ', 'Ort', 'Zentrale', 'E-Mail'], ['Praxis am Elbufer GmbH', 'Dr. Katrin Vogel', 'Terrassenufer 5', '01000', 'Dresden', '0351 0002601', 'info@praxis-elbufer.example']],
    map: { 'Firma': 'firma', 'Ansprechpartner': 'name', 'Zentrale': 'tel' },
    r: [{ vn: 'Katrin', nn: 'Vogel', tit: 'Dr.', org: 'Praxis am Elbufer GmbH', adr: 'Terrassenufer 5, 01000 Dresden' }] },

  { name: 'Niederlande: Postcode mit Buchstaben',
    rows: [['Naam', 'Adres', 'Postcode', 'Plaats', 'E-mail'], ['Sanne de Vries', 'Keizersgracht 10', '1015 CJ', 'Amsterdam', 'sanne@example.nl']],
    map: { 'Adres': 'strasse|adresse', 'Postcode': 'plz', 'E-mail': 'email' },
    r: [{ mail: ['sanne@example.nl'] }] }
];
