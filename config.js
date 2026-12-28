/* Einstellungen für die Kontaktbasis-App.
 * clientId: Anwendungs-ID (Client-ID) aus der App-Registrierung bei Microsoft (siehe EINRICHTUNG.md).
 * Ohne clientId läuft die App nur im Demo-Modus mit Beispieldaten. */
window.KB_CONFIG = {
  clientId: '637a6fb4-f5e7-46f2-b9e4-1666453d0840',
  authority: 'https://login.microsoftonline.com/common',
  // Normalbetrieb: nur die eigenen Dateien. Das weitere Recht (Dateien, die andere Konten freigegeben haben)
  // fordert die App erst an, wenn eine Funktion es braucht (Auszug für Clara, Vorschläge von Clara, fremde Mappe).
  scopes: ['User.Read', 'Files.ReadWrite'],
  scopesWide: ['User.Read', 'Files.ReadWrite.All'],
  // Nur für den Abgleich mit Outlook, wenn ihn jemand unter Einstellungen › Konten verbindet
  scopesKontakte: ['Contacts.ReadWrite']
};
