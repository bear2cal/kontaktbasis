/* Einstellungen für die Kontaktbasis-App.
 * clientId: Anwendungs-ID (Client-ID) aus der App-Registrierung bei Microsoft (siehe EINRICHTUNG.md).
 * Ohne clientId läuft die App nur im Demo-Modus mit Beispieldaten. */
window.KB_CONFIG = {
  clientId: '637a6fb4-f5e7-46f2-b9e4-1666453d0840',
  authority: 'https://login.microsoftonline.com/common',
  scopes: ['User.Read', 'Files.ReadWrite.All']
};
