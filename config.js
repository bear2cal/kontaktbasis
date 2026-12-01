/* Einstellungen für die Kontaktbasis-App.
 * clientId: Anwendungs-ID (Client-ID) aus der App-Registrierung bei Microsoft (siehe EINRICHTUNG.md).
 * Ohne clientId läuft die App nur im Demo-Modus mit Beispieldaten. */
window.KB_CONFIG = {
  clientId: '',
  authority: 'https://login.microsoftonline.com/common',
  scopes: ['User.Read', 'Files.ReadWrite.All']
};
