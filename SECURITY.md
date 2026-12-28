# Sicherheit

## Schwachstellen melden

Bitte melden Sie Sicherheitslücken **nicht** als öffentliches Issue, sondern über
"Security" > "Report a vulnerability" (GitHub Private Vulnerability Reporting) in diesem Repository.
Wir antworten so schnell wie möglich, in der Regel innerhalb von 7 Tagen.

## Sicherheitsprinzipien

- Kein Server des Herausgebers, keine Telemetrie, keine Datenbank.
- Kalenderzugriff ausschließlich über Microsoft Graph mit der delegierten Mindestberechtigung `Calendars.ReadWrite`. `MailboxSettings.ReadWrite` wird nur angefragt, wenn der Nutzer „Farben in Outlook anlegen“ klickt, und nur für die Kategorienliste genutzt.
- Anmeldung über Nested App Authentication (MSAL.js); es werden keine Passwörter oder Tokens dauerhaft gespeichert.
- Ein optionaler Kartendienst-Schlüssel gehört dem Nutzer selbst, liegt nur in seinen Office-Roaming-Einstellungen
  und wird im HTTP-Header (nicht in der URL) übertragen.
- Content Security Policy im Task Pane, keine `innerHTML`-Zuweisungen (per ESLint erzwungen).
- Dependabot, CodeQL und `npm audit` laufen automatisch in GitHub Actions.
