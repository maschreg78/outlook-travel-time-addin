# Travel Time für Outlook (Arbeitstitel)

Kostenloses, quelloffenes Outlook-Add-in (MIT-Lizenz). Es blockt Zeit rund um Termine im Kalender:

- **Reisezeit:** Anreise davor, Rückreise danach. Dauer manuell („30 min“, „1,5 h“) oder optional automatisch berechnet.
- **Teams-Meetings:** auf Wunsch automatisch **5 Min. Setup-Zeit davor** und **15 Min. Nachbereitung danach** (einstellbar).
- Blöcke wandern mit, wenn Datum oder Uhrzeit des Termins im Termin-Fenster geändert werden.

Moderner Nachfolger des alten VSTO-Add-ins „Travel Time for Outlook 2013“ (2015). Neu geschrieben, kein übernommener Code.

> Hinweis zum Namen: „Travel Time“ ist ein Arbeitstitel. Vor einer Veröffentlichung einen eigenen Produktnamen wählen.

## Wo läuft es?

| Outlook | Manifest | Status |
|---|---|---|
| Neues Outlook für Windows | `manifest.json` (Unified Manifest) | unterstützt |
| Klassisches Outlook für Windows (Microsoft 365, ab Version 2307) | `manifest.json` | unterstützt |
| Outlook im Web / outlook.com | `manifest.json` | unterstützt |
| Outlook für Mac | `manifest.xml` (Add-in-only-Manifest) | unterstützt |
| Outlook 2021/2024 (Kaufversion), ältere klassische Builds | `manifest.xml` | unterstützt, Funktionsumfang je nach Mailbox-API-Version |
| Exchange Server lokal (On-Premises) | – | nicht unterstützt (Graph und NAA benötigen Exchange Online) |

Beide Manifeste zeigen auf dieselbe Web-App. Ist beides installiert, blendet `manifest.json` die XML-Variante automatisch aus.

**Mindestvoraussetzungen:** Mailbox-API 1.8 für den Aufgabenbereich, 1.11 für das automatische Mitverschieben. Im klassischen Outlook für Windows läuft der Ereignis-Code ab Version 2403 zuverlässig (ältere Builds unterstützen nur ECMAScript 2016).

## Architektur (ohne laufende Kosten)

| Baustein | Lösung |
|---|---|
| Hosting | GitHub Pages (statisch, HTTPS) |
| Build, Tests, Sicherheit | GitHub Actions, Dependabot, CodeQL |
| Anmeldung | Nested App Authentication (MSAL.js) direkt im Add-in |
| Kalender | Microsoft Graph `/me/events` und `/me/calendarView`, Berechtigung `Calendars.ReadWrite` |
| Farbige Kategorien | Blöcke bekommen je Art (Reise, Teams-Setup, Teams-Nachbereitung) eine Kategorie. Das Zuordnen braucht keine Zusatzrechte; nur „Farben in Outlook anlegen“ fragt einmalig `MailboxSettings.ReadWrite` an. |
| Fahrzeit (optional) | openrouteservice mit dem **eigenen, kostenlosen Schlüssel** des Nutzers |
| Karte | Link „Route in Karten öffnen“ (Bing Maps), keine eingebettete Karte |
| Einstellungen | Office Roaming Settings im Postfach des Nutzers |

Kein eigener Server, keine Datenbank, keine Telemetrie.

```
src/
  core/          reine Logik, voll getestet (Dauer-Parsing, Blockplanung, Teams-Erkennung, Routing-Hilfen)
  graph/         Anmeldung (NAA) und Graph-Kalenderclient
  office/        Zugriff auf den geöffneten Termin und Roaming Settings
  routing/       openrouteservice (Bring your own key)
  taskpane/      Aufgabenbereich (HTML + TypeScript)
  events/        Ereignis-Handler (OnAppointmentTimeChanged)
manifest.json    Unified Manifest (neues/klassisches Outlook, Web)
manifest.xml     Add-in-only-Manifest (Mac, Kaufversionen, ältere Builds)
```

## Einrichtung

### 1. Voraussetzungen

- Node.js 22 oder 24, npm 10+
- Ein Microsoft-Konto (outlook.com/hotmail) oder Microsoft-365-Geschäftskonto

> Tipp: Das Projekt nicht in einem OneDrive-Ordner bauen. `node_modules` hat rund 1.000 Pakete und bremst die Synchronisierung. Besser z. B. `C:\Users\<Name>\Projects\`.

```powershell
npm install
```

### 2. App-Registrierung in Microsoft Entra ID (einmalig, kostenlos)

> **Nur mit privatem Microsoft-Konto (outlook.com/hotmail):** Microsoft lässt private Konten keine Apps mehr ohne eigenes
> Verzeichnis (Tenant) registrieren. Einmalig unter [azure.microsoft.com/free](https://azure.microsoft.com/free) ein kostenloses
> Azure-Konto anlegen (Kreditkarte nur zur Identitätsprüfung). Dabei entsteht automatisch ein Tenant, in dem Sie Administrator sind.
> Wer ein Microsoft-365-Geschäftskonto hat, nutzt einfach dessen Tenant.

1. [Microsoft Entra Admin Center](https://entra.microsoft.com) öffnen, rechts oben prüfen, dass der eigene Tenant aktiv ist
   (sonst über das Zahnrad **Verzeichnisse + Abonnements** wechseln).
2. **Entra ID > App-Registrierungen > Neue Registrierung**.
3. Name frei wählbar. Kontotypen: **Any Entra ID Tenant + Personal Microsoft accounts**
   (deutsch: „Konten in einem beliebigen Organisationsverzeichnis und persönliche Microsoft-Konten“). Umleitungs-URI leer lassen, **Registrieren**.
4. **Authentifizierung > Plattform hinzufügen > Single-Page-Anwendung**, URI `brk-multihub://localhost:3000`, **Konfigurieren**.
   Danach in derselben SPA-Plattform **URI hinzufügen**: `https://localhost:3000/redirect.html`. Diese zweite URI braucht die Ersatz-Anmeldung, falls Outlook keine eingebettete Anmeldung (NAA) anbietet.
   Für den Betrieb auf GitHub Pages später zusätzlich `brk-multihub://<benutzer>.github.io` und `https://<benutzer>.github.io/outlook-travel-time-addin/redirect.html`. Keine Häkchen bei „Implizite Genehmigung“.
5. **API-Berechtigungen > Berechtigung hinzufügen > Microsoft Graph > Delegierte Berechtigungen** > `Calendars.ReadWrite`.
   Optional für farbige Kategorien zusätzlich `MailboxSettings.ReadWrite`. Ohne diesen Eintrag fragt Outlook beim ersten Klick auf „Farben in Outlook anlegen“ trotzdem nach der Zustimmung; alternativ die Kategorien einfach selbst in Outlook mit demselben Namen anlegen.
   Keine Administratorzustimmung nötig, jeder Nutzer stimmt bei der ersten Anmeldung selbst zu.
6. **Übersicht** > **Anwendungs-ID (Client)** kopieren und in `src/config.ts` bei `ENTRA_CLIENT_ID` eintragen. Sie ist kein Geheimnis.
   Kein Client-Geheimnis und kein Zertifikat anlegen.

### 3. Lokal starten

Neues oder klassisches Outlook für Windows, Outlook im Web:

```powershell
npm start
```

Outlook für Mac oder ältere Desktop-Versionen:

```powershell
npm run start:desktop-legacy
```

Beide Befehle bauen das Projekt, installieren das lokale Entwicklerzertifikat (einmalig mit Rückfrage) und laden das Add-in per Sideloading. Danach einen Termin öffnen und auf **Reisezeit** in der Menüleiste klicken.

Manuelles Sideloading in Outlook im Web: **Einstellungen > Apps > Add-ins verwalten > Meine Add-ins > Benutzerdefiniertes Add-in hinzufügen > Aus Datei** und `manifest.json` wählen.

### 4. Qualitätsprüfung

```powershell
npm run check
```

führt Typprüfung, ESLint und Unit-Tests aus. `npm run validate` prüft `manifest.xml` mit Microsofts Validierungsdienst.

## Teams-Meetings vorbereiten

Im Aufgabenbereich unter **Teams-Meetings vorbereiten**:

- **Bei Teams-Meetings automatisch Puffer blocken** einschalten, Setup-Zeit (Standard 5 Min.) und Nachbereitung (Standard 15 Min.) anpassen, **Speichern**.
- Öffnet man danach den Aufgabenbereich bei einem Teams-Meeting ohne Blöcke, werden die Puffer sofort angelegt.
- Ändert man Datum oder Uhrzeit eines gespeicherten Teams-Meetings, legt das Add-in fehlende Puffer automatisch an.
- **Kommende 14 Tage jetzt vorbereiten** legt Puffer für alle anstehenden Teams-Meetings an, auch für erhaltene Einladungen und Serientermine.

Erkannt werden Teams-Meetings an den Graph-Feldern `isOnlineMeeting`/`onlineMeetingProvider` sowie am Teams-Beitrittslink. Übersprungen werden abgesagte, abgelehnte, ganztägige und als „frei“ markierte Termine sowie Termine, die schon Blöcke haben.

**Grenze ohne Server:** Ein Add-in läuft nur, wenn Outlook es startet. Neue Einladungen, die nie geöffnet werden, bekommen erst beim nächsten Klick auf „Kommende 14 Tage jetzt vorbereiten“ ihre Puffer. Ein vollautomatischer Hintergrunddienst bräuchte einen Server und widerspräche dem kostenlosen Modell.

## Fahrzeit berechnen (optional)

1. Kostenlos bei [openrouteservice](https://openrouteservice.org/dev/#/signup) registrieren und einen Schlüssel erzeugen.
2. Im Aufgabenbereich unter **Einstellungen** eintragen. Er wird nur in den Roaming Settings des eigenen Postfachs gespeichert und im HTTP-Header gesendet.
3. Startadresse eingeben, **Fahrzeit berechnen**. Das Ergebnis wird auf 5 Minuten aufgerundet als „Vorher“ übernommen.

Ohne Schlüssel funktioniert alles andere weiterhin.

## Veröffentlichung auf GitHub Pages

Danach läuft das Add-in ohne den eigenen Rechner, in allen Outlook-Versionen desselben Postfachs.

1. Öffentliches Repository anlegen (GitHub Pages ist für öffentliche Repositorys kostenlos) und diesen Ordner pushen.
2. **Settings > Pages > Source: GitHub Actions**.
3. Bei jedem Push auf `main` baut `.github/workflows/pages.yml` das Add-in und veröffentlicht es. Die URLs in den Manifesten werden dabei automatisch auf `https://<benutzer>.github.io/<repo>/` umgeschrieben.
4. In Entra unter **Authentifizierung > Single-Page-Anwendung** zusätzlich eintragen:
   `brk-multihub://<benutzer>.github.io` und `https://<benutzer>.github.io/<repo>/redirect.html`.
5. Testversion entfernen, sonst überdeckt sie die gehostete Version: Wurde sie über [aka.ms/olksideload](https://aka.ms/olksideload) geladen, dort unter **Meine Add-Ins > Benutzerdefinierte Add-Ins** beim Test-Add-in **…  > Entfernen**. Wurde sie mit `npm.cmd start` geladen, im Projektordner `npm.cmd run stop` ausführen.
6. `https://<benutzer>.github.io/<repo>/manifest.xml` herunterladen, [aka.ms/olksideload](https://aka.ms/olksideload) öffnen, **Meine Add-Ins > Benutzerdefiniertes Add-In hinzufügen > Aus Datei hinzufügen** und die Datei wählen. Die Installation gilt danach für das ganze Postfach (Web, neues und klassisches Outlook).
7. Firmen verteilen zentral über das **Microsoft 365 Admin Center > Integrierte Apps**.

## Datenschutz

| Daten | geht an | Zweck |
|---|---|---|
| Termin-ID, Zeiten, Betreff | Microsoft Graph (Ihr Postfach) | Blöcke anlegen und finden |
| Start- und Zieladresse | openrouteservice (nur bei Nutzung der Fahrzeit) | Route berechnen |
| Einstellungen, Schlüssel | Roaming Settings Ihres Postfachs | Speichern der Einstellungen |

Der Herausgeber erhält keine Daten. Blöcke werden als „privat“ angelegt.

## Bekannte Einschränkungen

- Serientermine werden im Aufgabenbereich noch nicht unterstützt (Sammelfunktion für Teams-Meetings verarbeitet einzelne Vorkommen).
- Verschieben per Drag & Drop im Kalender löst laut Microsoft kein Ereignis aus; Blöcke dann über den Aufgabenbereich aktualisieren.
- Blöcke werden beim Löschen eines Termins nicht automatisch entfernt (Office.js bietet dafür kein Ereignis).
- Die Content Security Policy des Aufgabenbereichs ist bewusst streng und muss im ersten echten Outlook-Test geprüft werden.
- `npm audit` meldet Funde nur in Entwicklungswerkzeugen von Microsoft (`office-addin-debugging`, `html-webpack-plugin`). Die ausgelieferte App hat 0 bekannte Schwachstellen (`npm audit --omit=dev`).

## Lizenz

MIT, siehe [LICENSE](LICENSE). Sicherheitslücken bitte gemäß [SECURITY.md](SECURITY.md) melden.
