# Testprotokoll: Wiederholter Sync und Autostart (v1.1.0-beta.2)

Diese Beta behebt zwei gemeldete Probleme:

1. **„Der erste manuelle Sync klappt, der zweite bricht ab.“**
   Ein Linksklick auf das Tray-Icon schaltete die automatische Synchronisierung bisher ein
   und beim zweiten Klick wieder **aus**. Überlappende Syncs konnten außerdem doppelte
   Kopien erzeugen.
2. **Autostart nach einer Neuinstallation.** Die App startete bei der Windows-Anmeldung,
   synchronisierte aber erst, nachdem jemand „Start Sync“ geklickt hatte.

Bitte die Schritte der Reihe nach durchgehen und bei jedem Schritt **OK** oder **Abweichung**
notieren. Bei einer Abweichung bitte die Logdatei beilegen.

## Voraussetzungen

- Windows 10/11 (x64), **klassisches** Outlook mit zwei verbundenen Konten. Das „neue Outlook“
  (olk.exe) hat keine COM-Schnittstelle und wird nicht unterstützt.
- Am besten zuerst mit **Dry Run** testen: Settings → General → „Dry Run Mode“. Dann ändert die
  App nichts an den Kalendern, sondern schreibt nur ins Log, was sie tun würde.
- Für einen echten Test ohne Dry Run: zwei bis drei Testtermine in Konto A in den nächsten
  Tagen anlegen.
- Log: `%APPDATA%\Exchange Mirror\mirror.log`. Öffnen über Settings → Advanced → **Open Log**.
- Installer: `exchange-mirror-v1.1.0-beta.2-win-amd64-setup.exe` aus dem GitHub-Release.
  Optional die Prüfsumme mit `SHA256SUMS.txt` vergleichen:

  ```powershell
  Get-FileHash .\exchange-mirror-v1.1.0-beta.2-win-amd64-setup.exe -Algorithm SHA256
  ```

Bei einer bestehenden Installation: Exchange Mirror zuerst über das Tray-Menü → **Exit**
beenden. Die Einstellungen in `%APPDATA%\Exchange Mirror` bleiben bei einem Update erhalten.

## A. Installation und Autostart

| # | Schritt | Erwartet |
|---|---|---|
| A1 | Installer starten, **Install for me only** wählen, Aufgabe „Start Exchange Mirror on Windows login“ angehakt lassen, „Launch Exchange Mirror now“ abwählen. | Installation ohne Administratorrechte. |
| A2 | Prüfen, ob der Autostart-Eintrag existiert: `reg query HKCU\Software\Microsoft\Windows\CurrentVersion\Run /v ExchangeMirror` | Eintrag vorhanden, zeigt auf `...\Programs\Exchange Mirror\mirror.exe`. |
| A3 | Outlook schließen. Von Windows abmelden und wieder anmelden. | Das blaue Tray-Icon erscheint (ggf. im Überlauf-Bereich der Taskleiste). |
| A4 | Ein bis zwei Minuten warten, dann das Log öffnen. | `Sync started.`, danach `Cannot reach Outlook ...` oder `Need at least 2 accounts`, gefolgt von `Outlook not ready; retrying in 60 s.` Die App beendet sich nicht. |
| A5 | Outlook starten und warten, bis beide Konten geladen sind. Spätestens nach dem nächsten Wiederholversuch das Log ansehen. | `Syncing between: ... <-> ...` und `Sync complete at ...`. Wiederholversuche nach 1, 2 und danach alle 5 Minuten. |
| A6 | Rechtsklick auf das Tray-Icon. | Menü: **Sync Now**, **Stop Automatic Sync**, Settings..., About..., Exit. |
| A7 | Erneut ab- und anmelden, diesmal mit **bereits laufendem** Outlook (z. B. Outlook im Autostart). | Erster Sync innerhalb weniger Sekunden nach dem Login. |
| A8 | Bei laufender App im Startmenü **Exchange Mirror** starten. | Hinweis „Exchange Mirror is already running“; es gibt nur **ein** Icon und einen `mirror.exe`-Prozess (`tasklist /fi "imagename eq mirror.exe"`). |
| A9 | Startmenü → Exchange Mirror → **Edit Configuration**. | Notepad öffnet `%APPDATA%\Exchange Mirror\config.py`. Diese Datei enthält `AUTO_START_SYNC = True`. |
| A10 | Settings → General: „Start Exchange Mirror when Windows starts“ abwählen und speichern, A2 wiederholen. Danach wieder anhaken und speichern. | Eintrag verschwindet und ist danach wieder vorhanden. |
| A11 | Settings → General: „Start automatic sync when Exchange Mirror starts“ abwählen, speichern, App über **Exit** beenden und neu starten. | Kein automatischer Sync; Menü zeigt **Start Automatic Sync**. Danach Häkchen wieder setzen. |

## B. Wiederholter Sync (gemeldetes Problem)

| # | Schritt | Erwartet |
|---|---|---|
| B1 | Linksklick auf das Tray-Icon. | Log: `Syncing between ...`, danach `Sync complete at ...`. |
| B2 | Nach dem Ende von B1 noch einmal links klicken. | Ein **zweiter vollständiger** Sync mit `Sync complete`. **Kein** `Sync stopping...`. Das Menü zeigt weiterhin **Stop Automatic Sync**. |
| B3 | Zweimal schnell hintereinander links klicken (während ein Sync läuft). | Ein Sync läuft, für den zweiten Klick steht `A sync is already running; request skipped.` im Log. |
| B4 | Settings → Advanced → **Sync Now**. | Das Logfeld im Dialog füllt sich während des Syncs. Am Ende steht „Sync complete.“ (bzw. „already running“, „failed“). |
| B5 | Sofort noch einmal **Sync Now** (während B4 läuft). | „A sync is already running; request skipped.“ |
| B6 | Rechtsklick → **Stop Automatic Sync**, dann sofort **Start Automatic Sync** (während ein Sync läuft). | Kein Fehler. Danach läuft genau ein Sync pro Intervall (im Log nur ein `Syncing between` je Intervall). |
| B7 | Nur ohne Dry Run: Im Zielkalender nach dem Präfix `[Mirror]` bzw. der Kategorie `Mirrored` filtern. | Jeder Quelltermin hat **genau eine** Kopie, auch nach B2–B6. |
| B8 | Einen Quelltermin ändern (Titel oder Ort), dann links klicken. | Log: `Updated mirror: ...`; die Kopie ist aktualisiert. |
| B9 | Einen Quelltermin löschen, dann links klicken. | Log: `Deleted mirror: ...`; die Kopie ist entfernt. |

## C. Deinstallation

| # | Schritt | Erwartet |
|---|---|---|
| C1 | App über **Exit** beenden und über „Apps & Features“ deinstallieren. | Der Run-Eintrag aus A2 ist entfernt, auch wenn er zuletzt über Settings gesetzt wurde. `%APPDATA%\Exchange Mirror` mit Log und Config bleibt erhalten. |

## Rückmeldung

Bitte zurückmelden:

- Windows-Version, Outlook-Version (Datei → Office-Konto) und die Kontotypen (Exchange, Microsoft 365, IMAP ...).
- Die Liste A1–C1 mit OK oder Abweichung.
- Bei Abweichungen: `mirror.log`. Das Log enthält Kontonamen und bei normalen Terminen auch
  Betreffzeilen. Bitte vor dem Weitergeben prüfen und ggf. schwärzen.
