# Plan: ICS Outlook Importer in ein eigenes Repository auslagern

> **Umgesetzt am 28.11.2026:** Repository
> [krid78/exchange-ics-importer](https://github.com/krid78/exchange-ics-importer),
> Version 0.1.0 (Pre-Release). Name abweichend vom Vorschlag `ics-outlook-importer`.
> Offen: Phase-C-Prüfungen mit echtem Outlook (Altprofil, Parallelstart, Abnahme).

Stand: 28.10.2026. Dieser Plan beschreibt die Auslagerung; er führt weder einen
Repository-Umzug noch eine Veröffentlichung aus.

## 1. Ausgangssituation

Der Importer ist fachlich bereits eine eigenständige Anwendung: Ein manuell
gestartetes Tk-Fenster übernimmt einen öffentlichen HTTPS-ICS-Feed in einen
explizit ausgewählten Kalender von klassischem Outlook. Vorschau, bestätigtes
Erstellen/Ändern/Löschen, Serien und Ausnahmen, Profile, Lauf-Sperren sowie
Runtime-Diagnose sind implementiert. Er benötigt weder zwei Outlook-Konten noch
die Tray-Schleife von Exchange Mirror.

Der untersuchte Stand liegt auf `codex/ics-outlook-importer` bei
`e735f5e5e074e7b71c30b2c8b5783243a55bd84f`. Der Arbeitsbaum war vor Erstellung
dieses Plans sauber. Der lokale `main` steht dagegen bei `9f9c0e5` mit den beiden
Features Installer/Build-Umgebung und DoNotSync/Secret. Der Importerzweig stammt
von der separaten Privacy-Linie `sync-filter-DoNotSync-and-Secret` (`8eca081`);
sein gemeinsamer Vorfahr mit `main` ist `3c7763e`. Deshalb darf nicht einfach der
gesamte Importerzweig als neues Projekt veröffentlicht werden: Dabei würden auch
Exchange-Mirror-Code und dessen Änderungshistorie mitgenommen.

Vorhanden sind zwölf Importer-Module, zwei Requirements-Dateien, ein eigener
Build und 21 automatische Testdateien plus Fixtures, Hilfsskripte und Protokolle.
Die Dokumentation verzeichnet 214 erfolgreiche Offline-Tests und einen gebauten
portablen Windows-Bundle. Diese Ergebnisse sind historische Nachweise vom
26.10.2026, keine erneute Validierung der noch ausstehenden Auslagerung.

Der alte MR-Entwurf und Teile der Testdokumentation nennen einen damals älteren
`main`-Stand. Diese Angaben dürfen nicht als aktueller Integrationsstatus
übernommen werden.

## 2. Ziel und Abgrenzung

Ein eigenständig klonbares, baubares und testbares Repository, vorgeschlagener
Name `ics-outlook-importer`, mit eigener README, Releases und Fehlerverwaltung.
Exchange Mirror bleibt ein separates Projekt. Der Importer wird nicht mehr als
umfangreicher Feature-MR in das Ursprungsprojekt eingebracht; dort genügt bei
Bedarf ein Hinweis auf das neue Projekt.

Für den ersten Umzug bleiben Modulnamen und Verzeichnisstruktur weitgehend
erhalten. Eine gleichzeitige Umstellung auf `src/`, Paketinstallation, neue
Modulnamen oder einen neuen Installer würde die Prüfung unnötig vergrößern und
sollte später separat erfolgen. Der bisherige portable `--onedir`-Build bleibt
zunächst das Lieferformat.

## 3. Betroffene Dateien

### Anwendung: vollständig übernehmen

| Datei | Aufgabe / notwendige Prüfung |
| --- | --- |
| `ics_importer.py` | Einstieg, `--profiles`, `--check-runtime`; Aufruf aus neuem Checkout prüfen |
| `ics_gui.py` | Oberfläche, Vorschau, Bestätigung, Fortschritt; Produktname und Hinweise prüfen |
| `ics_http.py` | HTTPS-Download, Grenzen und redigierte Fehler; unverändert übernehmen |
| `ics_source.py` | ICS-Parsing, Zeitzonen, Revisionen und Ausnahmen; unverändert übernehmen |
| `ics_recurrence.py` | Begrenzte Serienauflösung; unverändert übernehmen |
| `ics_model.py` | Datensätze und persistente Ereignisidentität; Encoding unverändert lassen |
| `ics_profiles.py` | JSON-Persistenz; Altprofil-Erkennung und künftigen Standardpfad festlegen |
| `ics_sync.py` | Reine Planung und Löschregeln; unverändert übernehmen |
| `ics_outlook.py` | COM-Adapter und Markierungen; Import von `sync_policy` auflösen |
| `ics_lock.py` | Betriebssystem-Sperren; Kompatibilität alter/neuer Instanzen beachten |
| `ics_run.py` | Koordinator, Bestätigungen, Konflikte und Abbruch; unverändert übernehmen |
| `ics_runtime.py` | Offline-Prüfung des fertigen Bundles; neue Pfade/Produktnamen prüfen |

### Build, Dokumentation und Tests

| Bestand | Vorgehen im neuen Repository |
| --- | --- |
| `requirements-importer.txt` | Als Runtime-Abhängigkeiten übernehmen; vorzugsweise zu `requirements.txt` umbenennen und Mirror-bezogenen Kommentar ersetzen |
| `requirements-importer-build.txt` | Vorzugsweise `requirements-build.txt`; enthaltenen `-r`-Verweis aktualisieren |
| `build-importer.bat` | Vorzugsweise `build.bat`; virtuelle Umgebung, Einstieg und PyInstaller-Ausgabe prüfen |
| Importer-Abschnitte aus `README.md` | Grundlage der eigenständigen README: Nutzung, Profile, Migration, Grenzen, Build und Diagnose |
| `docs/ics-importer.md` | Technische Referenz übernehmen; Links und Beschreibung als Teilprojekt aktualisieren |
| `docs/ics-importer-merge-request.md` | Nicht als aktuellen MR übernehmen; durch Projekt-/Migrationshinweis ersetzen oder ausdrücklich als historische Herkunft archivieren |
| `tests/ics_importer/test_*.py` | Alle 21 Dateien übernehmen; zunächst vorhandenen Pfad beibehalten |
| `tests/ics_importer/fixtures/minimal.ics`, `timetable.ics` | Synthetische Fixtures übernehmen |
| `tests/ics_importer/check_frozen_runtime.py` | Übernehmen; Distribution und `parents[2]` nach endgültigem Layout prüfen |
| `tests/ics_importer/outlook_acceptance.py` | Eigenständige COM-Abnahme und optionale Mirror-Integration trennen |
| `tests/ics_importer/{README,BUILD,ACCEPTANCE,RELEASE}.md` | Nachweise mit Datum/Quellcommit bewahren; aktuelle Befehle separat ergänzen, historische Ergebnisse nicht umdeuten |
| `LICENSE` | Vorhandene GPLv3-Lizenz mitnehmen; Herkunft und bestehende Urheberhinweise bewahren |
| `.gitignore` | Eigenständige Fassung für Python, venv, Build, Distribution, Profile und lokale Diagnose-/Abnahmedaten anlegen |

Nicht übernehmen: `mirror.py`, `tray.py`, `config.py`, Mirror-`build.bat`,
`installer.iss`, Mirror-Requirements und komplette Mirror-README. Auch
`sync_policy.py` wird nicht als Ganzes benötigt. Die vorhandenen
`.github/ISSUE_TEMPLATE`-Dateien nur nach Anpassung an das neue Projekt verwenden.

Nicht veröffentlichen: `.venv`, lokale Profile mit Feed-URLs/Tokens, heruntergeladene
echte Kalender, reale Kalender-/Mailbox-IDs, temporäre Abnahmezustände oder
generierte Build-Verzeichnisse. Generierte Distributionen gehören als geprüfte
Release-Assets bereitgestellt, nicht als Quellcode eingecheckt.

## 4. Notwendige Anpassungen

### 4.1 Verbleibende Code-Abhängigkeit entfernen

`ics_outlook.py` importiert ausschließlich `parse_categories` aus
`sync_policy.py`. Den kleinen Helfer mit derselben Semantik in ein
importereigenes Modul übernehmen oder lokal im Adapter definieren. Herkunft
dokumentieren und vollständige Kategorienamen, regionales Trennzeichen und
Leerwerte durch gezielte Regressionen sichern. Keine gemeinsame Bibliothek für
diesen einzelnen Helfer einführen. Danach darf die Anwendung keine Mirror-Datei
mehr importieren.

### 4.2 Profile, Identität und laufende Instanzen kompatibel halten

Aktuell liegen Profile unter
`%APPDATA%\Exchange Mirror\ics-importer\profiles.json`; Locks liegen unter
dem danebenliegenden `locks`-Verzeichnis. `--profiles` ändert den Profilpfad,
die Standard-Locks werden derzeit unabhängig davon vom Standardprofilpfad abgeleitet.

Empfehlung für die erste eigenständige Version: Den bisherigen Standardprofil-
und Lockpfad als dokumentierten Kompatibilitätspfad beibehalten. Ein neuer
Produktname allein rechtfertigt noch keine riskante Datenmigration. Damit bleiben
auch alte und neue Version bezüglich ihrer bestehenden Locks koordiniert.

Falls sofort ein neuer Pfad gewünscht ist, muss ein eigener Migrationsschritt
geplant werden: beide Programme beenden, Original sichern, JSON unverändert
übernehmen, Existenzkonflikte explizit behandeln und einen Rückweg dokumentieren.
Ein neuer Lockpfad allein würde parallele alte/neue Läufe erlauben; deshalb
gemeinsamen Lock-Namespace beibehalten oder Übergangs-Sperren definieren. Profile
nicht stillschweigend neu erzeugen oder zwei Dateien automatisch zusammenführen.

Unverändert zu erhalten sind:

- Profil-UUIDs, Ziel-Store-/Folder-IDs und bestehende bestätigte Exportabdeckung.
- Das v1-Encoding der Ereignisidentität samt Hash und ursprünglichem Serienslot.
- Outlook-Properties `IcsImportProfileId`, `IcsImportIdentity`,
  `IcsImportEventKey`, `IcsImportSchemaVersion` und deren Schema.
- Vorhandene Grenzen für Löschen, Ownership, Konflikte und Bestätigungen.

Der Repository-Wechsel darf keine neue Profilidentität und damit keine zweiten
Importe erzeugen. Legacy/unmarkierte Termine weiterhin nicht automatisch übernehmen.
Bei einer zusätzlich geänderten Feed-URL gelten die vorhandenen Regeln zum
Zurücksetzen der Exportabdeckung; der reine Umzug ist kein Feed-Wechsel.

### 4.3 Abnahmetests von Mirror entkoppeln

`outlook_acceptance.py` ruft derzeit echte `mirror.create_mirror`,
`mirror.update_mirror` und `mirror.delete_mirror` auf. Den eigenständigen
Importer-Abnahmelauf ohne diesen Import lauffähig machen. Mirror-Interoperabilität
als separaten optionalen Integrationstest mit explizitem Pfad zu einem zweiten
Checkout und dokumentierter Mirror-Version erhalten. Kein Nachladen von Mirror
beim normalen Testlauf. Bestehende synthetische Isolationstests beibehalten.

Bei Pfadänderungen außerdem `parents[2]` in den Hilfsskripten und die
Subprozess-Arbeitsverzeichnisse in `test_lock.py` anpassen. Reale COM-Tests bleiben
explizit gestartete Tests in einem isolierten Kalender mit überprüfter Bereinigung.

### 4.4 Eigenständige Lieferung und Dokumentation

Requirements, Befehle, relative Links, GUI-Titel, Repository-/Support-Links und
Ausgabepfade konsistent benennen. Die erste Version kann weiterhin
`dist/ics-importer/ics-importer.exe` erzeugen. Als Release ein ZIP des gesamten
Ordners inklusive `_internal` und eine SHA-256-Prüfsumme liefern; die EXE allein
ist bei diesem Build nicht vollständig.

Eigene Versionierung und Changelog einführen. Herkunftsnotiz mit Quellrepository,
Quellzweig und festem Exportcommit hinzufügen. In README und Release Notes klar
zwischen lokal gespeichertem `Busy=2` und nachgewiesener serverseitiger
Exchange-Free/Busy-Veröffentlichung unterscheiden.

## 5. Durchführung in überprüfbaren Phasen

### Phase A — Stand einfrieren und Herkunft festhalten

1. Quellcommit für den Umzug festlegen; Ausgangspunkt dieses Plans ist `e735f5e`.
2. Dateimanifest und vorhandene Abnahmen sichern. Relevanten Diff gegen `8eca081`
   prüfen; zusätzlich verifizieren, dass kein Mirror-Runtime-Code benötigt wird.
3. Änderungen während der Übergangszeit nur auf einer festgelegten Entwicklungslinie
   annehmen; noch nicht übernommene Fixes in einer kurzen Übergangsliste erfassen.
4. Repository-Name, Besitzer, Sichtbarkeit und Historienstrategie entscheiden.

### Phase B — Repository lokal aufbauen

Empfohlener einfacher Weg: selektiver Export der oben genannten Dateien aus dem
festen Commit, eigener Initialcommit mit Herkunftshinweis, danach getrennte
Commits für Entkopplung, Dokumentation und Migrationstests. So gelangen weder
Mirror-Dateien noch dessen Privacy-/Installer-Featurehistorie in das neue Projekt.

Alternative bei gewünschter Git-Historie: in einem wegwerfbaren separaten Klon
die Historie pfadbasiert filtern und die importerbezogenen README-Anteile
gezielt rekonstruieren. Nicht im bestehenden Arbeitsrepository umschreiben.
Den bisherigen Wechsel zwischen Feature- und Testcommits nach Möglichkeit
bewahren. Gefilterte Commit-IDs ändern sich; Zuordnung zum Ursprungsstand festhalten.
Auch die gefilterte Historie auf private Feed-Daten prüfen.

Anschließend Helfer und Abnahmetest entkoppeln, Build-/Requirements-Namen und
Dokumentation aktualisieren. Zunächst Struktur und Verhalten erhalten.

### Phase C — Eigenständigkeit und Bestandsdaten prüfen

1. Frischer Checkout in einem separaten Verzeichnis ohne Zugriff auf Mirror-Module;
   neue virtuelle Umgebung ausschließlich aus den neuen Requirements aufbauen.
2. Komplette Offline-Suite ausführen; Vergleichsbasis sind die dokumentierten
   214 Tests. Abweichende Testanzahlen durch neue/getrennte Tests erklären.
3. Gezielt prüfen: altes Profil wird mit derselben UUID geladen; vorhandener
   markierter Termin wird beim Wiederholungslauf nicht erneut angelegt; Update
   erhält dessen Identität; Abdeckung und Ownership bleiben unverändert.
4. Parallelstart alter/neuer Version für dasselbe Profil/Ziel prüfen: der zweite
   Lauf muss durch die gemeinsame Sperre blockiert werden.
5. Build aus neuer Umgebung, `pip check`, Linkprüfung und Scan auf alte Imports,
   geheime Daten und unbeabsichtigte Mirror-Dateien durchführen.
6. Frozen-Runtime-Prüfung aus kopiertem Ordner mit Leerzeichen und fremdem
   Arbeitsverzeichnis durchführen; GUI muss ohne automatischen Import starten.
7. Opt-in Outlook-Abnahme für Create, unveränderten Wiederholungslauf, stabiles
   Update, bestätigtes Löschen, Konflikte und Prozessabbruch wiederholen.

### Phase D — Publizieren und bisheriges Projekt bereinigen

1. Neues Remote-Repository anlegen, geprüfte Quellen pushen und ein eigenes
   Vorab-Release mit ZIP, Prüfsumme, Versions-/Quellcommit und bekannten Grenzen
   vorbereiten. Erst nach Prüfung öffentlich publizieren.
2. Sobald das neue Repository erreichbar ist, die bisherige Importer-MR-Planung
   durch einen Verweis auf das eigenständige Projekt ersetzen. Falls bereits ein
   externer MR existiert, diesen mit Umzugshinweis schließen; aktuell keine solche
   Remote-Veröffentlichung aus den lokalen Unterlagen ableiten.
3. Der lokale `main` enthält den Importer derzeit nicht. Deshalb dort keinen
   künstlichen Lösch-MR erzeugen. Bei Bedarf nur einen README-Verweis ergänzen.
   Falls er später doch integriert wurde, ausschließlich Importer-Dateien und
   Importer-Dokumentationsabschnitte in einem separaten Cleanup entfernen.
4. Den alten Importerzweig bis zur erfolgreichen Übernahme und Migration als
   Rückfallstand bewahren; danach Entwicklung dort einstellen. Neue Issues und
   Fixes ausschließlich im neuen Repository pflegen.

## 6. Offene Entscheidungen und Prüfungen

| Punkt | Vorschlag / noch zu klären |
| --- | --- |
| Name und Besitzer | `ics-outlook-importer`; GitHub-Konto/Organisation und Sichtbarkeit festlegen |
| Historie | Selektiver Export mit Herkunftsnotiz empfohlen; vollständige gefilterte Historie bei Bedarf |
| Produkt-/Dateinamen | Repository eigenständig benennen; bestehende Modul- und EXE-Namen zunächst erhalten |
| Profilpfad | Zunächst bisherigen Pfad erhalten; neuen Pfad erst mit geprüfter Migration einführen |
| Lock-Kompatibilität | Gemeinsamer Namespace mit alter Version ist Voraussetzung für sicheren Parallelstart |
| Erste Version | Eigene Vorab-Version festlegen; nicht unbesehen Mirror-Versionierung fortsetzen |
| Distribution | Zunächst portables ZIP; eigener Installer und Codesignatur sind separate Entscheidungen |
| Python-Unterstützung | Mindestversion aus tatsächlich genutzten APIs und Abhängigkeiten ableiten und testen; bisher belegt ist Python 3.12 unter Windows |
| CI | Windows-Job für Offline-Suite und Bundle-Prüfung planen; keine produktiven Kalender oder Feed-Tokens in CI |
| Mirror-Integration | Separater optionaler Test mit festem Mirror-Stand oder nur dokumentierter manueller Interoperabilitätstest |
| Lizenz/Herkunft | Bestehende GPLv3 und Urheberhinweise mitnehmen; Beitragsherkunft vollständig dokumentieren |
| Noch offene Produktabnahme | Exchange-Free/Busy aus Sicht eines zweiten Kontos, Outlook-Neustart, vollständiger gleichzeitiger Mirror-Betrieb und separater Windows-Rechner ohne Python |

## 7. Abschlusskriterien und Rückfallweg

Die Auslagerung ist abgeschlossen, wenn ein frischer Checkout allein lauffähig
ist, kein Import von Mirror-Modulen mehr besteht, Build und Tests erfolgreich
sind, bestehende Profile/Markierungen ohne Dubletten weiterverwendet werden und
der Release-Download alle Runtime-Dateien enthält. Herkunft, verbleibende
Abnahmelücken und Umzugshinweis müssen veröffentlicht sein.

Bis dahin bleibt der Quellzweig erhalten. Beim Rückfall neue Anwendung beenden
und die alte Distribution mit unveränderten Profilen verwenden. Bei bewusst
verschobenen Profilen zunächst aus der gesicherten Datei wiederherstellen und
nie beide Varianten gleichzeitig laufen lassen. Ein Rückwechsel der Anwendung
nimmt bereits bestätigte Kalenderänderungen nicht automatisch zurück; dafür
gelten die vorhandenen Wiederherstellungs- und Löschregeln.
