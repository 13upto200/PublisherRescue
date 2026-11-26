# Produkt-Skill: PublisherRescue / PUB-Rettung

Version: 2.0.0 (2026-11-26). Windows 10/11, Python 3.10+ (bzw. eigenständige `PUB-Rettung.exe` im Komplettpaket) + LibreOffice (portabel unter `runtime/libreoffice/` oder System-Installation). PowerShell-5.1-Fallback (`Convert-Publisher.ps1`) weiterhin enthalten.

## Aufgabe

Lokal vorhandene Microsoft-Publisher-Dateien (`.pub`) über beliebig viele Verzeichnisse rekursiv nach bearbeitbarem **Word (`.docx`)**, **PDF (`.pdf`)** und optional **LibreOffice Draw (`.odg`)** konvertieren — standardmäßig **In-Place direkt im selben Ordner neben der Mutterdatei**, ohne Microsoft Publisher und ohne Cloud-Upload.

Menschen nutzen die PySide6-Desktop-Oberfläche (`START.bat` / `python -m pub_rescue`); KI-Agenten und Automationen rufen denselben Exportkern deterministisch über `python -m pub_rescue scan ... --json` auf.

## Sicherheitsregeln für Assistenz

- **Originaldateien sind unantastbar:** `.pub`-Mutterdateien werden niemals verändert, verschoben oder gelöscht.
- **Überschreibschutz beachten:** Standardmäßig (`--overwrite` nicht gesetzt) werden bereits vorhandene `.docx`/`.pdf`/`.odg`-Zieldateien übersprungen (`skipped_existing`). `--overwrite` nur auf ausdrücklichen Benutzerwunsch setzen.
- **Cloud-Only-Platzhalter prüfen:** Dateien mit Windows-Attributen `FILE_ATTRIBUTE_OFFLINE`, `RECALL_ON_OPEN` oder `RECALL_ON_DATA_ACCESS` werden ohne Dateiöffnung als `cloud_only` gemeldet, um ungewollte OneDrive-Downloads/Hänger zu verhindern.
- **Kein Cloud-Versand:** Alle Dokumente ausschließlich lokal verarbeiten.
- **Format-Gate & Sichtkontrolle:** Dateien ohne 8-Byte-OLE2-Signatur (`D0 CF 11 E0 A1 B1 1A E1`) werden als `invalid_signature` abgewiesen. Da LibreOffice komplexe Publisher-Layouts abweichend rendern kann, wichtige Ergebnisse visuell gegen das Original prüfen lassen.

## Maschineller Aufruf (Python Dual-Use CLI — empfohlen)

```powershell
# 1. LibreOffice-Status prüfen (4-Stufen-Erkennung: Portable -> System -> Installer -> Manuell)
python -m pub_rescue detect-lo --json

# 2. Mehrere Ordner rekursiv scannen & In-Place nach .docx + .pdf konvertieren (mit JSON-Readback)
python -m pub_rescue scan "D:\Projekte\Flyer" "D:\Archiv\Broschueren" --formats docx,pdf --in-place --json

# 3. Separater Zielordner (Ordnerstruktur beibehalten) + CSV/JSON-Berichtsdateien
python -m pub_rescue scan "D:\Projekte\Flyer" --destination "D:\Projekte\Gerettet" --formats docx,pdf,odg --report-csv protokoll.csv --report-json bericht.json --json
```

Im ausgelieferten Komplettpaket (`PUB-Rettung-Windows-Complete`) sind dieselben Befehle ohne Python synchron über `START-PUB-RETTUNG.bat scan ... --json` (bzw. `Start-PUB-Rettung.cmd scan ... --json`) oder direkt über die Konsolen-Binärdatei `app\PUB-Rettung\PUB-Rettung-CLI.exe scan ... --json` (`console=True`, echte `stdout`-Ausgabe und unverfälschter Exitcode; `PUB-Rettung.exe` mit `console=False` dient dem fensterlosen GUI-Start) aufrufbar.

## Kompatibler PowerShell-Fallback (PDF/ODG in separaten Zielordner)

```powershell
powershell.exe -NoProfile -File .\Convert-Publisher.ps1 -Source 'D:\Eingang' -Destination 'D:\Gerettet' -Recursive -Odg
```

## Deterministische Exitcodes & Readback (`publisherrescue-report-v2`)

- `0` — Alle gefundenen Dateien erfolgreich konvertiert (`ok`) oder regulär übersprungen (`skipped_existing`).
- `1` — Mindestens eine Datei mit Fehler (`error`), ungültiger Signatur (`invalid_signature`) oder OneDrive-Offline-Status (`cloud_only`).
- `2` — Konfigurations- oder Systemfehler (z. B. kein LibreOffice gefunden, ungültige Parameter).
- `3` — Keine `.pub`-Dateien in den übergebenen Quellpfaden gefunden.
- `130` — Durch Benutzer abgebrochen (`cancelled`).

Der `--json`-Readback enthält `summary` (`total_files`, `converted`, `skipped_existing`, `cloud_only`, `errors`, `exit_code`) sowie für jede Quelldatei `results[].outputs.{docx,pdf,odg}` mit Zielpfad, Engine (`libreoffice-writer-pdf-import`, `pdf2docx`, `libreoffice-draw`) und Statusmeldung.
