# PublisherRescue / PUB-Rettung

**Lokale Windows-Rettung für Microsoft Publisher-Dateien (`.pub`)**: Konvertiert stapelweise nach PDF und optional nach ODG, ohne dass Microsoft Publisher funktionieren muss. Die eigentliche Konvertierung übernimmt die lokal installierte **LibreOffice**-Engine.

**Status (20.11.2026):** Entwicklungsstand. Die grafische Oberfläche kommt aus dem bestehenden PUB-Rettung-1.0-Prototyp; GUI und CLI benutzen dieselbe PowerShell-Konvertierungsfunktion. Keine Publisher-Rettung wird ohne Sichtprüfung der Ergebnisse als originalgetreu garantiert. Keine MSIX-/Store-/EXE-Veröffentlichung.

## Deutsch

### Start

1. LibreOffice installieren: https://de.libreoffice.org/download/download/
2. Das Projekt als Ordner herunterladen oder den OneDrive-Spiegel öffnen.
3. `Start-PUB-Rettung.cmd` doppelklicken, um die **grafische Oberfläche** zu starten.
4. Quellordner und einen **anderen** Zielordner wählen, optional ODG aktivieren und starten.
5. PDFs gegen die Publisher-Originale prüfen. Originale behalten.

**Voraussetzungen:** Windows 10/11, Windows PowerShell 5.1 (vorinstalliert), LibreOffice. **Python wird nicht benötigt.** Alle Dateien bleiben lokal; kein Cloud-Upload. Die Ausgabe wird nicht überschrieben, der Bericht liegt als CSV im Zielordner. Für OneDrive-Quelldateien: sicherstellen, dass sie vollständig lokal verfügbar sind.

### Automatisierte / LLM-Bedienung (CLI)

```powershell
powershell.exe -NoProfile -File .\Convert-Publisher.ps1 `
  -Source 'C:\Dokumente\Publisher' `
  -Destination 'C:\Dokumente\Publisher-gerettet' `
  -Recursive -Odg
```

Auch eine einzelne `.pub`-Datei kann als `-Source` übergeben werden. `-LibreOffice` gibt bei Bedarf den Pfad zu `soffice.com` an. `-TimeoutSeconds` steuert das Zeitlimit pro Export (Standard: 240). Exitcodes: `0` Erfolg oder schon vorhandene valide Ausgabe, `1` Dokument-/Exportfehler, `2` Aufruf-/Systemfehler, `3` keine Publisher-Dateien. Für jede Datei steht das Ergebnis im CSV-Protokoll. Der LLM-Einstieg ist unter [SKILL.md](SKILL.md) und [llms.txt](llms.txt) dokumentiert.

**Eingabeprüfung:** Eine CFB/OLE2-Dateisignatur wird vor dem Export geprüft, damit umbenannte Textdateien nicht fälschlich als erfolgreich gerettet erscheinen. Der Header ist nur eine notwendige Bedingung für die üblichen Publisher-Formate, kein Beweis für ein intaktes Publisher-Dokument. Publisher 1.0 ist nicht abgedeckt.

**Grenzen:** LibreOffice unterstützt nicht jeden Publisher-Jahrgang/alle Speziallayouts. Schriften, Textumbruch, Bilder, Ebenen und Seitenzahl können abweichen. ODG ist ein Bearbeitungsversuch, kein verlustfreies PUB-Migrationsformat. Die GUI ist noch nicht mit einem Referenzkorpus unterschiedlicher Publisher-Versionen abgenommen. Ein originalgetreues Rendering kann dieses Werkzeug nicht beweisen.

### Projektdateien

| Datei | Funktion |
|---|---|
| `Start-PUB-Rettung.cmd` | Start der Windows-GUI |
| `PUB-Rettung.ps1` | GUI (Windows Forms) |
| `PubRettung.Core.ps1` | Gemeinsamer LibreOffice-Export, PDF-Kopf-Prüfung |
| `Convert-Publisher.ps1` | Stapelverarbeitung über CLI |
| `tests/` | Syntax-/Vertragstests ohne Publisher-Installation |
| `ANLEITUNG.txt` | Endanwender-Anleitung |

Datenschutz: kein Netzwerkversand durch dieses Programm. LibreOffice wird lokal aufgerufen. Es werden temporäre Arbeitsprofile und ein CSV-Bericht erzeugt; das Programm löscht seine temporären Ordner am Ende und **niemals** die `.pub`-Originale. Vor dem produktiven Einsatz an Kopien einzelner Dokumente prüfen.

## English

**PublisherRescue** is a Windows-only, local batch conversion tool for Microsoft Publisher `.pub` documents to PDF and optionally editable LibreOffice Draw (`.odg`) files. It uses an installed LibreOffice binary, **not Microsoft Publisher**. Neither Python nor a cloud service is required.

Install LibreOffice, then double-click `Start-PUB-Rettung.cmd` for the graphical interface. To automate, run `powershell.exe -NoProfile -File .\Convert-Publisher.ps1 -Source 'C:\Input' -Destination 'C:\Output' -Recursive -Odg`. Existing output files and original `.pub` files are never overwritten. A semicolon-delimited CSV log documents results.

**Important:** visual fidelity is **not guaranteed** for all Publisher files, especially newer or complex documents. Open and compare every important PDF. Keep the original `.pub` files. The tool is in development and has **not** been published as a verified binary or Store package. See [SKILL.md](SKILL.md) and [llms.txt](llms.txt) for safe agent usage.

## References / Quellen

- Microsoft Publisher retirement: https://support.microsoft.com/de-de/publisher/microsoft-publisher-will-no-longer-be-supported-after-october-2026
- LibreOffice publisher import: https://blog.documentfoundation.org/blog/2026/10/14/libreoffice-come-to-the-rescue-of-microsoft-publisher-users/
- LibreOffice command-line parameters: https://help.libreoffice.org/latest/de/text/shared/guide/start_parameters.html

License: [MIT](LICENSE). Contributions: [CONTRIBUTING.md](CONTRIBUTING.md). Security: [SECURITY.md](SECURITY.md).
