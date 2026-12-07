<p align="center">
  <img src="assets/banner.png" width="100%" alt="PublisherRescue banner: rescuing legacy Publisher files into clean PDF and Word documents">
</p>

# PublisherRescue / PUB-Rettung 2.0

**Lokale Windows-Rettung für Microsoft-Publisher-Dateien (`.pub`) nach Word (`.docx`), PDF und ODG** — stapelweise über beliebig viele Ordner, direkt neben der Originaldatei (*In-Place*) und komplett ohne Microsoft Publisher oder Cloud-Upload.

## Highlights in Version 2.0

- **In-Place-Mehrordner-Konvertierung (Standard):** Beliebig viele Ordner per Dialog oder Drag & Drop zur Scan-Liste hinzufügen, auf **„Starten“** klicken — alle Unterordner werden rekursiv nach `*.pub` durchsucht und die konvertierten **`.docx`- und `.pdf`-Dateien direkt neben jeder Mutterdatei** abgelegt.
- **100 % Sicherheitsgarantie:** Original-`.pub`-Dateien werden niemals verändert, verschoben oder gelöscht. Bereits vorhandene `.docx`/`.pdf`-Dateien werden standardmäßig übersprungen (Überschreiben nur auf ausdrücklichen Wunsch per Checkbox). OneDrive-Cloud-Only-Platzhalter werden erkannt, ohne sie unbeabsichtigt zu hydrieren.
- **Zweistufige Word-DOCX- & PDF-Engine:** LibreOffice öffnet `.pub`-Dateien über `libmspub` in Draw, erzeugt eine Layout-PDF (`draw_pdf_Export`) und überführt diese automatisch in ein bearbeitbares Word-Dokument (`.docx` via `writer_pdf_import` -> `Office Open XML Text`, optional bevorzugt über `pdf2docx`, falls installiert).
- **Aufgeräumte PySide6-Desktop-GUI + Dual-Use-CLI (`P-022`):** Ruhige, barrierefreie Oberfläche (Deutsch/Englisch) nach dem Vorbild von `PDFtoPDFocr` sowie identischer Python-CLI-Zugang (`python -m pub_rescue scan ... --json`) und PowerShell-Fallback (`PUB-Rettung.ps1` / `Convert-Publisher.ps1`).
- **4-stufige LibreOffice-Erkennung & Komplettpaket-Builder:** Erkennt vollautomatisch (1) eine **portable ordnerbasierte LibreOffice-Laufzeit** direkt im Anwendungsordner (`runtime/libreoffice/` oder `LibreOfficePortable/`), (2) die System-Installation, (3) einen mitgelieferten Offline-Installer (`installer/*.msi` mit 1-Klick-Button in der GUI) oder (4) eine manuell gewählte `soffice.com`.

---

## Deutsch

### Schnellstart (Endanwender)

1. **Komplettpaket (`PUB-Rettung-Windows-Complete`):** Ordner entpacken und `START-PUB-RETTUNG.bat` (bzw. `START.bat`) doppelklicken. Weder Python noch eine separate LibreOffice-Installation sind erforderlich, wenn `runtime\libreoffice\` im Paket enthalten ist.
2. **Quell-Repository:** `START.bat` oder `Start-PUB-Rettung.cmd` doppelklicken (startet die PySide6-GUI oder fällt ohne Python automatisch auf die integrierte PowerShell-Oberfläche zurück).
3. Beliebig viele Ordner per **„+ Ordner hinzufügen“** oder Drag & Drop in die Liste legen.
4. Standardeinstellung prüfen (**Word `.docx` + PDF `.pdf`**, **Neben der Originaldatei ablegen (In-Place)**) und **„Starten“** anklicken.
5. Erzeugte `.docx`- und `.pdf`-Dateien visuell gegen wichtige Originale prüfen; `.pub`-Originale aufbewahren.

### Automatisierte / LLM-Bedienung (CLI)

```powershell
# Mehrere Ordner rekursiv scannen und .docx + .pdf direkt neben jeder .pub-Datei erzeugen:
python -m pub_rescue scan "C:\Projekte\Flyer" "C:\Archiv\Vereinshefte" --formats docx,pdf --in-place --json

# Separater Zielordner mit CSV- und JSON-Bericht:
python -m pub_rescue scan "C:\Projekte\Flyer" --destination "C:\Projekte\Gerettet" --formats docx,pdf,odg --report-csv bericht.csv --report-json bericht.json

# 4-stufige LibreOffice-Erkennung prüfen:
python -m pub_rescue detect-lo --json
```

**Exitcodes:** `0` Erfolg (oder Ausgaben existierten bereits), `1` mindestens ein Datei-/Signaturfehler oder Cloud-Only-Platzhalter, `2` Konfigurations-/Systemfehler (z. B. LibreOffice fehlt), `3` keine `.pub`-Dateien gefunden, `130` Benutzerabbruch. Vollständige Agenten-Dokumentation: [SKILL.md](SKILL.md) und [llms.txt](llms.txt) (Kompatibilitätszeiger: [llm.txt](llm.txt)).

Der bisherige PowerShell-CLI-Weg bleibt für reine Windows-Bordmittel-Umgebungen weiterhin kompatibel:
```powershell
powershell.exe -NoProfile -File .\Convert-Publisher.ps1 -Source 'C:\Dokumente\Publisher' -Destination 'C:\Dokumente\Publisher-gerettet' -Recursive -Odg
```

### Windows-Komplettpaket mit portablem LibreOffice & Offline-Installer bauen

Mit `scripts/build_windows_bundle.py` (bzw. `scripts\build_windows_bundle.bat`) entsteht ein sofort auslieferbares Komplettpaket inklusive kompilierter `PUB-Rettung.exe`, portabler ordnerbasierter LibreOffice-Kopie (`runtime\libreoffice\program\soffice.com` mit eigenem `Data\settings`-Profil) und optionalem offiziellen Offline-MSI-Installer (`installer\`):

```powershell
python scripts/build_windows_bundle.py `
  --output-dir "C:\Builds\PUB-Rettung-Windows-Complete" `
  --bundle-local-libreoffice `
  --download-installer `
  --zip
```

> **Hinweis für Git:** Große Laufzeitdateien (`dist/`, `build/`, `runtime/`, `installer/*.msi`, `installer/*.paf.exe`) sind per `.gitignore` ausgeschlossen und werden niemals ins Git-Repository committet.

### Wichtige fachliche Grenzen

- **Eingabeprüfung:** Vor jeder Konvertierung wird die 8-Byte-CFB/OLE2-Dateisignatur geprüft, damit umbenannte Textdateien nicht fälschlich als gerettet gelten. Publisher 1.0 (vor OLE2) wird nicht unterstützt.
- **Layout-Treue:** LibreOffice (`libmspub`) unterstützt primär Publisher 98–2010; neuere Jahrgänge und komplexe Mehrspalten-/Schriftlayouts können bei Umbruch, Schriften, Ebenen oder Rahmen abweichen. `.docx` entsteht über PDF-Import in Textrahmen und eignet sich zum Weiterbearbeiten von Texten, ersetzt aber keine manuelle Sichtkontrolle.

---

## English

**PublisherRescue / PUB-Rettung 2.0** is a local-first Windows batch rescue utility for Microsoft Publisher (`.pub`) files. Add any number of folders via Drag & Drop, click **Start**, and PublisherRescue recursively scans every subfolder to create editable **Word (`.docx`)** and archival **PDF (`.pdf`)** files **in-place right next to each source `.pub` file** (or optionally in a separate output tree).

- **Zero cloud uploads & strict file safety:** Original `.pub` files are never altered or deleted; existing outputs are skipped unless overwrite is explicitly enabled; unhydrated OneDrive cloud placeholders are flagged safely without triggering unexpected downloads.
- **4-stage LibreOffice auto-detection:** Automatically prefers a bundled folder-based portable LibreOffice (`runtime/libreoffice/program/soffice.com`) over a system installation, offers a 1-click install button when an offline `.msi` installer is placed in `installer/`, and allows manual `soffice.com` selection.
- **Dual-Use ready:** Ships a calm PySide6 desktop GUI (`START.bat`) alongside a deterministic JSON CLI (`python -m pub_rescue scan ... --json`), [SKILL.md](SKILL.md), and [llms.txt](llms.txt).

---

## Mit deinem LLM installieren / Install with your LLM

Kopiere diesen Prompt in deinen KI-Assistenten (Claude Code, Codex, Antigravity, Cursor u. a.) / Copy this prompt into your AI coding assistant:

```text
Installiere und prüfe PublisherRescue lokal aus https://github.com/13upto200/PublisherRescue:
1. Klone das Repository in einen lokalen Arbeitsordner und lies zuerst llms.txt sowie SKILL.md.
2. Lege eine isolierte Python-Umgebung (.venv) an und installiere das Paket mit `python -m pip install -e .`.
3. Prüfe die 4-stufige LibreOffice-Erkennung mit `python -m pub_rescue detect-lo --json` (ohne Beispieldateien zu verändern).
4. Starte die GUI über `START.bat` (oder führe auf Wunsch einen Testlauf mit `--dry-run` / Kopien in einem separaten Zielordner durch).
Original-.pub-Dateien niemals verändern, verschieben oder löschen.
```

---

## Projektdateien / Project Structure

| Datei / Ordner | Funktion |
|---|---|
| `START.bat` / `Start-PUB-Rettung.cmd` | Reiner ASCII-Starter (startet Bundle-EXE -> PySide6-GUI -> PowerShell-Fallback) |
| `pub_rescue/` | Gemeinsamer Python-Kern (`core.py`, `libreoffice.py`), PySide6-GUI (`gui.py`) & CLI (`cli.py`) |
| `scripts/build_windows_bundle.py` | Erzeugt das Komplettpaket inkl. PyInstaller-EXE, portablem LibreOffice & Offline-Installer |
| `PUB-Rettung.ps1` / `PubRettung.Core.ps1` / `Convert-Publisher.ps1` | Kompatible Windows-PowerShell-5.1-Schnittstelle |
| `SKILL.md` / `llms.txt` / `llm.txt` | Produkt-Skill & maschinenlesbarer Einstieg für KI-Agenten (`P-022`) |
| `THIRD_PARTY_LICENSES.txt` / `NOTICE` | Lizenzhinweise für PySide6 (`LGPL-3.0`) und gebündeltes LibreOffice (`MPL-2.0` / `LGPL-3.0+`) |
| `tests/` | Automatisierte `pytest`-Suite (inkl. Headless-LibreOffice-E2E & `QT_QPA_PLATFORM=offscreen` GUI-Smoke) + PowerShell-Syntaxtests |

## References / Quellen

- Microsoft Publisher retirement: https://support.microsoft.com/de-de/publisher/microsoft-publisher-will-no-longer-be-supported-after-october-2026
- LibreOffice Publisher import: https://blog.documentfoundation.org/blog/2026/10/14/libreoffice-come-to-the-rescue-of-microsoft-publisher-users/
- LibreOffice CLI parameters: https://help.libreoffice.org/latest/de/text/shared/guide/start_parameters.html

License: [MIT](LICENSE) · Third-Party Notices: [THIRD_PARTY_LICENSES.txt](THIRD_PARTY_LICENSES.txt) · Contributions: [CONTRIBUTING.md](CONTRIBUTING.md) · Security: [SECURITY.md](SECURITY.md).
