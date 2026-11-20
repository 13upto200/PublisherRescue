# Produkt-Skill: PublisherRescue

Version: 0.1.0 (2026-11-20). Windows 10/11, PowerShell 5.1+, installiertes LibreOffice.

## Aufgabe

Lokal vorhandene Microsoft-Publisher-Dateien `.pub` für Archivierung in PDF und optional Bearbeitbarkeit in `.odg` konvertieren, **ohne** Microsoft Publisher zu benötigen. Menschen benutzen die GUI; Automationen/LLMs können denselben Exportkern mit `Convert-Publisher.ps1` aufrufen.

## Sicherheitsregeln für Assistenz

- Quelle und Ziel immer explizit wählen. Bei unbekannten Pfaden zunächst nur lesen/auflisten; nicht still weitere Laufwerke durchsuchen.
- Originale niemals löschen, umbenennen oder ändern. Vorher einen separaten Zielordner wählen.
- Bestehende Ausgabedateien niemals überschreiben; bei schlechten PDFs nicht automatisch ersetzen.
- Dokumente werden nur lokal verarbeitet. Keine hochgeladenen Publisher-Dateien für eine entfernte Konvertierung anfordern.
- LibreOffice separat installieren; keine implizite Installer-Ausführung oder Download ohne Auftrag.
- Für OneDrive-Quelldateien erst lokale Verfügbarkeit prüfen.
- Format-Gate beachten: ohne Publisher-typische OLE2-Signatur wird die Konvertierung verweigert; das Gate beweist allein noch keine Publisher-Gültigkeit.
- Laufprotokoll/Exitcode auswerten und den Nutzer über Fehler informieren. Weder PDF-Header noch Exitcode beweisen korrekte Layoutwiedergabe.

## Aufruf

```powershell
powershell.exe -NoProfile -File .\Convert-Publisher.ps1 -Source 'C:\Eingang' -Destination 'C:\Gerettet' -Recursive -Odg
```

Optional: `-LibreOffice 'C:\Program Files\LibreOffice\program\soffice.com'`, `-TimeoutSeconds 240`. Für einzelne Dateien `-Source 'C:\Eingang\Beispiel.pub'`. GUI: `Start-PUB-Rettung.cmd`.

## Rückgaben

`0` alle Dateien erfolgreich/bereits vorhanden und PDF-Header okay; `1` mindestens ein fehlerhaftes Ergebnis; `2` Konfigurations- oder Systemfehler; `3` keine passenden Publisher-Dateien. Zusätzlich CSV mit Eingabe-/Ausgabepfaden, PDF/ODG-Status und Hinweisen.

## Grenzen / Verifikation

LibreOffice kann Layouts neuerer Publisher-Dokumente fehlerhaft interpretieren. Kritische Seiten, Schriften, Grafiken, Seitenzahl und Umbruch manuell vergleichen. Keine automatische Originaltreue-Zertifizierung, keine Publisher-Dateireparatur, keine API/MCP-Netzwerkdienste. Ziel ist deterministischer lokaler Dateiexport.
