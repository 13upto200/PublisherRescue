# Qualitätsplan

**Stand 20.11.2026**: Erstimplementierung aus dem vorhandenen PUB-Rettung-Prototyp mit gemeinsamem PowerShell-Kern. Ein syntaktisch korrektes Programm ist noch kein validierter PUB-Konverter.

## Vor Freigabe

1. Publisher-Korpus aus verschiedenen Versionen und Layouttypen zusammenstellen (nur eigene/frei verteilbare Dateien).
2. Batch-GUI, CLI, Pfade mit Umlauten/Leerzeichen, Unterordner, OneDrive-Placeholder, Abbruch und Zeitlimits testen.
3. Negativtest mit beschädigten `.pub`-Dateien: kein unbemerkter Erfolg, Originale unverändert. Der erste echte Smoke-Test zeigte, dass LibreOffice beliebigen Text mit `.pub`-Endung als PDF rendern kann; deshalb ist jetzt ein vorgeschalteter CFB/OLE-Header-Gate aktiv. Eine gültige OLE-Signatur belegt noch kein gültiges Publisher-Dokument.
4. PDF/ODG auf Seitenzahl, Schriftarten, Zeilenumbrüche, Bilder, Tabellen und Farbeinstellungen mit Referenz vergleichen.
5. Reales GUI-Screenshot nach Windows-Live-Test aufnehmen (kein Platzhalterbild in README).
6. `START.bat` gemäß Pipeline-Runtime-Standard fensterlos gestalten, mit Debug-Einstieg und lokalem Runtime-Logger.
7. Keine Public-/Store-Freigabe ohne Qualitätsprüfung und eigenen Nutzerentscheid.
