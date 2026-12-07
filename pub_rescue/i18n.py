"""Bilingual UI strings (DE / EN) and persistent UI config helper (modeled on PDFtoPDFocr)."""

from __future__ import annotations

import json
import os
from pathlib import Path
import sys

SUPPORTED_LANGUAGES = ("de", "en")
LANGUAGE_NAMES = {
    "de": "Deutsch",
    "en": "English",
}

TRANSLATIONS: dict[str, dict[str, str]] = {
    "window_title": {
        "de": "PUB-Rettung 2.0 — Microsoft Publisher (.pub) nach Word (.docx) & PDF",
        "en": "PublisherRescue 2.0 — Microsoft Publisher (.pub) to Word (.docx) & PDF",
    },
    "subtitle": {
        "de": "Mehrere Ordner rekursiv scannen und .docx + .pdf direkt neben den Originaldateien anlegen (100 % lokal, Originale bleiben unverändert).",
        "en": "Recursively scan multiple folders and create .docx + .pdf right next to original files (100% local, originals never modified).",
    },
    "label_ui_lang": {
        "de": "Sprache:",
        "en": "Language:",
    },
    "badge_lo_portable": {
        "de": "✓ LibreOffice erkannt: Portable",
        "en": "✓ LibreOffice detected: Portable",
    },
    "badge_lo_system": {
        "de": "✓ LibreOffice erkannt: System-Installation",
        "en": "✓ LibreOffice detected: System install",
    },
    "badge_lo_manual": {
        "de": "✓ LibreOffice erkannt: Manuell gewählt",
        "en": "✓ LibreOffice detected: Manually selected",
    },
    "badge_lo_installer": {
        "de": "⚠ LibreOffice fehlt – Installer bereit",
        "en": "⚠ LibreOffice missing – Installer ready",
    },
    "badge_lo_missing": {
        "de": "✗ LibreOffice nicht gefunden",
        "en": "✗ LibreOffice not found",
    },
    "btn_install_bundled_lo": {
        "de": "Mitgeliefertes LibreOffice jetzt installieren",
        "en": "Install bundled LibreOffice now",
    },
    "btn_choose_lo": {
        "de": "soffice.com wählen ...",
        "en": "Select soffice.com ...",
    },
    "group_folders": {
        "de": "1. Zu durchsuchende Ordner & Dateien (Drag & Drop oder Hinzufügen)",
        "en": "1. Folders & files to scan (Drag & Drop or Add)",
    },
    "btn_add_folder": {
        "de": "+ Ordner hinzufügen",
        "en": "+ Add folder",
    },
    "btn_add_files": {
        "de": "+ Einzeldateien",
        "en": "+ Add files",
    },
    "btn_remove_selected": {
        "de": "🗑 Entfernen",
        "en": "🗑 Remove",
    },
    "btn_clear_list": {
        "de": "🧹 Liste leeren",
        "en": "🧹 Clear list",
    },
    "group_options": {
        "de": "2. Ausgabeformate & Ablageort",
        "en": "2. Output formats & destination",
    },
    "chk_docx": {
        "de": "Word-Dokument (.docx)",
        "en": "Word document (.docx)",
    },
    "chk_pdf": {
        "de": "PDF-Dokument (.pdf)",
        "en": "PDF document (.pdf)",
    },
    "chk_odg": {
        "de": "LibreOffice Draw (.odg)",
        "en": "LibreOffice Draw (.odg)",
    },
    "radio_inplace": {
        "de": "Neben der Originaldatei ablegen (In-Place — Standard)",
        "en": "Save next to original file (In-Place — Default)",
    },
    "radio_separate": {
        "de": "Separater Zielordner (Ordnerstruktur beibehalten)",
        "en": "Separate output folder (preserve folder tree)",
    },
    "btn_choose_dest": {
        "de": "Zielordner wählen ...",
        "en": "Choose output folder ...",
    },
    "chk_recursive": {
        "de": "Alle Unterordner rekursiv durchsuchen",
        "en": "Recursively scan all subfolders",
    },
    "chk_overwrite": {
        "de": "Vorhandene Ausgabedateien überschreiben",
        "en": "Overwrite existing output files",
    },
    "safety_hint": {
        "de": "Sicherheitsgarantie: Original-.pub-Dateien werden niemals verändert, verschoben oder gelöscht.",
        "en": "Safety guarantee: Original .pub files are never modified, moved, or deleted.",
    },
    "btn_start": {
        "de": "▶ Starten",
        "en": "▶ Start",
    },
    "btn_cancel": {
        "de": "⏹ Abbrechen",
        "en": "⏹ Cancel",
    },
    "btn_export_report": {
        "de": "📄 Bericht speichern (CSV / JSON)",
        "en": "📄 Save report (CSV / JSON)",
    },
    "status_ready": {
        "de": "Bereit. Ordner per Drag & Drop hineinziehen oder '+ Ordner hinzufügen' klicken.",
        "en": "Ready. Drag folders here or click '+ Add folder'.",
    },
    "status_no_sources": {
        "de": "Bitte mindestens einen Ordner oder eine .pub-Datei zur Liste hinzufügen.",
        "en": "Please add at least one folder or .pub file to the list.",
    },
    "status_no_formats": {
        "de": "Bitte mindestens ein Ausgabeformat (.docx, .pdf oder .odg) aktivieren.",
        "en": "Please select at least one output format (.docx, .pdf, or .odg).",
    },
    "status_no_dest": {
        "de": "Bitte einen Zielordner auswählen oder 'Neben der Originaldatei ablegen (In-Place)' nutzen.",
        "en": "Please choose a destination folder or switch to In-Place mode.",
    },
    "status_lo_missing": {
        "de": "LibreOffice fehlt. Bitte mitgelieferten Installer starten oder soffice.com manuell auswählen.",
        "en": "LibreOffice is missing. Please run the bundled installer or select soffice.com manually.",
    },
    "status_processing": {
        "de": "Verarbeite [{idx}/{total}]: {name} ...",
        "en": "Processing [{idx}/{total}]: {name} ...",
    },
    "status_done": {
        "de": "Fertig: {converted} konvertiert | {skipped} übersprungen | {errors} Warnungen/Fehler (Gesamt: {total})",
        "en": "Done: {converted} converted | {skipped} skipped | {errors} warnings/errors (Total: {total})",
    },
    "status_cancelled": {
        "de": "Abgebrochen nach {done} Dateien. Bisherige Ausgaben bleiben gespeichert.",
        "en": "Cancelled after {done} files. Completed outputs were kept safely.",
    },
    "status_no_pub_found": {
        "de": "Keine .pub-Dateien in den ausgewählten Ordnern gefunden.",
        "en": "No .pub files found in the selected folders.",
    },
    "status_report_saved": {
        "de": "Bericht gespeichert: {path}",
        "en": "Report saved: {path}",
    },
}

_CURRENT_LANG = "de"


def get_config_dir() -> Path:
    if sys.platform.startswith("win"):
        base = os.environ.get("LOCALAPPDATA") or os.environ.get("APPDATA") or os.path.expanduser("~")
    else:
        base = os.environ.get("XDG_CONFIG_HOME") or os.path.join(os.path.expanduser("~"), ".config")
    return Path(base) / "PublisherRescue"


def get_config_path() -> Path:
    return get_config_dir() / "config.json"


def load_app_config() -> dict:
    try:
        data = json.loads(get_config_path().read_text(encoding="utf-8"))
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        return {}


def update_app_config(updates: dict) -> bool:
    data = load_app_config()
    data.update(updates)
    try:
        cfg_dir = get_config_dir()
        cfg_dir.mkdir(parents=True, exist_ok=True)
        get_config_path().write_text(json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        return True
    except OSError:
        return False


def set_language(lang: str) -> None:
    global _CURRENT_LANG
    if lang in SUPPORTED_LANGUAGES:
        _CURRENT_LANG = lang


def get_language() -> str:
    return _CURRENT_LANG


def tr(key: str, **kwargs) -> str:
    entry = TRANSLATIONS.get(key, {})
    text = entry.get(_CURRENT_LANG) or entry.get("de") or entry.get("en") or key
    if kwargs:
        try:
            return text.format(**kwargs)
        except (KeyError, ValueError):
            return text
    return text
