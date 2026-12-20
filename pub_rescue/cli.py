"""Command-line interface for PublisherRescue / PUB-Rettung 2.0 (Dual-Use P-022)."""

from __future__ import annotations

import argparse
from datetime import datetime
import json
from pathlib import Path
import sys
from typing import Sequence

from . import APP_VERSION
from .core import (
    ConversionOptions,
    convert_batch,
    write_csv_report,
    write_json_report,
)
from .libreoffice import detect_libreoffice


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="pub_rescue",
        description=(
            "PublisherRescue / PUB-Rettung 2.0 — Konvertiert Microsoft-Publisher-Dateien (.pub) "
            "lokal nach Word (.docx), PDF und optional ODG."
        ),
    )
    parser.add_argument("--version", action="version", version=f"PublisherRescue {APP_VERSION}")
    subparsers = parser.add_subparsers(dest="command")

    # GUI subcommand
    subparsers.add_parser("gui", help="Startet die PySide6-Desktop-Oberfläche (Standard ohne Argumente).")

    # scan / convert subcommand
    scan_p = subparsers.add_parser(
        "scan",
        help="Scannt einen oder mehrere Ordner rekursiv nach *.pub und konvertiert sie lokal.",
    )
    scan_p.add_argument(
        "sources",
        nargs="+",
        help="Zu durchsuchende Ordner und/oder einzelne .pub-Dateien.",
    )
    scan_p.add_argument(
        "--formats",
        default="docx,pdf",
        help="Kommagetrennte Ausgabeformate: docx,pdf,odg (Standard: docx,pdf).",
    )
    mode_group = scan_p.add_mutually_exclusive_group()
    mode_group.add_argument(
        "--in-place",
        dest="in_place",
        action="store_true",
        default=True,
        help="Ausgabedateien direkt im selben Ordner neben der .pub-Originaldatei ablegen (Standard).",
    )
    mode_group.add_argument(
        "--destination",
        type=str,
        default=None,
        help="Separater Zielordner (behält die Unterordnerstruktur bei, deaktiviert In-Place).",
    )
    scan_p.add_argument(
        "--no-recursive",
        action="store_true",
        help="Unterordner nicht rekursiv durchsuchen.",
    )
    scan_p.add_argument(
        "--overwrite",
        action="store_true",
        default=False,
        help="Bereits vorhandene .docx/.pdf/.odg-Ausgabedateien überschreiben (Standard: überspringen).",
    )
    scan_p.add_argument(
        "--soffice",
        type=str,
        default=None,
        help="Optionaler Pfad zu LibreOffice soffice.com / soffice.exe.",
    )
    scan_p.add_argument(
        "--app-root",
        type=str,
        default=None,
        help="Optionales App-Basisverzeichnis für die Suche nach runtime/libreoffice.",
    )
    scan_p.add_argument(
        "--timeout",
        type=int,
        default=240,
        help="Zeitlimit pro Datei und Konvertierungsschritt in Sekunden (Standard: 240).",
    )
    scan_p.add_argument(
        "--docx-engine",
        choices=("auto", "libreoffice", "pdf2docx"),
        default="auto",
        help="Engine für PDF->DOCX: auto (pdf2docx falls installiert, sonst LibreOffice Writer) | libreoffice | pdf2docx.",
    )
    scan_p.add_argument(
        "--report-csv",
        type=str,
        default=None,
        help="Optionaler Zielpfad für den CSV-Abschlussbericht.",
    )
    scan_p.add_argument(
        "--report-json",
        type=str,
        default=None,
        help="Optionaler Zielpfad für den JSON-Abschlussbericht.",
    )
    scan_p.add_argument(
        "--allow-odg-input",
        action="store_true",
        help="Erlaubt zusätzlich .odg-Draw-Dateien als Eingabe (für Integrations-/E2E-Tests).",
    )
    scan_p.add_argument(
        "--json",
        action="store_true",
        help="Gibt das vollständige Ergebnis strukturiert als JSON auf stdout aus.",
    )

    # detect-lo subcommand
    det_p = subparsers.add_parser(
        "detect-lo",
        help="Prüft die 4-stufige LibreOffice-Erkennung (Portable -> System -> Installer -> Manuell).",
    )
    det_p.add_argument("--app-root", type=str, default=None, help="Optionales App-Basisverzeichnis.")
    det_p.add_argument("--soffice", type=str, default=None, help="Optionaler manueller Pfad zu soffice.com.")
    det_p.add_argument("--no-system", action="store_true", help="System-Installation ignorieren (nur Portable/Installer prüfen).")
    det_p.add_argument("--json", action="store_true", help="JSON-Ausgabe.")

    return parser


def run_scan_cli(args: argparse.Namespace) -> int:
    raw_formats = tuple(p.strip().lower() for p in str(args.formats).split(",") if p.strip())
    in_place = args.destination is None
    dest_dir = Path(args.destination) if args.destination else None
    soffice = Path(args.soffice) if args.soffice else None
    app_root = Path(args.app_root) if args.app_root else None

    try:
        opts = ConversionOptions(
            formats=raw_formats,
            in_place=in_place,
            destination_dir=dest_dir,
            recursive=not args.no_recursive,
            overwrite_existing=bool(args.overwrite),
            timeout_seconds=int(args.timeout),
            soffice_path=soffice,
            app_root=app_root,
            docx_engine=args.docx_engine,
            allow_odg_input=bool(args.allow_odg_input),
        )
        report = convert_batch(sources=args.sources, options=opts)
        stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
        resolved_dest = Path(report.destination_dir) if report.destination_dir else None
        if args.report_csv:
            write_csv_report(report, args.report_csv)
        elif not in_place and resolved_dest is not None and report.total_files > 0:
            write_csv_report(report, resolved_dest / f"PUB-Rettung-Protokoll-{stamp}.csv")

        if args.report_json:
            write_json_report(report, args.report_json)
        elif not in_place and resolved_dest is not None and report.total_files > 0:
            write_json_report(report, resolved_dest / f"PUB-Rettung-Bericht-{stamp}.json")
    except (FileNotFoundError, ValueError, OSError) as exc:
        if args.json:
            print(json.dumps({"error": str(exc), "exit_code": 2}, ensure_ascii=False, indent=2))
        else:
            print(f"[FEHLER] {exc}", file=sys.stderr)
        return 2

    if args.json:
        print(json.dumps(report.to_dict(), ensure_ascii=False, indent=2))
    else:
        for warning in report.scan_warnings:
            print(f"[WARNUNG] {warning}")
        if report.total_files == 0:
            print("Keine passenden Publisher-Dateien (.pub) gefunden.")
        else:
            for r in report.results:
                print(f"[{r.overall_status}] {r.source_path} -> {r.message}")
            print(
                f"Zusammenfassung: {report.converted_count} konvertiert, "
                f"{report.skipped_count} übersprungen, {report.error_count} Fehler/Warnungen "
                f"(Gesamt: {report.total_files})."
            )
            if report.csv_report_path:
                print(f"CSV-Bericht: {report.csv_report_path}")
            if report.json_report_path:
                print(f"JSON-Bericht: {report.json_report_path}")
    return report.exit_code


def run_detect_lo_cli(args: argparse.Namespace) -> int:
    app_root = Path(args.app_root) if args.app_root else None
    det = detect_libreoffice(
        app_root=app_root,
        manual_path=args.soffice,
        include_system=not args.no_system,
    )
    if args.json:
        print(json.dumps(det.to_dict(), ensure_ascii=False, indent=2))
    else:
        print(f"Stufe: {det.tier} | Status: {det.status}")
        print(f"Detail: {det.detail}")
        if det.soffice_path:
            print(f"soffice: {det.soffice_path}")
        if det.installer_path:
            print(f"Installer: {det.installer_path}")
    return 0 if det.is_ready else (1 if det.status == "installer_ready" else 2)


def main(argv: Sequence[str] | None = None) -> int:
    raw_args = list(sys.argv[1:] if argv is None else argv)
    # No CLI subcommand (or explicit paths dropped onto the EXE in Explorer): launch GUI!
    known_subcommands = {"gui", "scan", "detect-lo", "-h", "--help", "--version"}
    if not raw_args or raw_args[0] == "gui":
        gui_args = raw_args[1:] if raw_args and raw_args[0] == "gui" else raw_args
        from .gui import launch_gui

        return launch_gui(gui_args)

    if raw_args[0] not in known_subcommands and not raw_args[0].startswith("-"):
        # Drag-and-drop onto PUB-Rettung.exe passes folder/file paths directly -> open GUI preloaded!
        from .gui import launch_gui

        return launch_gui(raw_args)

    parser = _build_parser()
    parsed = parser.parse_args(raw_args)
    if parsed.command == "scan":
        return run_scan_cli(parsed)
    if parsed.command == "detect-lo":
        return run_detect_lo_cli(parsed)
    from .gui import launch_gui

    return launch_gui([])


if __name__ == "__main__":
    raise SystemExit(main())
