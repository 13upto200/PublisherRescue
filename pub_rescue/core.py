"""Core scanning, safety checks, 2-stage LibreOffice/pdf2docx conversion, and CSV/JSON reporting."""

from __future__ import annotations

import csv
from dataclasses import dataclass, field
from datetime import datetime, timezone
import hashlib
import importlib.util
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import tempfile
import threading
import time
from typing import Callable, Sequence
import uuid
import xml.etree.ElementTree as ET
import zipfile

from .libreoffice import detect_libreoffice

OLE2_SIGNATURE = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
PDF_HEADER = b"%PDF-"

FILE_ATTRIBUTE_OFFLINE = 0x00001000
FILE_ATTRIBUTE_RECALL_ON_OPEN = 0x00040000
FILE_ATTRIBUTE_RECALL_ON_DATA_ACCESS = 0x00400000
CLOUD_PLACEHOLDER_MASK = (
    FILE_ATTRIBUTE_OFFLINE | FILE_ATTRIBUTE_RECALL_ON_OPEN | FILE_ATTRIBUTE_RECALL_ON_DATA_ACCESS
)

CREATE_NO_WINDOW = 0x08000000 if os.name == "nt" else 0
SUPPORTED_FORMATS = ("docx", "pdf", "odg")


@dataclass(frozen=True)
class ScannedItem:
    """A discovered source file together with its scan root for relative path preservation."""

    source_file: Path
    scan_root: Path
    multi_root_mode: bool = False
    root_prefix: str = ""


@dataclass
class ConversionOptions:
    """Configuration for a batch or single-file Publisher conversion run."""

    formats: tuple[str, ...] = ("docx", "pdf")
    in_place: bool = True
    destination_dir: Path | None = None
    recursive: bool = True
    overwrite_existing: bool = False
    timeout_seconds: int = 240
    soffice_path: Path | None = None
    app_root: Path | None = None
    docx_engine: str = "auto"  # "auto" | "libreoffice" | "pdf2docx"
    allow_odg_input: bool = False

    def normalized_formats(self) -> tuple[str, ...]:
        ordered: list[str] = []
        for fmt in self.formats:
            clean = fmt.strip().lower().lstrip(".")
            if clean in SUPPORTED_FORMATS and clean not in ordered:
                ordered.append(clean)
        return tuple(ordered)


@dataclass
class FormatOutcome:
    """Outcome for one requested output format (.docx, .pdf, or .odg) of a source file."""

    format: str
    output_path: Path
    status: str  # "ok" | "skipped_existing" | "error" | "cancelled" | "not_attempted"
    engine: str = ""
    message: str = ""

    def to_dict(self) -> dict:
        return {
            "format": self.format,
            "output_path": str(self.output_path),
            "status": self.status,
            "engine": self.engine,
            "message": self.message,
        }


@dataclass
class FileConversionResult:
    """Aggregated conversion result for one source .pub file."""

    source_path: Path
    overall_status: str  # "ok" | "skipped_existing" | "cloud_only" | "invalid_signature" | "error" | "cancelled"
    outcomes: dict[str, FormatOutcome] = field(default_factory=dict)
    message: str = ""
    duration_seconds: float = 0.0

    def to_dict(self) -> dict:
        return {
            "source_path": str(self.source_path),
            "overall_status": self.overall_status,
            "message": self.message,
            "duration_seconds": round(self.duration_seconds, 3),
            "outputs": {fmt: out.to_dict() for fmt, out in self.outcomes.items()},
        }


@dataclass
class BatchConversionReport:
    """Summary and per-file details of a complete conversion batch."""

    started_at: str
    finished_at: str
    libreoffice_path: str | None
    libreoffice_tier: str
    in_place: bool
    destination_dir: str | None
    formats: tuple[str, ...]
    recursive: bool
    overwrite_existing: bool
    results: list[FileConversionResult] = field(default_factory=list)
    scan_warnings: list[str] = field(default_factory=list)
    cancelled: bool = False
    csv_report_path: str | None = None
    json_report_path: str | None = None

    @property
    def total_files(self) -> int:
        return len(self.results)

    @property
    def converted_count(self) -> int:
        return sum(1 for r in self.results if r.overall_status == "ok")

    @property
    def skipped_count(self) -> int:
        return sum(1 for r in self.results if r.overall_status == "skipped_existing")

    @property
    def cloud_only_count(self) -> int:
        return sum(1 for r in self.results if r.overall_status == "cloud_only")

    @property
    def error_count(self) -> int:
        return sum(
            1
            for r in self.results
            if r.overall_status in ("error", "invalid_signature", "cloud_only")
        )

    @property
    def exit_code(self) -> int:
        if self.cancelled:
            return 130
        if self.total_files == 0:
            return 3
        if self.error_count > 0:
            return 1
        return 0

    def to_dict(self) -> dict:
        return {
            "schema": "publisherrescue-report-v2",
            "started_at": self.started_at,
            "finished_at": self.finished_at,
            "libreoffice_path": self.libreoffice_path,
            "libreoffice_tier": self.libreoffice_tier,
            "settings": {
                "in_place": self.in_place,
                "destination_dir": self.destination_dir,
                "formats": list(self.formats),
                "recursive": self.recursive,
                "overwrite_existing": self.overwrite_existing,
            },
            "summary": {
                "total_files": self.total_files,
                "converted": self.converted_count,
                "skipped_existing": self.skipped_count,
                "cloud_only": self.cloud_only_count,
                "errors": self.error_count,
                "cancelled": self.cancelled,
                "exit_code": self.exit_code,
            },
            "scan_warnings": list(self.scan_warnings),
            "csv_report_path": self.csv_report_path,
            "json_report_path": self.json_report_path,
            "results": [r.to_dict() for r in self.results],
        }


def _utc_now_iso() -> str:
    return datetime.now(timezone.utc).replace(microsecond=0).isoformat().replace("+00:00", "Z")


def has_cloud_placeholder_attributes(file_attributes: int) -> bool:
    """Returns True if Windows file attributes indicate an unhydrated OneDrive/Cloud placeholder."""
    return bool(int(file_attributes) & CLOUD_PLACEHOLDER_MASK)


def get_windows_file_attributes(path: Path) -> int:
    """Reads Windows file metadata attributes without opening file contents (no unintended hydration)."""
    try:
        st = os.stat(path, follow_symlinks=False)
        return int(getattr(st, "st_file_attributes", 0))
    except OSError:
        return 0


def is_valid_ole2_signature(path: Path) -> bool:
    """Checks for the 8-byte CFB/OLE2 Compound Document signature used by Publisher 98+."""
    try:
        with path.open("rb") as fh:
            header = fh.read(8)
        return len(header) == 8 and header == OLE2_SIGNATURE
    except OSError:
        return False


def is_valid_pdf_file(path: Path) -> bool:
    """Verifies that a file exists, has non-trivial size, and starts with '%PDF-'."""
    try:
        if not path.is_file() or path.stat().st_size < 8:
            return False
        with path.open("rb") as fh:
            return fh.read(5) == PDF_HEADER
    except OSError:
        return False


def is_valid_docx_file(path: Path) -> bool:
    """Verifies that a file is a valid OpenXML .docx archive containing word/document.xml."""
    try:
        if not path.is_file() or path.stat().st_size < 64 or not zipfile.is_zipfile(path):
            return False
        with zipfile.ZipFile(path, "r") as zf:
            if "word/document.xml" not in zf.namelist():
                return False
            xml_bytes = zf.read("word/document.xml")
            return len(xml_bytes) > 20 and b"document" in xml_bytes
    except (OSError, zipfile.BadZipFile):
        return False


def extract_docx_plain_text(path: Path) -> str:
    """Extracts plain readable text from word/document.xml inside a .docx file."""
    if not is_valid_docx_file(path):
        return ""
    with zipfile.ZipFile(path, "r") as zf:
        xml_data = zf.read("word/document.xml")
    root = ET.fromstring(xml_data)
    paragraphs: list[str] = []
    for elem in root.iter():
        tag = elem.tag.split("}", 1)[-1] if "}" in elem.tag else elem.tag
        if tag == "p":
            chunks = [
                sub.text
                for sub in elem.iter()
                if (sub.tag.split("}", 1)[-1] if "}" in sub.tag else sub.tag) == "t" and sub.text
            ]
            if chunks:
                paragraphs.append("".join(chunks))
    return "\n".join(paragraphs)


def is_valid_odg_file(path: Path) -> bool:
    """Verifies that a file is a valid OpenDocument Drawing (.odg) ZIP containing content.xml."""
    try:
        if not path.is_file() or path.stat().st_size < 64 or not zipfile.is_zipfile(path):
            return False
        with zipfile.ZipFile(path, "r") as zf:
            return "content.xml" in zf.namelist()
    except (OSError, zipfile.BadZipFile):
        return False


def inspect_input_file(
    path: Path,
    allow_odg_input: bool = False,
    attribute_provider: Callable[[Path], int] | None = None,
) -> tuple[str, str]:
    """Validates a candidate source file without hydrating cloud-only stubs.

    Returns:
        (state, message) where state is:
        - 'ok'
        - 'cloud_only'
        - 'invalid_signature'
        - 'error'
    """
    if not path.exists():
        return ("error", "Quelldatei wurde nicht gefunden.")
    if path.is_dir():
        return ("error", "Pfad verweist auf einen Ordner statt eine Datei.")

    attr_fn = attribute_provider or get_windows_file_attributes
    attrs = attr_fn(path)
    if has_cloud_placeholder_attributes(attrs):
        return (
            "cloud_only",
            "Warnung: Cloud-Only-Platzhalter (Datei ist offline / nicht lokal synchronisiert). "
            "Bitte in OneDrive zuerst 'Immer auf diesem Gerät behalten' wählen.",
        )

    ext = path.suffix.lower()
    if ext == ".odg" and allow_odg_input:
        if is_valid_odg_file(path):
            return ("ok", "")
        return ("invalid_signature", "Ungültige ODG-Struktur (kein valides OpenDocument-ZIP).")

    if ext != ".pub":
        return ("invalid_signature", f"Nicht unterstützte Dateiendung: {ext}")

    try:
        with path.open("rb") as fh:
            header = fh.read(8)
    except OSError as exc:
        return ("error", f"Quelldatei konnte nicht gelesen werden: {exc}")

    if len(header) < 8 or header != OLE2_SIGNATURE:
        return (
            "invalid_signature",
            "Keine gültige Publisher-/OLE2-Dateisignatur erkannt. "
            "Datei ist kein unterstütztes Publisher-Dokument; Original bleibt unverändert.",
        )
    return ("ok", "")


def _sanitize_folder_label(raw: str) -> str:
    cleaned = re.sub(r'[<>:"/\\|?*]+', "_", raw).strip(" ._")
    return cleaned or "Quelle"


def _compute_root_prefixes(distinct_roots: list[Path]) -> dict[str, str]:
    """Builds unique, readable subfolder prefixes when scanning multiple source roots."""
    if len(distinct_roots) <= 1:
        return {os.path.normcase(str(r)): "" for r in distinct_roots}

    base_labels: dict[str, str] = {}
    counts: dict[str, int] = {}
    for root in distinct_roots:
        key = os.path.normcase(str(root))
        base = _sanitize_folder_label(root.name or root.drive.rstrip(":\\/") or "Quelle")
        base_labels[key] = base
        fold = base.lower()
        counts[fold] = counts.get(fold, 0) + 1

    prefixes: dict[str, str] = {}
    for root in distinct_roots:
        key = os.path.normcase(str(root))
        base = base_labels[key]
        if counts[base.lower()] == 1:
            prefixes[key] = base
        else:
            parent_name = _sanitize_folder_label(root.parent.name or root.drive.rstrip(":\\/") or "Pfad")
            digest = hashlib.sha256(key.encode("utf-8")).hexdigest()[:6]
            prefixes[key] = f"{parent_name}_{base}_{digest}"
    return prefixes


def scan_sources(
    sources: Sequence[str | Path],
    recursive: bool = True,
    allow_odg_input: bool = False,
) -> tuple[list[ScannedItem], list[str]]:
    """Scans arbitrarily many directories and/or single files recursively for *.pub files.

    Deduplicates canonical paths and computes collision-free root prefixes for --destination mode.
    """
    allowed_exts = {".pub", ".odg"} if allow_odg_input else {".pub"}
    normalized_roots: list[Path] = []
    warnings: list[str] = []

    for raw in sources:
        cleaned = str(raw or "").strip().strip("\"'")
        if not cleaned:
            continue
        p = Path(os.path.expandvars(os.path.expanduser(cleaned))).resolve()
        if not p.exists():
            warnings.append(f"Pfad existiert nicht: {p}")
            continue
        normalized_roots.append(p)

    # Collapse nested directory roots so passing both parent and child keeps a single tree root.
    raw_dirs = [p for p in normalized_roots if p.is_dir()]
    outer_dirs: list[Path] = []
    for cand in raw_dirs:
        cand_key = os.path.normcase(str(cand))
        is_nested = False
        for other in raw_dirs:
            other_key = os.path.normcase(str(other))
            if cand_key == other_key:
                continue
            try:
                cand.relative_to(other)
                is_nested = True
                break
            except ValueError:
                continue
        if not is_nested and all(os.path.normcase(str(x)) != cand_key for x in outer_dirs):
            outer_dirs.append(cand)

    def _effective_root_for(entry_dir: Path) -> Path:
        for outer in outer_dirs:
            try:
                entry_dir.relative_to(outer)
                return outer
            except ValueError:
                continue
        return entry_dir

    raw_candidates: list[tuple[Path, Path]] = []
    seen_keys: set[str] = set()

    def _add_candidate(file_path: Path, root_dir: Path) -> None:
        if file_path.name.startswith("~$"):
            return
        if file_path.suffix.lower() not in allowed_exts:
            return
        try:
            resolved = file_path.resolve()
        except OSError:
            resolved = file_path
        norm_key = os.path.normcase(str(resolved))
        if norm_key in seen_keys:
            return
        seen_keys.add(norm_key)
        raw_candidates.append((resolved, _effective_root_for(root_dir)))

    for entry in normalized_roots:
        if entry.is_file():
            _add_candidate(entry, entry.parent)
            continue
        if not entry.is_dir():
            continue
        if recursive:
            def _on_walk_err(err: OSError) -> None:
                warnings.append(f"Ordnerzugriff eingeschränkt: {err}")

            for walk_root, dirs, files in os.walk(entry, onerror=_on_walk_err):
                dirs.sort(key=str.lower)
                for fname in sorted(files, key=str.lower):
                    _add_candidate(Path(walk_root) / fname, entry)
        else:
            try:
                children = sorted(entry.iterdir(), key=lambda c: c.name.lower())
            except OSError as exc:
                warnings.append(f"Ordner konnte nicht gelesen werden ({entry}): {exc}")
                continue
            for child in children:
                if child.is_file():
                    _add_candidate(child, entry)

    distinct_roots: list[Path] = []
    seen_roots: set[str] = set()
    for _, eff_root in raw_candidates:
        rk = os.path.normcase(str(eff_root))
        if rk not in seen_roots:
            seen_roots.add(rk)
            distinct_roots.append(eff_root)

    multi_root = len(distinct_roots) > 1
    prefix_map = _compute_root_prefixes(distinct_roots)

    items = [
        ScannedItem(
            source_file=src_file,
            scan_root=eff_root,
            multi_root_mode=multi_root,
            root_prefix=prefix_map[os.path.normcase(str(eff_root))],
        )
        for src_file, eff_root in raw_candidates
    ]
    return items, warnings


def resolve_output_paths(
    item: ScannedItem,
    options: ConversionOptions,
) -> dict[str, Path]:
    """Computes the target file paths (.docx, .pdf, .odg) for a scanned item.

    In-Place mode (default): places outputs directly next to the mother .pub file!
    Separate-folder mode: preserves subfolder structure under options.destination_dir.
    """
    formats = options.normalized_formats()
    stem = item.source_file.stem

    if options.in_place:
        target_dir = item.source_file.parent
    else:
        if options.destination_dir is None:
            raise ValueError("destination_dir ist erforderlich, wenn in_place=False gesetzt ist.")
        dest_root = Path(options.destination_dir).resolve()
        try:
            rel_parent = item.source_file.parent.relative_to(item.scan_root)
        except ValueError:
            rel_parent = Path()

        if item.multi_root_mode:
            root_label = item.root_prefix or _sanitize_folder_label(
                item.scan_root.name or item.scan_root.drive.rstrip(":\\/") or "Quelle"
            )
            target_dir = dest_root / root_label / rel_parent
        else:
            target_dir = dest_root / rel_parent

    out_map: dict[str, Path] = {}
    for fmt in formats:
        candidate = target_dir / f"{stem}.{fmt}"
        # Never allow any output path to collide with the source .pub file itself!
        if os.path.normcase(str(candidate.resolve())) == os.path.normcase(str(item.source_file.resolve())):
            raise ValueError(f"Sicherheitsstopp: Ausgabepfad kollidiert mit Originaldatei ({candidate}).")
        out_map[fmt] = candidate
    return out_map


def _kill_process_tree(proc: subprocess.Popen) -> None:
    """Terminates soffice.com and any child soffice.bin process cleanly without orphans."""
    if proc.poll() is not None:
        return
    if os.name == "nt":
        taskkill = Path(os.environ.get("WINDIR", r"C:\Windows")) / "System32" / "taskkill.exe"
        if taskkill.is_file():
            subprocess.run(
                [str(taskkill), "/PID", str(proc.pid), "/T", "/F"],
                capture_output=True,
                creationflags=CREATE_NO_WINDOW,
                timeout=10,
            )
            return
    try:
        proc.kill()
    except OSError:
        pass


def _clean_libreoffice_env() -> dict[str, str]:
    """Builds a clean subprocess environment so LibreOffice's bundled Python never clashes with host Python."""
    env = dict(os.environ)
    env.pop("PYTHONHOME", None)
    env.pop("PYTHONPATH", None)
    return env


def _run_soffice_command(
    soffice_path: Path,
    profile_uri: str,
    extra_args: list[str],
    timeout_seconds: int = 240,
    cancel_event: threading.Event | None = None,
) -> tuple[str, str]:
    """Runs soffice headless with isolated UserInstallation profile, timeout, and instant cancellation."""
    cmd = [
        str(soffice_path),
        f"-env:UserInstallation={profile_uri}",
        "--headless",
        "--nologo",
        "--nodefault",
        "--nofirststartwizard",
        *extra_args,
    ]
    proc = subprocess.Popen(
        cmd,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
        encoding="utf-8",
        errors="replace",
        env=_clean_libreoffice_env(),
        creationflags=CREATE_NO_WINDOW,
    )

    stdout_chunks: list[str] = []
    stderr_chunks: list[str] = []

    def _drain(pipe, sink: list[str]) -> None:
        try:
            if pipe is not None:
                sink.append(pipe.read())
        except Exception:
            pass

    t_out = threading.Thread(target=_drain, args=(proc.stdout, stdout_chunks), daemon=True)
    t_err = threading.Thread(target=_drain, args=(proc.stderr, stderr_chunks), daemon=True)
    t_out.start()
    t_err.start()

    start_ts = time.monotonic()
    while proc.poll() is None:
        if cancel_event is not None and cancel_event.is_set():
            _kill_process_tree(proc)
            t_out.join(timeout=2.0)
            t_err.join(timeout=2.0)
            return ("cancelled", "Durch Benutzer abgebrochen.")
        if (time.monotonic() - start_ts) > timeout_seconds:
            _kill_process_tree(proc)
            t_out.join(timeout=2.0)
            t_err.join(timeout=2.0)
            return ("error", f"Zeitlimit ({timeout_seconds} s) überschritten.")
        time.sleep(0.1)

    t_out.join(timeout=2.0)
    t_err.join(timeout=2.0)
    details = (" ".join(stderr_chunks) + " " + " ".join(stdout_chunks)).strip()
    if len(details) > 450:
        details = details[:450] + "..."

    if proc.returncode != 0:
        return ("error", f"LibreOffice-Exitcode {proc.returncode}. {details}".strip())
    return ("ok", details)


def _try_pdf2docx(pdf_path: Path, staged_docx: Path) -> tuple[bool, str]:
    """Optional pdf2docx Python conversion if installed; returns (success, detail)."""
    if importlib.util.find_spec("pdf2docx") is None:
        return (False, "pdf2docx nicht installiert")
    try:
        from pdf2docx import Converter  # type: ignore[import-not-found]

        cv = Converter(str(pdf_path))
        try:
            cv.convert(str(staged_docx))
        finally:
            cv.close()
        if is_valid_docx_file(staged_docx):
            return (True, "pdf2docx")
        return (False, "pdf2docx erzeugte keine valide DOCX-Struktur")
    except Exception as exc:
        return (False, f"pdf2docx-Fehler: {exc}")


def _publish_staged_file(staged_file: Path, target_path: Path, overwrite: bool) -> None:
    """Atomically publishes a validated staged output file to target_path without clobbering unexpectedly."""
    target_path.parent.mkdir(parents=True, exist_ok=True)
    if target_path.exists() and not overwrite:
        raise FileExistsError(f"Zieldatei existiert bereits: {target_path}")
    temp_dest = target_path.parent / f".pubrescue-{uuid.uuid4().hex[:10]}{target_path.suffix}.tmp"
    try:
        shutil.copy2(staged_file, temp_dest)
        if overwrite:
            os.replace(temp_dest, target_path)
        else:
            if target_path.exists():
                raise FileExistsError(f"Zieldatei existiert bereits: {target_path}")
            os.replace(temp_dest, target_path)
    finally:
        if temp_dest.exists():
            try:
                temp_dest.unlink()
            except OSError:
                pass


def convert_single_file(
    item: ScannedItem,
    options: ConversionOptions,
    soffice_path: Path,
    profile_uri: str,
    staging_root: Path,
    cancel_event: threading.Event | None = None,
    attribute_provider: Callable[[Path], int] | None = None,
) -> FileConversionResult:
    """Converts a single Publisher document safely into requested formats (.docx, .pdf, .odg)."""
    t0 = time.monotonic()
    formats = options.normalized_formats()
    out_paths = resolve_output_paths(item, options)

    state, reason = inspect_input_file(
        item.source_file,
        allow_odg_input=options.allow_odg_input,
        attribute_provider=attribute_provider,
    )
    if state != "ok":
        outcomes = {
            fmt: FormatOutcome(
                format=fmt,
                output_path=out_paths[fmt],
                status="not_attempted",
                message=reason,
            )
            for fmt in formats
        }
        return FileConversionResult(
            source_path=item.source_file,
            overall_status=state,
            outcomes=outcomes,
            message=reason,
            duration_seconds=time.monotonic() - t0,
        )

    outcomes: dict[str, FormatOutcome] = {}
    needed_formats: list[str] = []

    for fmt in formats:
        dest = out_paths[fmt]
        if dest.exists() and not options.overwrite_existing:
            outcomes[fmt] = FormatOutcome(
                format=fmt,
                output_path=dest,
                status="skipped_existing",
                message="Übersprungen (existiert bereits)",
            )
        else:
            needed_formats.append(fmt)

    if not needed_formats:
        return FileConversionResult(
            source_path=item.source_file,
            overall_status="skipped_existing",
            outcomes=outcomes,
            message="Übersprungen (existiert bereits)",
            duration_seconds=time.monotonic() - t0,
        )

    doc_stage = staging_root / f"doc-{uuid.uuid4().hex[:10]}"
    pdf_stage = doc_stage / "pdf"
    docx_stage = doc_stage / "docx"
    odg_stage = doc_stage / "odg"
    pdf_stage.mkdir(parents=True, exist_ok=True)
    docx_stage.mkdir(parents=True, exist_ok=True)
    odg_stage.mkdir(parents=True, exist_ok=True)

    stem = item.source_file.stem
    staged_pdf_for_docx: Path | None = None

    # Step 1: Produce staged PDF whenever 'pdf' OR 'docx' is needed.
    # If 'pdf' already exists on disk and is valid (and pdf itself isn't being regenerated),
    # we can still reuse a clean copy or export a fresh staged PDF without touching existing PDF!
    if "pdf" in needed_formats or "docx" in needed_formats:
        if "pdf" not in needed_formats and "pdf" in out_paths and is_valid_pdf_file(out_paths["pdf"]):
            staged_pdf_for_docx = pdf_stage / f"{stem}.pdf"
            shutil.copy2(out_paths["pdf"], staged_pdf_for_docx)
        else:
            status_pdf, detail_pdf = _run_soffice_command(
                soffice_path=soffice_path,
                profile_uri=profile_uri,
                extra_args=[
                    "--convert-to",
                    "pdf:draw_pdf_Export",
                    "--outdir",
                    str(pdf_stage),
                    str(item.source_file),
                ],
                timeout_seconds=options.timeout_seconds,
                cancel_event=cancel_event,
            )
            candidate_pdf = pdf_stage / f"{stem}.pdf"
            if status_pdf == "cancelled":
                for fmt in needed_formats:
                    outcomes[fmt] = FormatOutcome(
                        format=fmt,
                        output_path=out_paths[fmt],
                        status="cancelled",
                        message=detail_pdf,
                    )
                return FileConversionResult(
                    source_path=item.source_file,
                    overall_status="cancelled",
                    outcomes=outcomes,
                    message=detail_pdf,
                    duration_seconds=time.monotonic() - t0,
                )
            if status_pdf != "ok" or not is_valid_pdf_file(candidate_pdf):
                err_msg = detail_pdf or "LibreOffice erzeugte keine gültige PDF-Zwischendatei."
                if "pdf" in needed_formats:
                    outcomes["pdf"] = FormatOutcome(
                        format="pdf",
                        output_path=out_paths["pdf"],
                        status="error",
                        engine="libreoffice-draw",
                        message=err_msg,
                    )
                if "docx" in needed_formats:
                    outcomes["docx"] = FormatOutcome(
                        format="docx",
                        output_path=out_paths["docx"],
                        status="error",
                        engine="libreoffice-2stage",
                        message=f"DOCX-Vorstufe (PDF) fehlgeschlagen: {err_msg}",
                    )
            else:
                staged_pdf_for_docx = candidate_pdf
                if "pdf" in needed_formats:
                    try:
                        _publish_staged_file(candidate_pdf, out_paths["pdf"], options.overwrite_existing)
                        outcomes["pdf"] = FormatOutcome(
                            format="pdf",
                            output_path=out_paths["pdf"],
                            status="ok",
                            engine="libreoffice-draw",
                            message="PDF erfolgreich erstellt.",
                        )
                    except Exception as exc:
                        outcomes["pdf"] = FormatOutcome(
                            format="pdf",
                            output_path=out_paths["pdf"],
                            status="error",
                            engine="libreoffice-draw",
                            message=f"PDF-Ablage fehlgeschlagen: {exc}",
                        )

    # Step 2: Convert staged PDF -> editable Word .docx (optional pdf2docx first, guaranteed LO 2-stage fallback!)
    if "docx" in needed_formats and "docx" not in outcomes and staged_pdf_for_docx is not None:
        if cancel_event is not None and cancel_event.is_set():
            outcomes["docx"] = FormatOutcome(
                format="docx",
                output_path=out_paths["docx"],
                status="cancelled",
                message="Durch Benutzer abgebrochen.",
            )
        else:
            docx_done = False
            used_engine = ""
            candidate_docx = docx_stage / f"{stem}.docx"

            if options.docx_engine in ("auto", "pdf2docx"):
                ok_p2d, detail_p2d = _try_pdf2docx(staged_pdf_for_docx, candidate_docx)
                if ok_p2d:
                    docx_done = True
                    used_engine = "pdf2docx"
                elif options.docx_engine == "pdf2docx":
                    outcomes["docx"] = FormatOutcome(
                        format="docx",
                        output_path=out_paths["docx"],
                        status="error",
                        engine="pdf2docx",
                        message=detail_p2d,
                    )

            if not docx_done and "docx" not in outcomes:
                if candidate_docx.exists():
                    try:
                        candidate_docx.unlink()
                    except OSError:
                        pass
                status_docx, detail_docx = _run_soffice_command(
                    soffice_path=soffice_path,
                    profile_uri=profile_uri,
                    extra_args=[
                        "--infilter=writer_pdf_import",
                        "--convert-to",
                        "docx:Office Open XML Text",
                        "--outdir",
                        str(docx_stage),
                        str(staged_pdf_for_docx),
                    ],
                    timeout_seconds=options.timeout_seconds,
                    cancel_event=cancel_event,
                )
                if status_docx == "cancelled":
                    outcomes["docx"] = FormatOutcome(
                        format="docx",
                        output_path=out_paths["docx"],
                        status="cancelled",
                        engine="libreoffice-writer-pdf-import",
                        message=detail_docx,
                    )
                elif status_docx == "ok" and is_valid_docx_file(candidate_docx):
                    docx_done = True
                    used_engine = "libreoffice-writer-pdf-import"
                else:
                    outcomes["docx"] = FormatOutcome(
                        format="docx",
                        output_path=out_paths["docx"],
                        status="error",
                        engine="libreoffice-writer-pdf-import",
                        message=detail_docx or "LibreOffice erzeugte keine gültige DOCX-Datei.",
                    )

            if docx_done:
                try:
                    _publish_staged_file(candidate_docx, out_paths["docx"], options.overwrite_existing)
                    outcomes["docx"] = FormatOutcome(
                        format="docx",
                        output_path=out_paths["docx"],
                        status="ok",
                        engine=used_engine,
                        message=f"Word-DOCX erfolgreich erstellt ({used_engine}).",
                    )
                except Exception as exc:
                    outcomes["docx"] = FormatOutcome(
                        format="docx",
                        output_path=out_paths["docx"],
                        status="error",
                        engine=used_engine,
                        message=f"DOCX-Ablage fehlgeschlagen: {exc}",
                    )

    # Step 3: Optional ODG export
    if "odg" in needed_formats:
        if cancel_event is not None and cancel_event.is_set():
            outcomes["odg"] = FormatOutcome(
                format="odg",
                output_path=out_paths["odg"],
                status="cancelled",
                message="Durch Benutzer abgebrochen.",
            )
        else:
            status_odg, detail_odg = _run_soffice_command(
                soffice_path=soffice_path,
                profile_uri=profile_uri,
                extra_args=[
                    "--convert-to",
                    "odg:draw8",
                    "--outdir",
                    str(odg_stage),
                    str(item.source_file),
                ],
                timeout_seconds=options.timeout_seconds,
                cancel_event=cancel_event,
            )
            candidate_odg = odg_stage / f"{stem}.odg"
            if status_odg == "cancelled":
                outcomes["odg"] = FormatOutcome(
                    format="odg",
                    output_path=out_paths["odg"],
                    status="cancelled",
                    engine="libreoffice-draw",
                    message=detail_odg,
                )
            elif status_odg == "ok" and is_valid_odg_file(candidate_odg):
                try:
                    _publish_staged_file(candidate_odg, out_paths["odg"], options.overwrite_existing)
                    outcomes["odg"] = FormatOutcome(
                        format="odg",
                        output_path=out_paths["odg"],
                        status="ok",
                        engine="libreoffice-draw",
                        message="ODG erfolgreich erstellt.",
                    )
                except Exception as exc:
                    outcomes["odg"] = FormatOutcome(
                        format="odg",
                        output_path=out_paths["odg"],
                        status="error",
                        engine="libreoffice-draw",
                        message=f"ODG-Ablage fehlgeschlagen: {exc}",
                    )
            else:
                outcomes["odg"] = FormatOutcome(
                    format="odg",
                    output_path=out_paths["odg"],
                    status="error",
                    engine="libreoffice-draw",
                    message=detail_odg or "LibreOffice erzeugte keine gültige ODG-Datei.",
                )

    statuses = [outcomes[f].status for f in formats if f in outcomes]
    if any(s == "cancelled" for s in statuses):
        overall = "cancelled"
    elif any(s == "error" for s in statuses):
        overall = "error"
    elif all(s == "skipped_existing" for s in statuses):
        overall = "skipped_existing"
    else:
        overall = "ok"

    summary_parts = [
        f"{fmt.upper()}: {outcomes[fmt].message or outcomes[fmt].status}"
        for fmt in formats
        if fmt in outcomes
    ]
    return FileConversionResult(
        source_path=item.source_file,
        overall_status=overall,
        outcomes=outcomes,
        message=" | ".join(summary_parts),
        duration_seconds=time.monotonic() - t0,
    )


def convert_batch(
    sources: Sequence[str | Path],
    options: ConversionOptions | None = None,
    on_progress: Callable[[int, int, Path], None] | None = None,
    on_file_done: Callable[[int, int, FileConversionResult], None] | None = None,
    cancel_event: threading.Event | None = None,
    attribute_provider: Callable[[Path], int] | None = None,
) -> BatchConversionReport:
    """Scans all given directories/files and converts every discovered .pub file safely."""
    opts = options or ConversionOptions()
    formats = opts.normalized_formats()
    if not formats:
        raise ValueError("Mindestens ein Ausgabeformat (.docx, .pdf oder .odg) muss gewählt sein.")
    if not opts.in_place and opts.destination_dir is None:
        raise ValueError("Im Modus 'Separater Zielordner' muss ein Zielordner angegeben werden.")

    lo_det = detect_libreoffice(app_root=opts.app_root, manual_path=opts.soffice_path)
    if not lo_det.is_ready or lo_det.soffice_path is None:
        raise FileNotFoundError(
            f"LibreOffice nicht verfügbar ({lo_det.detail}). "
            "Bitte portables Paket verwenden, LibreOffice installieren oder soffice.com auswählen."
        )

    started_at = _utc_now_iso()
    items, scan_warnings = scan_sources(
        sources=sources,
        recursive=opts.recursive,
        allow_odg_input=opts.allow_odg_input,
    )

    results: list[FileConversionResult] = []
    cancelled = False

    if items:
        with tempfile.TemporaryDirectory(prefix="pubrescue-run-") as tmp_dir_str:
            tmp_root = Path(tmp_dir_str)
            profile_dir = tmp_root / "lo-profile"
            profile_dir.mkdir(parents=True, exist_ok=True)
            profile_uri = profile_dir.resolve().as_uri()
            staging_root = tmp_root / "staging"
            staging_root.mkdir(parents=True, exist_ok=True)

            total = len(items)
            for idx, item in enumerate(items, start=1):
                if cancel_event is not None and cancel_event.is_set():
                    cancelled = True
                    break
                if on_progress is not None:
                    on_progress(idx, total, item.source_file)

                res = convert_single_file(
                    item=item,
                    options=opts,
                    soffice_path=lo_det.soffice_path,
                    profile_uri=profile_uri,
                    staging_root=staging_root,
                    cancel_event=cancel_event,
                    attribute_provider=attribute_provider,
                )
                results.append(res)
                if on_file_done is not None:
                    on_file_done(idx, total, res)
                if res.overall_status == "cancelled" or (cancel_event is not None and cancel_event.is_set()):
                    cancelled = True
                    break

    finished_at = _utc_now_iso()
    return BatchConversionReport(
        started_at=started_at,
        finished_at=finished_at,
        libreoffice_path=str(lo_det.soffice_path),
        libreoffice_tier=lo_det.tier,
        in_place=opts.in_place,
        destination_dir=str(opts.destination_dir) if opts.destination_dir else None,
        formats=formats,
        recursive=opts.recursive,
        overwrite_existing=opts.overwrite_existing,
        results=results,
        scan_warnings=scan_warnings,
        cancelled=cancelled,
    )


def write_csv_report(report: BatchConversionReport, target_path: str | Path) -> Path:
    """Writes an Excel-friendly semicolon-delimited UTF-8-BOM CSV report."""
    out = Path(target_path).resolve()
    out.parent.mkdir(parents=True, exist_ok=True)
    fieldnames = [
        "Publisher-Datei",
        "Gesamtstatus",
        "DOCX-Datei",
        "DOCX-Status",
        "PDF-Datei",
        "PDF-Status",
        "ODG-Datei",
        "ODG-Status",
        "Dauer_Sekunden",
        "Hinweis",
    ]
    with out.open("w", encoding="utf-8-sig", newline="") as fh:
        writer = csv.DictWriter(fh, fieldnames=fieldnames, delimiter=";")
        writer.writeheader()
        for r in report.results:
            docx_out = r.outcomes.get("docx")
            pdf_out = r.outcomes.get("pdf")
            odg_out = r.outcomes.get("odg")
            writer.writerow(
                {
                    "Publisher-Datei": str(r.source_path),
                    "Gesamtstatus": r.overall_status,
                    "DOCX-Datei": str(docx_out.output_path) if docx_out else "",
                    "DOCX-Status": docx_out.status if docx_out else "nicht gewählt",
                    "PDF-Datei": str(pdf_out.output_path) if pdf_out else "",
                    "PDF-Status": pdf_out.status if pdf_out else "nicht gewählt",
                    "ODG-Datei": str(odg_out.output_path) if odg_out else "",
                    "ODG-Status": odg_out.status if odg_out else "nicht gewählt",
                    "Dauer_Sekunden": f"{r.duration_seconds:.2f}",
                    "Hinweis": r.message,
                }
            )
    report.csv_report_path = str(out)
    return out


def write_json_report(report: BatchConversionReport, target_path: str | Path) -> Path:
    """Writes the structured UTF-8 JSON batch report."""
    out = Path(target_path).resolve()
    out.parent.mkdir(parents=True, exist_ok=True)
    report.json_report_path = str(out)
    serialized = json.dumps(report.to_dict(), ensure_ascii=False, indent=2) + "\n"
    out.write_text(serialized, encoding="utf-8")
    return out
