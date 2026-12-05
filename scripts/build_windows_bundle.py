#!/usr/bin/env python3
"""Builds the self-contained Windows distribution bundle for PublisherRescue / PUB-Rettung 2.0.

Features:
- Compiles standalone PySide6 GUI/CLI executable (app/PUB-Rettung/PUB-Rettung.exe) via PyInstaller
  so end users do NOT need Python installed.
- Optionally bundles a folder-based portable LibreOffice copy into runtime/libreoffice/
  (--bundle-local-libreoffice) with its own isolated Data/settings UserInstallation profile!
- Optionally copies or downloads the official LibreOffice Windows x86-64 offline MSI installer
  into installer/ (--installer-file <path> or --download-installer).
- Includes pure-ASCII launchers (START-PUB-RETTUNG.bat, START.bat, Start-PUB-Rettung.cmd)
  and full MIT / LGPL-3.0 / MPL-2.0 license notices.
"""

from __future__ import annotations

import argparse
import configparser
import hashlib
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
import urllib.request
import zipfile

CREATE_NO_WINDOW = 0x08000000 if os.name == "nt" else 0
REPO_ROOT = Path(__file__).resolve().parent.parent

ROOT_FILES_TO_COPY = (
    "START.bat",
    "Start-PUB-Rettung.cmd",
    "PUB-Rettung.ps1",
    "PubRettung.Core.ps1",
    "Convert-Publisher.ps1",
    "README.md",
    "ANLEITUNG.txt",
    "CHANGELOG.md",
    "SKILL.md",
    "llms.txt",
    "llm.txt",
    "LICENSE",
    "NOTICE",
    "THIRD_PARTY_LICENSES.txt",
)

OFFICIAL_LO_STABLE_INDEX = "https://download.documentfoundation.org/libreoffice/stable/"


def _run_checked(cmd: list[str], cwd: Path | None = None) -> None:
    print(f"  > {' '.join(cmd)}")
    res = subprocess.run(cmd, cwd=str(cwd) if cwd else None, creationflags=CREATE_NO_WINDOW)
    if res.returncode != 0:
        raise RuntimeError(f"Befehl fehlgeschlagen (Exit {res.returncode}): {' '.join(cmd)}")


def _ensure_build_venv(venv_dir: Path) -> Path:
    venv_dir = venv_dir.resolve()
    py_exe = venv_dir / ("Scripts/python.exe" if os.name == "nt" else "bin/python")
    if not py_exe.is_file():
        print(f"[Build] Erstelle isoliertes Build-venv unter {venv_dir} ...")
        venv_dir.parent.mkdir(parents=True, exist_ok=True)
        _run_checked([sys.executable, "-m", "venv", str(venv_dir)])

    check = subprocess.run(
        [str(py_exe), "-c", "import PySide6, PyInstaller"],
        capture_output=True,
        creationflags=CREATE_NO_WINDOW,
    )
    if check.returncode != 0:
        print("[Build] Installiere PySide6 und PyInstaller im Build-venv ...")
        _run_checked([str(py_exe), "-m", "pip", "install", "--upgrade", "pip"])
        _run_checked([str(py_exe), "-m", "pip", "install", "PySide6>=6.5.0", "pyinstaller>=6.0.0"])
    return py_exe


def _build_pyinstaller_app(repo_root: Path, output_bundle_dir: Path, build_venv_dir: Path) -> Path:
    py_exe = _ensure_build_venv(build_venv_dir)
    work_dir = build_venv_dir.parent / "pyinstaller-work"
    dist_stage = build_venv_dir.parent / "pyinstaller-dist"
    if dist_stage.exists():
        shutil.rmtree(dist_stage, ignore_errors=True)
    work_dir.mkdir(parents=True, exist_ok=True)
    dist_stage.mkdir(parents=True, exist_ok=True)

    spec_file = repo_root / "PUB-Rettung.spec"
    print("[Build] Kompiliere eigenständige PUB-Rettung.exe mit PyInstaller ...")
    _run_checked(
        [
            str(py_exe),
            "-m",
            "PyInstaller",
            str(spec_file),
            "--noconfirm",
            "--workpath",
            str(work_dir),
            "--distpath",
            str(dist_stage),
        ],
        cwd=repo_root,
    )

    built_app = dist_stage / "PUB-Rettung"
    target_app = output_bundle_dir / "app" / "PUB-Rettung"
    if target_app.exists():
        shutil.rmtree(target_app)
    target_app.parent.mkdir(parents=True, exist_ok=True)
    shutil.copytree(built_app, target_app)
    return target_app / ("PUB-Rettung.exe" if os.name == "nt" else "PUB-Rettung")


def _copy_directory_fast(src: Path, dst: Path) -> None:
    """Uses multithreaded robocopy on Windows for fast large-tree copies (e.g. LibreOffice)."""
    dst.mkdir(parents=True, exist_ok=True)
    if os.name == "nt":
        robocopy = Path(os.environ.get("WINDIR", r"C:\Windows")) / "System32" / "robocopy.exe"
        if robocopy.is_file():
            res = subprocess.run(
                [
                    str(robocopy),
                    str(src),
                    str(dst),
                    "/E",
                    "/MT:16",
                    "/NFL",
                    "/NDL",
                    "/NJH",
                    "/NJS",
                    "/NP",
                    "/R:2",
                    "/W:1",
                ],
                capture_output=True,
                creationflags=CREATE_NO_WINDOW,
            )
            # Robocopy exit codes 0..7 indicate success!
            if res.returncode < 8:
                return
    shutil.copytree(src, dst, dirs_exist_ok=True)


def _configure_portable_bootstrap_ini(lo_dest: Path) -> None:
    """Configures bootstrap.ini so runtime/libreoffice uses its own local Data/settings profile."""
    data_settings = lo_dest / "Data" / "settings"
    data_settings.mkdir(parents=True, exist_ok=True)
    bootstrap_ini = lo_dest / "program" / "bootstrap.ini"
    if not bootstrap_ini.is_file():
        return

    raw_text = bootstrap_ini.read_text(encoding="utf-8", errors="replace")
    cfg = configparser.RawConfigParser()
    cfg.optionxform = str  # preserve exact key casing!
    cfg.read_string(raw_text)
    if not cfg.has_section("Bootstrap"):
        cfg.add_section("Bootstrap")
    cfg.set("Bootstrap", "UserInstallation", "$ORIGIN/../Data/settings")
    with bootstrap_ini.open("w", encoding="utf-8", newline="\r\n") as fh:
        cfg.write(fh, space_around_delimiters=False)


def bundle_local_libreoffice(source_lo_dir: Path, output_bundle_dir: Path) -> Path:
    source_lo_dir = source_lo_dir.resolve()
    soffice_com = source_lo_dir / "program" / "soffice.com"
    soffice_exe = source_lo_dir / "program" / "soffice.exe"
    if not soffice_com.is_file() and not soffice_exe.is_file():
        raise FileNotFoundError(f"Keine gültige LibreOffice-Installation unter {source_lo_dir} gefunden.")

    dest_lo = output_bundle_dir / "runtime" / "libreoffice"
    existing_soffice = dest_lo / "program" / "soffice.com"
    if existing_soffice.is_file():
        print(f"[Bundle] Vorhandene portable LibreOffice-Laufzeit wiederverwendet: {existing_soffice}")
        _configure_portable_bootstrap_ini(dest_lo)
        return existing_soffice
    print(f"[Bundle] Kopiere lokale LibreOffice-Laufzeit nach {dest_lo} ...")
    _copy_directory_fast(source_lo_dir, dest_lo)
    _configure_portable_bootstrap_ini(dest_lo)
    return dest_lo / "program" / ("soffice.com" if (dest_lo / "program" / "soffice.com").is_file() else "soffice.exe")


def _discover_latest_official_msi_url() -> tuple[str, str]:
    """Resolves the latest stable Windows x86_64 MSI URL from download.documentfoundation.org."""
    req = urllib.request.Request(OFFICIAL_LO_STABLE_INDEX, headers={"User-Agent": "PublisherRescue-BundleBuilder/2.0"})
    with urllib.request.urlopen(req, timeout=30) as resp:
        html = resp.read().decode("utf-8", errors="replace")
    versions = re.findall(r'href="(\d+\.\d+\.\d+)/"', html)
    if not versions:
        raise RuntimeError("Konnte keine stabile LibreOffice-Version auf download.documentfoundation.org ermitteln.")
    versions.sort(key=lambda v: [int(x) for x in v.split(".")])
    ver = versions[-1]

    win_dir_url = f"{OFFICIAL_LO_STABLE_INDEX}{ver}/win/x86_64/"
    req2 = urllib.request.Request(win_dir_url, headers={"User-Agent": "PublisherRescue-BundleBuilder/2.0"})
    with urllib.request.urlopen(req2, timeout=30) as resp2:
        win_html = resp2.read().decode("utf-8", errors="replace")
    msi_matches = re.findall(r'href="(LibreOffice_[\d.]+_Win_x86-64\.msi)"', win_html)
    if not msi_matches:
        raise RuntimeError(f"Keine MSI-Datei unter {win_dir_url} gefunden.")
    filename = msi_matches[0]
    return (f"{win_dir_url}{filename}", filename)


def compute_file_sha256(file_path: Path) -> str:
    """Computes the lowercase SHA-256 hex digest of a file in 1 MiB chunks."""
    digest = hashlib.sha256()
    with file_path.open("rb") as fh:
        while True:
            chunk = fh.read(1024 * 1024)
            if not chunk:
                break
            digest.update(chunk)
    return digest.hexdigest().lower()


def verify_file_sha256(file_path: Path, expected_sha256: str) -> str:
    """Verifies a file's SHA-256 against an expected 64-char hex digest; raises RuntimeError on mismatch."""
    clean_expected = expected_sha256.strip().lower()
    if not re.fullmatch(r"[0-9a-f]{64}", clean_expected):
        raise ValueError(f"Ungültiges erwartetes SHA256-Format: {expected_sha256!r}")
    actual = compute_file_sha256(file_path)
    if actual != clean_expected:
        raise RuntimeError(
            f"SHA256-Integritätsprüfung fehlgeschlagen für {file_path.name}: "
            f"erwartet {clean_expected}, gemessen {actual}."
        )
    return actual


def _fetch_official_msi_sha256(msi_url: str) -> str:
    """Downloads and parses the official .msi.sha256 checksum from download.documentfoundation.org."""
    sha_url = f"{msi_url}.sha256"
    req = urllib.request.Request(sha_url, headers={"User-Agent": "PublisherRescue-BundleBuilder/2.0"})
    with urllib.request.urlopen(req, timeout=30) as resp:
        text = resp.read().decode("utf-8", errors="replace")
    match = re.search(r"\b([0-9a-fA-F]{64})\b", text)
    if not match:
        raise RuntimeError(f"Konnte keinen gültigen SHA256-Hash aus {sha_url} lesen.")
    return match.group(1).lower()


def _msi_url_for_cached_filename(filename: str) -> str | None:
    match = re.match(r"^LibreOffice_(\d+\.\d+\.\d+(?:\.\d+)?)_Win_x86-64\.msi$", filename)
    if not match:
        return None
    ver_parts = match.group(1).split(".")
    # Document Foundation stable directories use 3-part versions (e.g. 26.8.3)
    ver_dir = ".".join(ver_parts[:3])
    return f"{OFFICIAL_LO_STABLE_INDEX}{ver_dir}/win/x86_64/{filename}"


def download_official_installer(installer_dir: Path, skip_sha256: bool = False) -> Path:
    installer_dir.mkdir(parents=True, exist_ok=True)
    existing = sorted(installer_dir.glob("LibreOffice_*_Win_x86-64.msi"))
    if existing and existing[-1].stat().st_size > 50 * 1024 * 1024:
        cached = existing[-1]
        if skip_sha256:
            print(f"[Installer] Vorhandener Offline-Installer wiederverwendet (--skip-sha256): {cached}")
            return cached
        sidecar = cached.with_name(cached.name + ".sha256")
        expected_hash: str | None = None
        cached_url = _msi_url_for_cached_filename(cached.name)
        if cached_url:
            try:
                expected_hash = _fetch_official_msi_sha256(cached_url)
                sidecar.write_text(f"{expected_hash}  {cached.name}\n", encoding="utf-8")
            except Exception as exc:
                if sidecar.is_file():
                    m = re.search(r"\b([0-9a-fA-F]{64})\b", sidecar.read_text(encoding="utf-8", errors="replace"))
                    if m:
                        expected_hash = m.group(1).lower()
                if expected_hash is None:
                    raise RuntimeError(
                        f"SHA256-Hash für gecachten Installer {cached.name} konnte nicht abgerufen werden ({exc}). "
                        "Nutze --skip-sha256 nur falls bewusst offline gebaut wird."
                    ) from exc
        if expected_hash:
            verify_file_sha256(cached, expected_hash)
            print(f"[Installer] Vorhandener Offline-Installer SHA256-verifiziert ({expected_hash[:12]}...): {cached}")
            return cached

    url, filename = _discover_latest_official_msi_url()
    expected_sha: str | None = None
    if not skip_sha256:
        expected_sha = _fetch_official_msi_sha256(url)
        print(f"[Installer] Offizieller SHA256-Hash geladen: {expected_sha}")

    dest = installer_dir / filename
    tmp = installer_dir / (filename + ".part")
    print(f"[Installer] Lade offiziellen Offline-Installer herunter: {url}")
    req = urllib.request.Request(url, headers={"User-Agent": "PublisherRescue-BundleBuilder/2.0"})
    with urllib.request.urlopen(req, timeout=120) as resp, tmp.open("wb") as fh:
        shutil.copyfileobj(resp, fh, length=1024 * 1024)
    if tmp.stat().st_size < 50 * 1024 * 1024:
        tmp.unlink(missing_ok=True)
        raise RuntimeError("Heruntergeladener MSI-Installer ist unerwartet klein.")
    if expected_sha is not None:
        try:
            verify_file_sha256(tmp, expected_sha)
        except Exception:
            tmp.unlink(missing_ok=True)
            raise
        dest.with_name(filename + ".sha256").write_text(f"{expected_sha}  {filename}\n", encoding="utf-8")
        print(f"[Installer] SHA256-Integrität bestätigt: {expected_sha}")
    os.replace(tmp, dest)
    return dest


def _write_ascii_bundle_launcher(output_bundle_dir: Path) -> Path:
    launcher = output_bundle_dir / "START-PUB-RETTUNG.bat"
    content = (
        "@echo off\r\n"
        "cd /d \"%~dp0\"\r\n"
        "call \"%~dp0Start-PUB-Rettung.cmd\" %*\r\n"
        "exit /b %ERRORLEVEL%\r\n"
    )
    launcher.write_bytes(content.encode("ascii"))
    return launcher


def _write_installer_readme(installer_dir: Path) -> None:
    installer_dir.mkdir(parents=True, exist_ok=True)
    readme = installer_dir / "README-INSTALLER.txt"
    readme.write_text(
        "PUB-Rettung 2.0 - LibreOffice Mitlieferung (Portable & Offline-Installer)\n"
        "=========================================================================\n\n"
        "1. PORTABLE LAUFZEIT (EMPFOHLEN - SOFORT STARTKLAR OHNE INSTALLATION):\n"
        "   Liegt im Nachbarordner '..\\runtime\\libreoffice\\program\\soffice.com'\n"
        "   eine portable LibreOffice-Kopie bei, nutzt PUB-Rettung diese vollautomatisch\n"
        "   ohne jede Installation am System.\n\n"
        "2. OFFLINE-INSTALLER (FALLBACK FUER SYSTEMWEITE INSTALLATION):\n"
        "   Liegt in diesem Ordner ('installer\\') eine offizielle Datei\n"
        "   'LibreOffice_*_Win_x86-64.msi' oder 'LibreOfficePortable*.paf.exe',\n"
        "   zeigt PUB-Rettung automatisch einen 1-Klick-Installationsbutton an,\n"
        "   sofern noch kein LibreOffice erkannt wurde.\n",
        encoding="utf-8",
    )


def create_zip_archive(source_dir: Path, zip_path: Path) -> Path:
    print(f"[ZIP] Erstelle Archiv {zip_path} (ZIP_DEFLATED compresslevel=1 fuer schnelles Packen) ...")
    zip_path.parent.mkdir(parents=True, exist_ok=True)
    tmp_zip = zip_path.with_suffix(".zip.part")
    with zipfile.ZipFile(tmp_zip, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=1) as zf:
        for root, dirs, files in os.walk(source_dir):
            dirs.sort()
            for fname in sorted(files):
                abs_file = Path(root) / fname
                rel_arc = Path(source_dir.name) / abs_file.relative_to(source_dir)
                zf.write(abs_file, arcname=rel_arc.as_posix())
    os.replace(tmp_zip, zip_path)
    return zip_path


def build_bundle(
    output_dir: Path,
    build_venv_dir: Path,
    skip_pyinstaller: bool = False,
    do_bundle_local_lo: bool = False,
    libreoffice_source: Path | None = None,
    installer_file: Path | None = None,
    do_download_installer: bool = False,
    skip_sha256: bool = False,
    do_zip: bool = False,
) -> dict:
    output_dir = output_dir.resolve()
    output_dir.mkdir(parents=True, exist_ok=True)

    # 1. Copy root scripts, docs, and licenses
    for rel_name in ROOT_FILES_TO_COPY:
        src = REPO_ROOT / rel_name
        if src.is_file():
            shutil.copy2(src, output_dir / rel_name)

    # Copy Python source package for Dual-Use transparency & scriptability
    pkg_dst = output_dir / "pub_rescue"
    if pkg_dst.exists():
        shutil.rmtree(pkg_dst)
    shutil.copytree(
        REPO_ROOT / "pub_rescue",
        pkg_dst,
        ignore=shutil.ignore_patterns("__pycache__", "*.pyc"),
    )

    launcher_path = _write_ascii_bundle_launcher(output_dir)
    _write_installer_readme(output_dir / "installer")

    exe_path: Path | None = None
    if not skip_pyinstaller:
        exe_path = _build_pyinstaller_app(REPO_ROOT, output_dir, build_venv_dir)

    portable_soffice: Path | None = None
    if do_bundle_local_lo:
        lo_src = libreoffice_source or Path(os.environ.get("ProgramFiles", r"C:\Program Files")) / "LibreOffice"
        portable_soffice = bundle_local_libreoffice(lo_src, output_dir)

    bundled_installer: Path | None = None
    if installer_file is not None:
        src_inst = installer_file.resolve()
        if not src_inst.is_file():
            raise FileNotFoundError(f"Angegebene Installer-Datei nicht gefunden: {src_inst}")
        bundled_installer = output_dir / "installer" / src_inst.name
        shutil.copy2(src_inst, bundled_installer)
    elif do_download_installer:
        bundled_installer = download_official_installer(output_dir / "installer", skip_sha256=skip_sha256)

    zip_out: Path | None = None
    if do_zip:
        zip_out = create_zip_archive(output_dir, output_dir.with_suffix(".zip"))

    total_bytes = sum(
        (Path(r) / f).stat().st_size
        for r, _, files in os.walk(output_dir)
        for f in files
    )
    summary = {
        "bundle_dir": str(output_dir),
        "launcher": str(launcher_path),
        "exe_path": str(exe_path) if exe_path else None,
        "portable_soffice": str(portable_soffice) if portable_soffice else None,
        "bundled_installer": str(bundled_installer) if bundled_installer else None,
        "zip_path": str(zip_out) if zip_out else None,
        "bundle_size_mb": round(total_bytes / (1024 * 1024), 1),
    }
    print("\n[Fertig] Bundle erfolgreich erstellt:")
    for k, v in summary.items():
        print(f"  {k}: {v}")
    return summary


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Erstellt das Windows-Komplettpaket für PUB-Rettung 2.0.")
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=REPO_ROOT / "dist" / "PUB-Rettung-Windows-Complete",
        help="Zielordner für das fertige Bundle.",
    )
    parser.add_argument(
        "--build-venv",
        type=Path,
        default=Path(tempfile.gettempdir()) / "pubrescue-build-venv",
        help="Pfad für das isolierte PyInstaller-Build-venv.",
    )
    parser.add_argument("--skip-pyinstaller", action="store_true", help="Überspringt den PyInstaller-EXE-Build.")
    parser.add_argument(
        "--bundle-local-libreoffice",
        action="store_true",
        help="Kopiert eine lokale LibreOffice-Installation als eigenständige portable Laufzeit nach runtime/libreoffice/.",
    )
    parser.add_argument(
        "--libreoffice-source",
        type=Path,
        default=None,
        help="Optionaler Quellpfad einer lokalen LibreOffice-Installation (Standard: C:\\Program Files\\LibreOffice).",
    )
    parser.add_argument(
        "--installer-file",
        type=Path,
        default=None,
        help="Kopiert eine lokale LibreOffice-Installer-Datei (.msi / .paf.exe) nach installer/.",
    )
    parser.add_argument(
        "--download-installer",
        action="store_true",
        help="Lädt den offiziellen LibreOffice-Windows-x86-64-MSI-Offline-Installer nach installer/ herunter.",
    )
    parser.add_argument(
        "--skip-sha256",
        action="store_true",
        help="Überspringt die strikte SHA256-Prüfsummenprüfung beim Offline-MSI-Cache (nur für reine Offline-Builds).",
    )
    parser.add_argument("--zip", action="store_true", help="Erzeugt zusätzlich ein .zip-Archiv neben dem Bundle-Ordner.")
    args = parser.parse_args(argv)

    build_bundle(
        output_dir=args.output_dir,
        build_venv_dir=args.build_venv,
        skip_pyinstaller=args.skip_pyinstaller,
        do_bundle_local_lo=args.bundle_local_libreoffice,
        libreoffice_source=args.libreoffice_source,
        installer_file=args.installer_file,
        do_download_installer=args.download_installer,
        skip_sha256=args.skip_sha256,
        do_zip=args.zip,
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
