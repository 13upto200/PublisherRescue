"""Comprehensive unit, safety, LibreOffice detection, and real headless E2E conversion tests."""

from __future__ import annotations

import hashlib
import json
from pathlib import Path
import shutil
import subprocess
import sys

import pytest

from pub_rescue import (
    FILE_ATTRIBUTE_OFFLINE,
    FILE_ATTRIBUTE_RECALL_ON_DATA_ACCESS,
    FILE_ATTRIBUTE_RECALL_ON_OPEN,
    ConversionOptions,
    convert_batch,
    detect_libreoffice,
    extract_docx_plain_text,
    has_cloud_placeholder_attributes,
    inspect_input_file,
    is_valid_docx_file,
    is_valid_odg_file,
    is_valid_pdf_file,
    resolve_output_paths,
    scan_sources,
    write_csv_report,
    write_json_report,
)
from pub_rescue.fixtures import create_dummy_ole2_pub_header_file, create_sample_odg_fixture

REPO_ROOT = Path(__file__).resolve().parent.parent


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def test_ascii_pure_starters_and_pep639_metadata() -> None:
    """Verifies pure 7-bit ASCII .bat/.cmd starters, PEP-639 license without License classifiers, and zero PyQt6."""
    for rel in ("START.bat", "Start-PUB-Rettung.cmd", "scripts/build_windows_bundle.bat"):
        target = REPO_ROOT / rel
        assert target.is_file(), f"Starter fehlt: {rel}"
        raw = target.read_bytes()
        non_ascii = [b for b in raw if b >= 0x80]
        assert not non_ascii, f"{rel} enthält Nicht-ASCII-Bytes: {non_ascii[:5]}"
        text = raw.decode("ascii")
        assert "—" not in text and "–" not in text

    pyproject_text = (REPO_ROOT / "pyproject.toml").read_text(encoding="utf-8")
    assert 'license = "MIT"' in pyproject_text
    assert "License ::" not in pyproject_text

    for py_file in (REPO_ROOT / "pub_rescue").rglob("*.py"):
        src = py_file.read_text(encoding="utf-8")
        assert "PyQt6" not in src, f"Verbotener PyQt6-Verweis in {py_file.name}"
        assert "pyqtSignal" not in src


def test_recursive_multifolder_scan_and_deduplication(tmp_path: Path) -> None:
    """Scans multiple folders recursively, skips ~$ lock files, and deduplicates overlapping roots."""
    dir_a = tmp_path / "Vereine"
    dir_b = tmp_path / "Archiv"
    nested = dir_a / "2026" / "Sommer"

    p1 = create_dummy_ole2_pub_header_file(dir_a / "Plakat.pub")
    p2 = create_dummy_ole2_pub_header_file(nested / "Einladung.pub")
    p3 = create_dummy_ole2_pub_header_file(dir_b / "Chronik.pub")
    # Lock/temp file and unrelated file must be ignored
    create_dummy_ole2_pub_header_file(nested / "~$Einladung.pub")
    (dir_b / "Notiz.txt").write_text("ignore", encoding="utf-8")

    # Pass overlapping roots (dir_a and nested) + dir_b
    items, warnings = scan_sources([dir_a, nested, dir_b], recursive=True)
    assert not warnings
    found_paths = [it.source_file for it in items]
    assert found_paths == [p1.resolve(), p2.resolve(), p3.resolve()]

    # Non-recursive mode finds only top-level files
    flat_items, _ = scan_sources([dir_a, dir_b], recursive=False)
    assert [it.source_file for it in flat_items] == [p1.resolve(), p3.resolve()]


def test_inplace_and_separate_output_path_resolution(tmp_path: Path) -> None:
    """Resolves In-Place outputs directly next to mother .pub file and preserves tree in separate mode."""
    dir_a = tmp_path / "KundeA"
    dir_b = tmp_path / "KundeB"
    f_a = create_dummy_ole2_pub_header_file(dir_a / "Flyer" / "Fest.pub")
    create_dummy_ole2_pub_header_file(dir_b / "Flyer" / "Fest.pub")

    items, _ = scan_sources([dir_a, dir_b], recursive=True)
    assert len(items) == 2

    # Default In-Place (.docx + .pdf right next to mother file!)
    inplace_opts = ConversionOptions()
    assert inplace_opts.in_place is True
    assert inplace_opts.normalized_formats() == ("docx", "pdf")

    out_a = resolve_output_paths(items[0], inplace_opts)
    assert out_a["docx"] == f_a.parent / "Fest.docx"
    assert out_a["pdf"] == f_a.parent / "Fest.pdf"
    assert "odg" not in out_a

    # Separate destination folder across multiple roots avoids filename collisions!
    dest = tmp_path / "Export"
    sep_opts = ConversionOptions(formats=("docx", "pdf", "odg"), in_place=False, destination_dir=dest)
    sep_a = resolve_output_paths(items[0], sep_opts)
    sep_b = resolve_output_paths(items[1], sep_opts)
    assert sep_a["docx"] == (dest / "KundeA" / "Flyer" / "Fest.docx").resolve()
    assert sep_b["docx"] == (dest / "KundeB" / "Flyer" / "Fest.docx").resolve()
    assert sep_a["odg"] == (dest / "KundeA" / "Flyer" / "Fest.odg").resolve()


def test_destination_collision_disambiguation_for_same_leaf_dirs_and_single_files(tmp_path: Path) -> None:
    """Prevents --destination collisions for identical folder leaf names and multi-folder single files."""
    dest = tmp_path / "Ziel"
    sep_opts = ConversionOptions(formats=("docx", "pdf"), in_place=False, destination_dir=dest)

    # Case A: Two directories sharing the exact same leaf name ('Archiv')
    arch_1 = tmp_path / "Mandant1" / "Archiv"
    arch_2 = tmp_path / "Mandant2" / "Archiv"
    create_dummy_ole2_pub_header_file(arch_1 / "Bericht.pub")
    create_dummy_ole2_pub_header_file(arch_2 / "Bericht.pub")

    items_same_leaf, _ = scan_sources([arch_1, arch_2], recursive=True)
    assert len(items_same_leaf) == 2
    out_1 = resolve_output_paths(items_same_leaf[0], sep_opts)
    out_2 = resolve_output_paths(items_same_leaf[1], sep_opts)
    assert out_1["docx"] != out_2["docx"]
    assert out_1["pdf"] != out_2["pdf"]
    assert "Mandant1_Archiv_" in str(out_1["docx"])
    assert "Mandant2_Archiv_" in str(out_2["docx"])

    # Case B: Multiple individual .pub files passed directly from different directories
    single_1 = create_dummy_ole2_pub_header_file(tmp_path / "Abt1" / "Flyer.pub")
    single_2 = create_dummy_ole2_pub_header_file(tmp_path / "Abt2" / "Flyer.pub")
    items_singles, _ = scan_sources([single_1, single_2], recursive=True)
    assert len(items_singles) == 2
    s_out_1 = resolve_output_paths(items_singles[0], sep_opts)
    s_out_2 = resolve_output_paths(items_singles[1], sep_opts)
    assert s_out_1["docx"] == (dest / "Abt1" / "Flyer.docx").resolve()
    assert s_out_2["docx"] == (dest / "Abt2" / "Flyer.docx").resolve()

    # Case C: Multiple individual .pub files whose parent folders ALSO share the same leaf name
    same_parent_1 = create_dummy_ole2_pub_header_file(tmp_path / "StandortNord" / "2026" / "Plakat.pub")
    same_parent_2 = create_dummy_ole2_pub_header_file(tmp_path / "StandortSued" / "2026" / "Plakat.pub")
    items_same_parent, _ = scan_sources([same_parent_1, same_parent_2], recursive=True)
    sp_out_1 = resolve_output_paths(items_same_parent[0], sep_opts)
    sp_out_2 = resolve_output_paths(items_same_parent[1], sep_opts)
    assert sp_out_1["docx"] != sp_out_2["docx"]


def test_bundle_msi_sha256_verification_and_cli_launcher_contract(tmp_path: Path) -> None:
    """Verifies strict SHA256 validation in build_windows_bundle.py and synchronous CLI launcher contract."""
    sys.path.insert(0, str(REPO_ROOT / "scripts"))
    import build_windows_bundle  # type: ignore[import-not-found]

    dummy_msi = tmp_path / "LibreOffice_26.8.3_Win_x86-64.msi"
    dummy_msi.write_bytes(b"TEST-MSI-BINARY-CONTENT")
    real_digest = hashlib.sha256(b"TEST-MSI-BINARY-CONTENT").hexdigest()

    assert build_windows_bundle.verify_file_sha256(dummy_msi, real_digest.upper()) == real_digest
    with pytest.raises(RuntimeError, match="SHA256"):
        build_windows_bundle.verify_file_sha256(dummy_msi, "0" * 64)

    skill_text = (REPO_ROOT / "SKILL.md").read_text(encoding="utf-8")
    assert "PUB-Rettung-CLI.exe" in skill_text

    cmd_text = (REPO_ROOT / "Start-PUB-Rettung.cmd").read_text(encoding="ascii")
    assert 'PUB-Rettung-CLI.exe" %*' in cmd_text
    assert 'start "" "%~dp0app\\PUB-Rettung\\PUB-Rettung.exe" %*' not in cmd_text

    if sys.platform.startswith("win"):
        empty_dir = tmp_path / "EmptyScanDir"
        empty_dir.mkdir()
        r_cmd = subprocess.run(
            ["cmd.exe", "/c", str(REPO_ROOT / "Start-PUB-Rettung.cmd"), "scan", str(empty_dir), "--json"],
            capture_output=True,
            text=True,
            encoding="utf-8",
            timeout=30,
        )
        assert r_cmd.returncode in (2, 3), f"Expected exit 2 or 3, got {r_cmd.returncode}: {r_cmd.stderr}"
        payload = json.loads(r_cmd.stdout)
        reported_exit = payload.get("exit_code", payload.get("summary", {}).get("exit_code"))
        assert reported_exit == r_cmd.returncode

        r_det = subprocess.run(
            [
                "cmd.exe",
                "/c",
                str(REPO_ROOT / "Start-PUB-Rettung.cmd"),
                "detect-lo",
                "--app-root",
                str(empty_dir),
                "--no-system",
                "--json",
            ],
            capture_output=True,
            text=True,
            encoding="utf-8",
            timeout=30,
        )
        assert r_det.returncode == 2, f"Expected exit 2, got {r_det.returncode}: {r_det.stderr}"
        det_payload = json.loads(r_det.stdout)
        assert det_payload["status"] == "missing" and det_payload["is_ready"] is False


def test_cloud_only_placeholder_and_signature_gates(tmp_path: Path) -> None:
    """Flags Cloud-Only OneDrive placeholders without reading bytes and rejects non-OLE2 .pub files."""
    cloud_pub = tmp_path / "CloudOnly.pub"
    # Deliberately write plain text: if inspect_input_file opened the file first, it would say invalid_signature!
    cloud_pub.write_text("unhydrated placeholder stub", encoding="utf-8")

    for flag in (
        FILE_ATTRIBUTE_OFFLINE,
        FILE_ATTRIBUTE_RECALL_ON_OPEN,
        FILE_ATTRIBUTE_RECALL_ON_DATA_ACCESS,
    ):
        assert has_cloud_placeholder_attributes(flag) is True
        state, msg = inspect_input_file(cloud_pub, attribute_provider=lambda _p, f=flag: f)
        assert state == "cloud_only"
        assert "Cloud-Only" in msg

    assert has_cloud_placeholder_attributes(0x20) is False  # normal FILE_ATTRIBUTE_ARCHIVE

    fake_pub = tmp_path / "RenamedText.pub"
    fake_pub.write_text("not a real publisher file", encoding="utf-8")
    state_fake, _ = inspect_input_file(fake_pub, attribute_provider=lambda _p: 0)
    assert state_fake == "invalid_signature"

    valid_header_pub = create_dummy_ole2_pub_header_file(tmp_path / "HeaderOk.pub")
    state_ok, _ = inspect_input_file(valid_header_pub, attribute_provider=lambda _p: 0)
    assert state_ok == "ok"


def test_4_stage_libreoffice_detection_priority(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    """Verifies strict priority: Manual > Portable (in app_root) > System > Bundled Installer > Missing."""
    monkeypatch.delenv("PUB_RESCUE_SOFFICE", raising=False)
    app_dir = tmp_path / "bundle"
    app_dir.mkdir()

    fake_sys_dir = tmp_path / "sys_lo" / "program"
    fake_sys_dir.mkdir(parents=True)
    fake_sys_soffice = fake_sys_dir / "soffice.com"
    fake_sys_soffice.write_bytes(b"MZ-SYS")

    # 1. Nothing in app_dir, system disabled -> missing
    det_missing = detect_libreoffice(app_root=app_dir, include_system=False)
    assert det_missing.tier == "missing"
    assert det_missing.status == "missing"
    assert det_missing.is_ready is False

    # 2. Add offline MSI installer in app_dir/installer/ (no portable, system disabled) -> installer_ready!
    inst_dir = app_dir / "installer"
    inst_dir.mkdir()
    msi_file = inst_dir / "LibreOffice_26.8.0_Win_x86-64.msi"
    msi_file.write_bytes(b"MSI-DUMMY")

    det_inst = detect_libreoffice(app_root=app_dir, include_system=False)
    assert det_inst.tier == "installer"
    assert det_inst.status == "installer_ready"
    assert det_inst.installer_path == msi_file.resolve()
    assert det_inst.is_ready is False

    # 3. Enable system candidate -> System wins over Installer!
    det_sys = detect_libreoffice(
        app_root=app_dir,
        include_system=True,
        system_candidates=[fake_sys_soffice],
    )
    assert det_sys.tier == "system"
    assert det_sys.is_ready is True
    assert det_sys.soffice_path == fake_sys_soffice.resolve()
    assert det_sys.installer_path == msi_file.resolve()

    # 4. Add portable runtime in app_dir/runtime/libreoffice/program/soffice.com -> Portable wins over System!
    port_soffice = app_dir / "runtime" / "libreoffice" / "program" / "soffice.com"
    port_soffice.parent.mkdir(parents=True)
    port_soffice.write_bytes(b"MZ-PORTABLE")
    (app_dir / "runtime" / "libreoffice" / "Data" / "settings").mkdir(parents=True)

    det_port = detect_libreoffice(
        app_root=app_dir,
        include_system=True,
        system_candidates=[fake_sys_soffice],
    )
    assert det_port.tier == "portable"
    assert det_port.is_ready is True
    assert det_port.soffice_path == port_soffice.resolve()
    assert det_port.portable_profile_dir == (app_dir / "runtime" / "libreoffice" / "Data" / "settings").resolve()

    # 5. Manual selection overrides everything (Stage 4)
    manual_soffice = tmp_path / "custom" / "soffice.com"
    manual_soffice.parent.mkdir()
    manual_soffice.write_bytes(b"MZ-MANUAL")
    det_man = detect_libreoffice(
        app_root=app_dir,
        manual_path=manual_soffice,
        include_system=True,
        system_candidates=[fake_sys_soffice],
    )
    assert det_man.tier == "manual"
    assert det_man.soffice_path == manual_soffice.resolve()


@pytest.mark.skipif(
    not detect_libreoffice().is_ready,
    reason="Kein lokales LibreOffice für den Headless-E2E-Test installiert.",
)
def test_e2e_headless_inplace_docx_pdf_odg_and_overwrite_protection(tmp_path: Path) -> None:
    """Runs real headless LibreOffice 2-stage conversion (.docx + .pdf + .odg) In-Place and verifies safety."""
    folder_1 = tmp_path / "Abteilung_Nord" / "2026"
    folder_2 = tmp_path / "Abteilung_Sued"

    src_1 = create_sample_odg_fixture(
        folder_1 / "Sommerfest.odg",
        paragraphs=(
            "Sommerfest Musterstadt 2026 - Einladung zur Vereinsfeier",
            "Für Rückfragen: Straßburgstraße 12, Größe und Übersicht",
        ),
    )
    src_2 = create_sample_odg_fixture(
        folder_2 / "Herbstmarkt.odg",
        paragraphs=("Herbstmarkt im Bergland 2026",),
    )
    orig_hash_1 = _sha256(src_1)
    orig_hash_2 = _sha256(src_2)

    inplace_opts = ConversionOptions(
        formats=("docx", "pdf"),
        in_place=True,
        recursive=True,
        overwrite_existing=False,
        docx_engine="libreoffice",
        allow_odg_input=True,
    )
    report = convert_batch([tmp_path / "Abteilung_Nord", folder_2], options=inplace_opts)
    assert report.exit_code == 0
    assert report.total_files == 2
    assert report.converted_count == 2
    assert report.error_count == 0

    # Verify original mother files are 100% untouched byte-for-byte!
    assert _sha256(src_1) == orig_hash_1
    assert _sha256(src_2) == orig_hash_2

    # Verify In-Place outputs exist directly next to each mother file and contain real readable text!
    docx_1 = folder_1 / "Sommerfest.docx"
    pdf_1 = folder_1 / "Sommerfest.pdf"
    docx_2 = folder_2 / "Herbstmarkt.docx"
    pdf_2 = folder_2 / "Herbstmarkt.pdf"

    assert is_valid_pdf_file(pdf_1)
    assert is_valid_pdf_file(pdf_2)
    assert is_valid_docx_file(docx_1)
    assert is_valid_docx_file(docx_2)

    extracted_1 = extract_docx_plain_text(docx_1)
    assert "Sommerfest Musterstadt 2026" in extracted_1
    assert "Straßburgstraße 12" in extracted_1
    assert "Größe" in extracted_1

    extracted_2 = extract_docx_plain_text(docx_2)
    assert "Herbstmarkt im Bergland 2026" in extracted_2

    # Test Overwrite Protection (Default OFF): write sentinel marker or check mtime/hash on second run
    sentinel_docx_hash = _sha256(docx_1)
    report_second = convert_batch([tmp_path / "Abteilung_Nord", folder_2], options=inplace_opts)
    assert report_second.exit_code == 0
    assert report_second.skipped_count == 2
    assert report_second.converted_count == 0
    assert _sha256(docx_1) == sentinel_docx_hash

    # CSV and JSON report verification
    csv_path = write_csv_report(report, tmp_path / "bericht.csv")
    json_path = write_json_report(report, tmp_path / "bericht.json")
    assert csv_path.is_file()
    assert "Sommerfest.docx" in csv_path.read_text(encoding="utf-8-sig")
    parsed_json = json.loads(json_path.read_text(encoding="utf-8"))
    assert parsed_json["schema"] == "publisherrescue-report-v2"
    assert parsed_json["summary"]["converted"] == 2

    # Also verify Dual-Use CLI (`python -m pub_rescue scan ... --destination ... --formats docx,pdf,odg --json`)
    sep_out = tmp_path / "SeparatZiel"
    cli_res = subprocess.run(
        [
            sys.executable,
            "-m",
            "pub_rescue",
            "scan",
            str(folder_2),
            "--destination",
            str(sep_out),
            "--formats",
            "docx,pdf,odg",
            "--allow-odg-input",
            "--json",
        ],
        cwd=str(REPO_ROOT),
        capture_output=True,
        text=True,
        encoding="utf-8",
        timeout=120,
    )
    assert cli_res.returncode == 0, cli_res.stderr
    cli_payload = json.loads(cli_res.stdout)
    assert cli_payload["summary"]["converted"] == 1
    assert is_valid_docx_file(sep_out / "Herbstmarkt.docx")
    assert is_valid_pdf_file(sep_out / "Herbstmarkt.pdf")
    assert is_valid_odg_file(sep_out / "Herbstmarkt.odg")
    shutil.rmtree(sep_out, ignore_errors=True)
