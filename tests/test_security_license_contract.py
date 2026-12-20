"""Security & license isolation regression tests for PublisherRescue (SEC-PR-01)."""

from __future__ import annotations

import csv
import importlib.util
from pathlib import Path
import subprocess
import sys
import zipfile

import pytest

import pub_rescue.core as core
import pub_rescue.libreoffice as lo
from pub_rescue import (
    BatchConversionReport,
    ConversionOptions,
    FileConversionResult,
    FormatOutcome,
    ScannedItem,
    convert_single_file,
    extract_docx_plain_text,
    find_bundled_installer,
    inspect_input_file,
    is_valid_docx_file,
    is_valid_odg_file,
    launch_bundled_installer,
    scan_sources,
    write_csv_report,
    write_json_report,
)
from pub_rescue.fixtures import create_dummy_ole2_pub_header_file, create_sample_odg_fixture

REPO_ROOT = Path(__file__).resolve().parent.parent


def _create_minimal_docx(path: Path, xml_body: bytes) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(
            "[Content_Types].xml",
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"></Types>',
        )
        zf.writestr("word/document.xml", xml_body)
    return path


def _try_create_ntfs_junction(link_dir: Path, target_dir: Path) -> bool:
    if not sys.platform.startswith("win"):
        return False
    res = subprocess.run(
        ["cmd.exe", "/c", "mklink", "/J", str(link_dir), str(target_dir)],
        capture_output=True,
        text=True,
        timeout=15,
    )
    return res.returncode == 0 and link_dir.exists()


def test_input_symlink_and_ntfs_junction_rejected_without_target_traversal(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Rejects NTFS junctions and symlinks in scan_sources and inspect_input_file before target traversal."""
    outside = tmp_path / "outside_secret"
    create_dummy_ole2_pub_header_file(outside / "Geheim.pub")

    scan_dir = tmp_path / "scan_root"
    safe_pub = create_dummy_ole2_pub_header_file(scan_dir / "Erlaubt.pub")
    junction_dir = scan_dir / "junction_to_outside"

    created_junction = _try_create_ntfs_junction(junction_dir, outside)
    try:
        if created_junction:
            assert hasattr(lo, "is_link_or_junction")
            assert lo.is_link_or_junction(junction_dir) is True

            # 1. Nested junction inside scanned folder must be skipped with warning
            items, warnings = scan_sources([scan_dir], recursive=True)
            assert [it.source_file for it in items] == [safe_pub.resolve()]
            assert any("Symlink" in w or "Junction" in w for w in warnings)

            # 2. Passing the junction directory itself or a file directly under it must also be rejected
            direct_items, direct_warnings = scan_sources([junction_dir, junction_dir / "Geheim.pub"], recursive=True)
            assert direct_items == []
            assert len(direct_warnings) >= 2
            assert all("Symlink" in w or "Junction" in w for w in direct_warnings)

            state_jfile, msg_jfile = inspect_input_file(junction_dir / "Geheim.pub")
            assert state_jfile == "error"
            assert "Symlink" in msg_jfile or "Junction" in msg_jfile
        else:
            pytest.skip("NTFS-Junction konnte in dieser Umgebung nicht angelegt werden.")
    finally:
        if junction_dir.exists() or junction_dir.is_symlink():
            junction_dir.rmdir()

    # 3. Simulated file symlink must be rejected in inspect_input_file without opening the target
    fake_link = scan_dir / "Symlinked.pub"
    create_dummy_ole2_pub_header_file(fake_link)
    real_is_link = getattr(core, "is_link_or_junction", None)
    assert real_is_link is not None, "core.is_link_or_junction fehlt"

    monkeypatch.setattr(
        core,
        "is_link_or_junction",
        lambda p: Path(p) == fake_link or real_is_link(p),
    )
    state, msg = inspect_input_file(fake_link)
    assert state == "error"
    assert "Symlink" in msg or "Junction" in msg


def test_output_directory_collision_and_symlink_target_fail_closed(tmp_path: Path) -> None:
    """Flags directory collisions as error (never skipped_existing) and blocks report/output writes via junctions."""
    work_dir = tmp_path / "work"
    src_pub = create_dummy_ole2_pub_header_file(work_dir / "Flyer.pub")

    # Pre-create directories colliding with expected .pdf and .docx output filenames
    (work_dir / "Flyer.pdf").mkdir(parents=True)
    (work_dir / "Flyer.docx").mkdir(parents=True)

    item = ScannedItem(source_file=src_pub, scan_root=work_dir)
    dummy_soffice = tmp_path / "soffice.com"
    dummy_soffice.write_bytes(b"MZ")

    for overwrite in (False, True):
        res = convert_single_file(
            item=item,
            options=ConversionOptions(formats=("docx", "pdf"), in_place=True, overwrite_existing=overwrite),
            soffice_path=dummy_soffice,
            profile_uri=(tmp_path / "prof").resolve().as_uri(),
            staging_root=tmp_path / "stage",
        )
        assert res.overall_status == "error"
        assert res.outcomes["pdf"].status == "error"
        assert res.outcomes["docx"].status == "error"

    empty_report = BatchConversionReport(
        started_at="2026-12-20T12:00:00Z",
        finished_at="2026-12-20T12:00:01Z",
        libreoffice_path=None,
        libreoffice_tier="system",
        in_place=True,
        destination_dir=None,
        formats=("docx", "pdf"),
        recursive=True,
        overwrite_existing=False,
    )

    # Directory target for CSV / JSON report must fail closed with OSError
    colliding_csv_dir = tmp_path / "report.csv"
    colliding_csv_dir.mkdir()
    with pytest.raises(OSError):
        write_csv_report(empty_report, colliding_csv_dir)

    colliding_json_dir = tmp_path / "report.json"
    colliding_json_dir.mkdir()
    with pytest.raises(OSError):
        write_json_report(empty_report, colliding_json_dir)

    # Report writes into an NTFS junction parent must fail closed without touching target folder
    outside_target = tmp_path / "protected_target"
    outside_target.mkdir()
    junction_out = tmp_path / "junction_reports"
    if _try_create_ntfs_junction(junction_out, outside_target):
        try:
            with pytest.raises(OSError):
                write_csv_report(empty_report, junction_out / "leak.csv")
            with pytest.raises(OSError):
                write_csv_report(empty_report, junction_out / "nested" / "deep" / "leak.csv")
            with pytest.raises(OSError):
                write_json_report(empty_report, junction_out / "leak.json")
            with pytest.raises(OSError):
                write_json_report(empty_report, junction_out / "nested" / "deep" / "leak.json")
            assert list(outside_target.iterdir()) == []
        finally:
            if junction_out.exists():
                junction_out.rmdir()


def test_docx_and_odg_zip_bomb_and_xml_dtd_entity_rejection(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Caps decompressed XML bytes in DOCX/ODG archives and forbids XML DTD/ENTITY declarations."""
    assert hasattr(core, "MAX_XML_ENTRY_BYTES"), "MAX_XML_ENTRY_BYTES fehlt in pub_rescue.core"
    monkeypatch.setattr(core, "MAX_XML_ENTRY_BYTES", 4096)

    oversize_xml = (
        b'<?xml version="1.0" encoding="UTF-8"?>'
        b'<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        b"<w:body><w:p><w:t>" + (b"A" * 12000) + b"</w:t></w:p></w:body></w:document>"
    )
    oversize_docx = _create_minimal_docx(tmp_path / "bomb.docx", oversize_xml)
    assert is_valid_docx_file(oversize_docx) is False
    assert extract_docx_plain_text(oversize_docx) == ""

    dtd_xml = (
        b'<?xml version="1.0" encoding="UTF-8"?>'
        b'<!DOCTYPE foo [<!ENTITY xxe "GEHEIM">]>'
        b'<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        b"<w:body><w:p><w:t>&xxe;</w:t></w:p></w:body></w:document>"
    )
    dtd_docx = _create_minimal_docx(tmp_path / "xxe.docx", dtd_xml)
    assert is_valid_docx_file(dtd_docx) is False
    assert extract_docx_plain_text(dtd_docx) == ""

    # Valid DOCX within cap must still pass and extract clean Umlaut text
    clean_xml = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        "<w:body><w:p><w:t>Vereinsfest Größe &amp; Übersicht</w:t></w:p></w:body></w:document>"
    ).encode("utf-8")
    clean_docx = _create_minimal_docx(tmp_path / "clean.docx", clean_xml)
    assert is_valid_docx_file(clean_docx) is True
    assert extract_docx_plain_text(clean_docx) == "Vereinsfest Größe & Übersicht"

    # ODG with DTD in content.xml must fail validation, while clean sample ODG fixture passes
    dtd_odg = tmp_path / "evil.odg"
    with zipfile.ZipFile(dtd_odg, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(
            "content.xml",
            '<?xml version="1.0" encoding="UTF-8"?><!DOCTYPE lol [<!ENTITY a "x">]><office:document-content/>',
        )
    assert is_valid_odg_file(dtd_odg) is False

    valid_odg = create_sample_odg_fixture(tmp_path / "ok.odg")
    assert is_valid_odg_file(valid_odg) is True


def test_csv_report_neutralizes_spreadsheet_formula_injection(tmp_path: Path) -> None:
    """Neutralizes leading =, +, -, @, tab, CR/LF formula triggers in UTF-8-BOM Excel CSV reports (CWE-1236)."""
    dangerous_result = FileConversionResult(
        source_path=Path("=cmd|' /C calc'!A0.pub"),
        overall_status="error",
        outcomes={
            "docx": FormatOutcome(
                format="docx",
                output_path=Path("+SUM(1,1).docx"),
                status="error",
                message="-2+3",
            ),
            "pdf": FormatOutcome(
                format="pdf",
                output_path=Path("@IMPORTXML(A1,A2).pdf"),
                status="error",
                message="err",
            ),
        },
        message="\t=HYPERLINK(\"https://evil.invalid\")",
        duration_seconds=1.25,
    )
    safe_result = FileConversionResult(
        source_path=tmp_path / "Vereinsblatt.pub",
        overall_status="ok",
        outcomes={
            "docx": FormatOutcome(
                format="docx",
                output_path=tmp_path / "Vereinsblatt.docx",
                status="ok",
                message="OK",
            )
        },
        message="DOCX erfolgreich erstellt.",
        duration_seconds=0.50,
    )
    report = BatchConversionReport(
        started_at="2026-12-20T12:00:00Z",
        finished_at="2026-12-20T12:00:02Z",
        libreoffice_path="C:\\Program Files\\LibreOffice\\program\\soffice.com",
        libreoffice_tier="system",
        in_place=True,
        destination_dir=None,
        formats=("docx", "pdf"),
        recursive=True,
        overwrite_existing=False,
        results=[dangerous_result, safe_result],
    )
    csv_file = write_csv_report(report, tmp_path / "cwe1236.csv")
    with csv_file.open("r", encoding="utf-8-sig", newline="") as fh:
        rows = list(csv.DictReader(fh, delimiter=";"))

    assert len(rows) == 2
    row0 = rows[0]
    assert row0["Publisher-Datei"].startswith("'")
    assert row0["DOCX-Datei"].startswith("'")
    assert row0["PDF-Datei"].startswith("'")
    assert row0["Hinweis"].startswith("'")
    assert row0["Dauer_Sekunden"] == "1.25"

    row1 = rows[1]
    assert not row1["Publisher-Datei"].startswith("'")
    assert row1["Hinweis"] == "DOCX erfolgreich erstellt."
    assert row1["Dauer_Sekunden"] == "0.50"


def test_libreoffice_installer_and_manual_soffice_execution_boundaries(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Restricts bundled installer discovery/execution and manual soffice paths to genuine LibreOffice filenames."""
    assert "*.msi" not in lo.INSTALLER_GLOB_PATTERNS
    assert "*.paf.exe" not in lo.INSTALLER_GLOB_PATTERNS

    bundle = tmp_path / "bundle"
    inst_dir = bundle / "installer"
    inst_dir.mkdir(parents=True)

    evil_msi = inst_dir / "unrelated_payload.msi"
    evil_msi.write_bytes(b"MSI")
    evil_paf = inst_dir / "unrelated_tool.paf.exe"
    evil_paf.write_bytes(b"MZ")
    assert find_bundled_installer(bundle) is None

    legit_msi = inst_dir / "LibreOffice_26.8.3_Win_x86-64.msi"
    legit_msi.write_bytes(b"MSI")
    assert find_bundled_installer(bundle) == legit_msi.resolve()

    spawned: list[list[str]] = []
    monkeypatch.setattr(
        lo.subprocess,
        "Popen",
        lambda cmd, **kwargs: spawned.append(list(cmd)),  # type: ignore[arg-type]
    )

    with pytest.raises(ValueError):
        launch_bundled_installer(evil_msi)

    bad_script = inst_dir / "LibreOffice_helper.bat"
    bad_script.write_text("@echo off\n", encoding="ascii")
    with pytest.raises(ValueError):
        launch_bundled_installer(bad_script)

    assert spawned == []

    # Manual soffice resolution must reject arbitrary non-LibreOffice executables
    fake_cmd = tmp_path / "cmd.exe"
    fake_cmd.write_bytes(b"MZ")
    assert lo.resolve_manual_soffice(fake_cmd) is None

    legit_soffice = tmp_path / "custom_lo" / "program" / "soffice.com"
    legit_soffice.parent.mkdir(parents=True)
    legit_soffice.write_bytes(b"MZ")
    assert lo.resolve_manual_soffice(legit_soffice) == legit_soffice.resolve()
    assert lo.resolve_manual_soffice(tmp_path / "custom_lo") == legit_soffice.resolve()


def test_frozen_gpl_isolation_cve_floor_and_sbom_gitignore_contract(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Enforces frozen MIT/GPL bundle isolation, pytest>=9.1.1 CVE floor, PyInstaller SBOM notice, and A7 gitignore."""
    # 1. Runtime frozen guard must refuse importing GPL pdf2docx even if present on sys.path
    monkeypatch.setattr(sys, "frozen", True, raising=False)
    monkeypatch.setattr(importlib.util, "find_spec", lambda name: object() if name == "pdf2docx" else None)
    ok, detail = core._try_pdf2docx(tmp_path / "in.pdf", tmp_path / "out.docx")
    assert ok is False
    assert "frozen" in detail.lower() or "bundle" in detail.lower() or "deaktiviert" in detail.lower()

    # 2. PUB-Rettung.spec must explicitly exclude GPL/AGPL pdf2docx + PyMuPDF modules
    spec_text = (REPO_ROOT / "PUB-Rettung.spec").read_text(encoding="utf-8")
    for mod in ('"pdf2docx"', '"fitz"', '"pymupdf"'):
        assert mod in spec_text, f"{mod} fehlt in PUB-Rettung.spec excludes"

    # 3. pyproject.toml must keep version 2.0.0 frozen, PEP-639 MIT, and pytest>=9.1.1 (CVE-2025-7117 fix floor)
    pyproject_text = (REPO_ROOT / "pyproject.toml").read_text(encoding="utf-8")
    assert 'version = "2.0.0"' in pyproject_text
    assert 'license = "MIT"' in pyproject_text
    assert "License ::" not in pyproject_text
    assert "pytest>=9.1.1" in pyproject_text
    assert "pytest>=8.0.0" not in pyproject_text

    # 4. THIRD_PARTY_LICENSES.txt must document PyInstaller and its Bootloader-exception
    tpl_text = (REPO_ROOT / "THIRD_PARTY_LICENSES.txt").read_text(encoding="utf-8")
    assert "PyInstaller" in tpl_text
    assert "Bootloader-exception" in tpl_text

    # 5. .gitignore must block A7 host conflict copies, lock guards, env secrets, and pipeline artifacts
    gitignore_text = (REPO_ROOT / ".gitignore").read_text(encoding="utf-8")
    for required_pattern in (
        "LOCK*.txt",
        "*.guard",
        "*-WORKSTATION-LG*",
        "*-ASUS-GEI*",
        "*.sync-conflict-*",
        ".env",
        "*MARKETING-LOG*",
        "TO-DECIDE-USER*",
    ):
        assert required_pattern in gitignore_text, f"{required_pattern} fehlt in .gitignore"


def test_deep_ancestor_junction_chain_and_no_leaf_resolve_bypass(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Blocks junctions at ancestor depth >= 2 (existing or missing subdirs) and avoids leaf .resolve() on outputs."""
    outside = tmp_path / "outside_protected"
    deep_existing = outside / "sub1" / "sub2"
    deep_pub = create_dummy_ole2_pub_header_file(deep_existing / "Secret.pub")
    deep_soffice = outside / "lo" / "program" / "soffice.com"
    deep_soffice.parent.mkdir(parents=True)
    deep_soffice.write_bytes(b"MZ")
    deep_msi = outside / "inst" / "LibreOffice_26.8.3_Win_x86-64.msi"
    deep_msi.parent.mkdir(parents=True)
    deep_msi.write_bytes(b"MSI")

    junc = tmp_path / "junc_root"
    bundle_dir = tmp_path / "app_bundle"
    (bundle_dir / "runtime").mkdir(parents=True)
    junc_portable = bundle_dir / "runtime" / "libreoffice"

    created_main = _try_create_ntfs_junction(junc, outside)
    created_port = _try_create_ntfs_junction(junc_portable, outside / "lo")
    try:
        if not (created_main and created_port):
            pytest.skip("NTFS-Junction konnte in dieser Umgebung nicht angelegt werden.")

        # 1. Existing sub1/sub2 behind junction (depth >= 2) must fail closed for reports, publish, scan, inspect
        empty_report = BatchConversionReport(
            started_at="2026-12-20T12:00:00Z",
            finished_at="2026-12-20T12:00:01Z",
            libreoffice_path=None,
            libreoffice_tier="system",
            in_place=True,
            destination_dir=None,
            formats=("docx", "pdf"),
            recursive=True,
            overwrite_existing=False,
        )
        with pytest.raises(OSError):
            write_csv_report(empty_report, junc / "sub1" / "sub2" / "leak.csv")
        with pytest.raises(OSError):
            write_json_report(empty_report, junc / "sub1" / "sub2" / "leak.json")

        staged_dummy = tmp_path / "staged.pdf"
        staged_dummy.write_bytes(b"%PDF-1.4\n")
        with pytest.raises(OSError):
            core._publish_staged_file(staged_dummy, junc / "sub1" / "sub2" / "leak.pdf", overwrite=True)

        assert not (deep_existing / "leak.csv").exists()
        assert not (deep_existing / "leak.json").exists()
        assert not (deep_existing / "leak.pdf").exists()

        state_deep, _ = inspect_input_file(junc / "sub1" / "sub2" / "Secret.pub")
        assert state_deep == "error"

        deep_items, deep_warnings = scan_sources([junc / "sub1" / "sub2" / "Secret.pub"], recursive=True)
        assert deep_items == []
        assert any("Symlink" in w or "Junction" in w for w in deep_warnings)

        # 2. --destination pointing to a non-existent folder under a junction must raise ValueError before resolve()
        safe_item = ScannedItem(source_file=deep_pub, scan_root=deep_existing)
        with pytest.raises(ValueError, match="Sicherheitsstopp"):
            core.resolve_output_paths(
                safe_item,
                ConversionOptions(in_place=False, destination_dir=junc / "nonexistent_export"),
            )
        with pytest.raises(ValueError, match="Sicherheitsstopp"):
            core.convert_batch(
                [deep_existing],
                options=ConversionOptions(in_place=False, destination_dir=junc / "nonexistent_export"),
            )

        # 3. Portable LibreOffice, manual soffice, and installer launch must reject deep junction ancestors
        assert lo.find_portable_libreoffice(bundle_dir) is None
        assert lo.resolve_manual_soffice(junc / "lo" / "program" / "soffice.com") is None
        with pytest.raises(ValueError, match="Sicherheitsstopp"):
            launch_bundled_installer(junc / "inst" / "LibreOffice_26.8.3_Win_x86-64.msi")
    finally:
        if junc_portable.exists() or junc_portable.is_symlink():
            junc_portable.rmdir()
        if junc.exists() or junc.is_symlink():
            junc.rmdir()

    # 4. resolve_output_paths / convert_single_file must NOT call .resolve() on a symlinked output leaf
    work = tmp_path / "leaf_check"
    pub_file = create_dummy_ole2_pub_header_file(work / "Flyer.pub")
    poison_pdf = work / "Flyer.pdf"
    poison_pdf.write_bytes(b"%PDF-1.4\n")

    orig_is_link = core.is_link_or_junction
    orig_resolve = Path.resolve

    def _forbid_poison_resolve(self: Path, *args, **kwargs) -> Path:
        if self == poison_pdf:
            raise AssertionError("Sicherheitsbruch: Path.resolve() wurde auf Symlink-Ausgabeblatt Flyer.pdf aufgerufen!")
        return orig_resolve(self, *args, **kwargs)

    monkeypatch.setattr(core, "is_link_or_junction", lambda p: Path(p) == poison_pdf or orig_is_link(p))
    monkeypatch.setattr(lo, "is_link_or_junction", lambda p: Path(p) == poison_pdf or orig_is_link(p))
    monkeypatch.setattr(Path, "resolve", _forbid_poison_resolve)

    dummy_lo = tmp_path / "soffice.com"
    dummy_lo.write_bytes(b"MZ")
    res_leaf = convert_single_file(
        item=ScannedItem(source_file=pub_file, scan_root=work),
        options=ConversionOptions(formats=("pdf",), in_place=True, overwrite_existing=False),
        soffice_path=dummy_lo,
        profile_uri=(tmp_path / "p_uri").as_uri(),
        staging_root=tmp_path / "stg",
    )
    assert res_leaf.overall_status == "error"
    assert res_leaf.outcomes["pdf"].status == "error"


def test_corrupt_encrypted_zip_and_exotic_xml_encodings_fail_safe(tmp_path: Path) -> None:
    """Handles corrupt deflate streams, encrypted ZIP flags, exotic XML encodings, and Unicode CSV whitespace safely."""
    # 1. Corrupt deflate payload inside valid ZIP container (triggers zlib.error if uncaught)
    corrupt_docx = _create_minimal_docx(
        tmp_path / "corrupt_deflate.docx",
        b'<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="urn:w">' + (b"X" * 200) + b"</w:document>",
    )
    raw_bytes = bytearray(corrupt_docx.read_bytes())
    with zipfile.ZipFile(corrupt_docx, "r") as zf:
        info = zf.getinfo("word/document.xml")
        # Flip compressed payload bytes right after local file header (30 + filename_len + extra_len)
        payload_offset = info.header_offset + 30 + len(info.filename.encode("utf-8")) + len(info.extra) + 2
    raw_bytes[payload_offset : payload_offset + 6] = b"\xff\xff\xff\xff\xff\xff"
    corrupt_docx.write_bytes(bytes(raw_bytes))

    assert is_valid_docx_file(corrupt_docx) is False
    assert extract_docx_plain_text(corrupt_docx) == ""

    # 2. Encrypted flag bit (flag_bits & 0x1 -> zipfile raises RuntimeError if uncaught)
    enc_odg = create_sample_odg_fixture(tmp_path / "encrypted_flag.odg")
    enc_bytes = bytearray(enc_odg.read_bytes())
    # Set general purpose bit 0 in all central directory & local headers ('PK\x01\x02' and 'PK\x03\x04')
    idx = 0
    while True:
        pos = enc_bytes.find(b"PK\x01\x02", idx)
        if pos < 0:
            break
        enc_bytes[pos + 8] |= 0x01
        idx = pos + 4
    enc_odg.write_bytes(bytes(enc_bytes))
    assert is_valid_odg_file(enc_odg) is False

    # 3. Unknown XML encoding (LookupError) and multi-byte XML encoding (ValueError in Expat)
    unknown_enc_docx = _create_minimal_docx(
        tmp_path / "unknown_enc.docx",
        b'<?xml version="1.0" encoding="unknown-nonexistent-enc"?><w:document xmlns:w="urn:w"><w:body/></w:document>',
    )
    assert is_valid_docx_file(unknown_enc_docx) is False
    assert extract_docx_plain_text(unknown_enc_docx) == ""

    shift_jis_docx = _create_minimal_docx(
        tmp_path / "shift_jis.docx",
        b'<?xml version="1.0" encoding="shift_jis"?><w:document xmlns:w="urn:w"><w:body/></w:document>',
    )
    assert is_valid_docx_file(shift_jis_docx) is False
    assert extract_docx_plain_text(shift_jis_docx) == ""

    # 4. ZG-03: Vertical tab, form feed, and non-breaking space before spreadsheet formula triggers
    for tricky in ("\v=1+1", "\f+SUM(A1)", "\xa0@IMPORTXML(A1,A2)", " \xa0-2+3"):
        assert core.sanitize_csv_cell(tricky).startswith("'")
