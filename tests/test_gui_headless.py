"""Headless PySide6 GUI smoke & live clickthrough tests (P-026, QT_QPA_PLATFORM=offscreen)."""

from __future__ import annotations

import os
from pathlib import Path
import time

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pytest
from PySide6.QtCore import Qt
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication

from pub_rescue import (
    detect_libreoffice,
    extract_docx_plain_text,
    is_valid_docx_file,
    is_valid_pdf_file,
)
from pub_rescue.fixtures import create_sample_odg_fixture
from pub_rescue.gui import PublisherRescueWindow


@pytest.fixture(scope="module")
def qapp() -> QApplication:
    app = QApplication.instance()
    if app is None:
        app = QApplication(["pub_rescue_test", "-platform", "offscreen"])
    return app  # type: ignore[return-value]


def test_gui_defaults_and_4stage_badges_offscreen(
    qapp: QApplication, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Verifies In-Place + DOCX + PDF defaults and Portable / Installer badge states offscreen."""
    monkeypatch.setenv("LOCALAPPDATA", str(tmp_path / "appdata"))
    monkeypatch.delenv("PUB_RESCUE_SOFFICE", raising=False)

    bundle_dir = tmp_path / "app_bundle"
    inst_dir = bundle_dir / "installer"
    inst_dir.mkdir(parents=True)
    (inst_dir / "LibreOffice_26.8.0_Win_x86-64.msi").write_bytes(b"MSI")

    # Installer-ready state (neither portable nor system enabled): 1-click button must be visible!
    win_inst = PublisherRescueWindow(app_root=bundle_dir, include_system_lo=False)
    try:
        assert win_inst.chk_docx.isChecked() is True
        assert win_inst.chk_pdf.isChecked() is True
        assert win_inst.chk_odg.isChecked() is False
        assert win_inst.radio_inplace.isChecked() is True
        assert win_inst.chk_recursive.isChecked() is True
        assert win_inst.chk_overwrite.isChecked() is False
        assert "Installer" in win_inst.lo_badge.text()
        assert win_inst.btn_install_bundled_lo.isHidden() is False

        # Now place portable soffice.com into runtime/libreoffice/program/ and refresh -> Portable badge!
        port_exe = bundle_dir / "runtime" / "libreoffice" / "program" / "soffice.com"
        port_exe.parent.mkdir(parents=True)
        port_exe.write_bytes(b"MZ")
        win_inst.refresh_libreoffice_status()
        assert "Portable" in win_inst.lo_badge.text()
        assert win_inst.btn_install_bundled_lo.isHidden() is True
    finally:
        win_inst.close()


@pytest.mark.skipif(
    not detect_libreoffice().is_ready,
    reason="Kein lokales LibreOffice für den GUI-Clickthrough-E2E-Test vorhanden.",
)
def test_gui_offscreen_live_clickthrough_conversion(
    qapp: QApplication, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """P-026 Live Clickthrough: add multiple folders -> verify checkboxes -> click Start -> verify outputs."""
    monkeypatch.setenv("LOCALAPPDATA", str(tmp_path / "appdata"))
    monkeypatch.delenv("PUB_RESCUE_SOFFICE", raising=False)

    dir_one = tmp_path / "Ordner_Eins" / "Unterordner"
    dir_two = tmp_path / "Ordner_Zwei"
    f1 = create_sample_odg_fixture(dir_one / "Flyer_Vereinsfest.odg", paragraphs=("Vereinsfest 2026 in Musterstadt",))
    f2 = create_sample_odg_fixture(dir_two / "Programmheft.odg", paragraphs=("Programmheft mit Umlauten äöüß",))

    win = PublisherRescueWindow(include_system_lo=True, allow_odg_input=True)
    win.show()
    qapp.processEvents()
    try:
        added = win.add_source_paths([tmp_path / "Ordner_Eins", dir_two])
        assert added == 2
        assert win.source_list.count() == 2

        # Verify DOCX + PDF + In-Place active
        assert win.chk_docx.isChecked() is True
        assert win.chk_pdf.isChecked() is True
        assert win.radio_inplace.isChecked() is True

        # Click the Start button via QtTest!
        QTest.mouseClick(win.btn_start, Qt.MouseButton.LeftButton)
        qapp.processEvents()

        deadline = time.monotonic() + 90.0
        while win._worker is not None and win._worker.isRunning():
            qapp.processEvents()
            if time.monotonic() > deadline:
                win.cancel_conversion()
                pytest.fail("Headless-GUI-Konvertierung lief ins Zeitlimit (90s).")
            time.sleep(0.05)
        qapp.processEvents()

        assert win._last_report is not None
        assert win._last_report.converted_count == 2
        assert win._last_report.error_count == 0
        assert win.progress_bar.value() == 2
        assert "Fertig:" in win.status_label.text()

        # Verify In-Place .docx and .pdf right next to each source file!
        out_docx_1 = f1.with_suffix(".docx")
        out_pdf_1 = f1.with_suffix(".pdf")
        out_docx_2 = f2.with_suffix(".docx")
        out_pdf_2 = f2.with_suffix(".pdf")

        assert is_valid_pdf_file(out_pdf_1)
        assert is_valid_pdf_file(out_pdf_2)
        assert is_valid_docx_file(out_docx_1)
        assert is_valid_docx_file(out_docx_2)
        assert "Vereinsfest 2026 in Musterstadt" in extract_docx_plain_text(out_docx_1)
        assert "Programmheft mit Umlauten äöüß" in extract_docx_plain_text(out_docx_2)

        # Export CSV and JSON report via GUI API
        csv_export = win.export_last_report(tmp_path / "gui_report.csv")
        json_export = win.export_last_report(tmp_path / "gui_report.json")
        assert csv_export is not None and csv_export.is_file()
        assert json_export is not None and json_export.is_file()
    finally:
        win.close()
