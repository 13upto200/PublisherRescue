"""PySide6 Desktop GUI for PublisherRescue / PUB-Rettung 2.0.

Modeled on the calm, accessible, keyboard-friendly style of PDFtoPDFocr:
- Pure PySide6 desktop widgets and signals
- Multi-folder & file Drag-and-Drop scan list
- Default In-Place mode (.docx + .pdf right next to the mother .pub file)
- Optional Separate-Folder mode (preserving folder hierarchy)
- 4-stage LibreOffice badge + 1-click bundled offline installer button
- Responsive QThread worker with instant cancellation and CSV/JSON export
"""

from __future__ import annotations

from datetime import datetime
import os
from pathlib import Path
import sys
import threading
from typing import Sequence

from PySide6.QtCore import Qt, QThread, QUrl, Signal
from PySide6.QtGui import QAction, QDesktopServices, QFont, QKeySequence
from PySide6.QtWidgets import (
    QApplication,
    QButtonGroup,
    QCheckBox,
    QComboBox,
    QFileDialog,
    QFrame,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMenu,
    QMessageBox,
    QPlainTextEdit,
    QProgressBar,
    QPushButton,
    QRadioButton,
    QVBoxLayout,
    QWidget,
)

from .core import (
    BatchConversionReport,
    ConversionOptions,
    FileConversionResult,
    convert_batch,
    write_csv_report,
    write_json_report,
)
from .i18n import (
    LANGUAGE_NAMES,
    SUPPORTED_LANGUAGES,
    get_config_dir,
    get_language,
    load_app_config,
    set_language,
    tr,
    update_app_config,
)
from .libreoffice import (
    LibreOfficeDetection,
    detect_libreoffice,
    has_link_or_junction_in_chain,
    launch_bundled_installer,
    resolve_manual_soffice,
)


def _open_local_path(path: str | Path | None) -> bool:
    if not path:
        return False
    target = Path(str(path).strip().strip("\"'"))
    if has_link_or_junction_in_chain(target) or not target.exists():
        return False
    return QDesktopServices.openUrl(QUrl.fromLocalFile(str(target.resolve())))


class SourceListWidget(QListWidget):
    """Multi-directory and .pub file list supporting Explorer Drag & Drop and keyboard shortcuts."""

    delete_requested = Signal()
    open_requested = Signal(str)
    paths_dropped = Signal(list)

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setAcceptDrops(True)
        self.setSelectionMode(QListWidget.SelectionMode.ExtendedSelection)
        self.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.setAlternatingRowColors(True)
        self.setMinimumHeight(145)

    def dragEnterEvent(self, event) -> None:
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
        else:
            super().dragEnterEvent(event)

    def dragMoveEvent(self, event) -> None:
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
        else:
            super().dragMoveEvent(event)

    def dropEvent(self, event) -> None:
        if not event.mimeData().hasUrls():
            super().dropEvent(event)
            return
        dropped: list[str] = []
        for url in event.mimeData().urls():
            local = url.toLocalFile()
            if local:
                dropped.append(local)
        if dropped:
            self.paths_dropped.emit(dropped)
        event.acceptProposedAction()

    def keyPressEvent(self, event) -> None:
        if event.key() in (Qt.Key.Key_Delete, Qt.Key.Key_Backspace) and self.selectedItems():
            self.delete_requested.emit()
            event.accept()
            return
        if event.key() in (Qt.Key.Key_Return, Qt.Key.Key_Enter):
            item = self.currentItem() or (self.selectedItems()[0] if self.selectedItems() else None)
            if item is not None:
                raw_path = item.data(Qt.ItemDataRole.UserRole)
                if raw_path:
                    self.open_requested.emit(str(raw_path))
                    event.accept()
                    return
        if event.key() == Qt.Key.Key_Escape and self.selectedItems():
            self.clearSelection()
            event.accept()
            return
        super().keyPressEvent(event)


class ConversionWorker(QThread):
    """Background worker thread keeping the PySide6 UI responsive during batch LibreOffice runs."""

    progress_step = Signal(int, int, str)
    file_finished = Signal(int, int, object)
    batch_finished = Signal(object)
    batch_failed = Signal(str)

    def __init__(
        self,
        sources: list[str],
        options: ConversionOptions,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.sources = list(sources)
        self.options = options
        self.cancel_event = threading.Event()

    def request_cancel(self) -> None:
        self.cancel_event.set()

    def run(self) -> None:
        try:
            report = convert_batch(
                sources=self.sources,
                options=self.options,
                on_progress=lambda idx, total, p: self.progress_step.emit(idx, total, str(p)),
                on_file_done=lambda idx, total, res: self.file_finished.emit(idx, total, res),
                cancel_event=self.cancel_event,
            )
            self.batch_finished.emit(report)
        except Exception as exc:
            self.batch_failed.emit(str(exc))


class PublisherRescueWindow(QWidget):
    """Main desktop window for PUB-Rettung 2.0."""

    def __init__(
        self,
        app_root: Path | None = None,
        include_system_lo: bool = True,
        allow_odg_input: bool = False,
    ) -> None:
        super().__init__()
        self._app_root = Path(app_root) if app_root is not None else None
        self._include_system_lo = include_system_lo
        self._allow_odg_input = allow_odg_input
        self._manual_soffice: str | None = None
        self._lo_detection: LibreOfficeDetection | None = None
        self._worker: ConversionWorker | None = None
        self._last_report: BatchConversionReport | None = None

        cfg = load_app_config()
        saved_lang = cfg.get("ui_language", "de")
        set_language(saved_lang if saved_lang in SUPPORTED_LANGUAGES else "de")
        saved_manual = cfg.get("manual_soffice_path")
        if isinstance(saved_manual, str) and saved_manual.strip() and resolve_manual_soffice(saved_manual) is not None:
            self._manual_soffice = saved_manual.strip()

        self.resize(860, 680)
        self.setMinimumSize(720, 560)
        self._build_ui()
        self.refresh_libreoffice_status()
        self.retranslate_ui()

    def _build_ui(self) -> None:
        root_layout = QVBoxLayout(self)
        root_layout.setContentsMargins(16, 14, 16, 14)
        root_layout.setSpacing(10)

        # --- Top Header Row (Title + Language + LibreOffice Status Badge) ---
        top_row = QHBoxLayout()
        title_col = QVBoxLayout()
        self.title_label = QLabel("PUB-Rettung 2.0")
        title_font = QFont()
        title_font.setPointSize(13)
        title_font.setBold(True)
        self.title_label.setFont(title_font)

        self.subtitle_label = QLabel("")
        self.subtitle_label.setWordWrap(True)
        self.subtitle_label.setStyleSheet("color: #374151;")
        title_col.addWidget(self.title_label)
        title_col.addWidget(self.subtitle_label)
        top_row.addLayout(title_col, 1)

        right_top = QVBoxLayout()
        lang_lo_row = QHBoxLayout()
        self.ui_lang_label = QLabel("")
        self.ui_lang_combo = QComboBox()
        self.ui_lang_label.setBuddy(self.ui_lang_combo)
        for code in SUPPORTED_LANGUAGES:
            self.ui_lang_combo.addItem(LANGUAGE_NAMES[code], code)
        cur_lang = get_language()
        self.ui_lang_combo.setCurrentIndex(SUPPORTED_LANGUAGES.index(cur_lang))
        self.ui_lang_combo.currentIndexChanged.connect(self._on_language_changed)

        self.lo_badge = QLabel("")
        self.lo_badge.setFrameShape(QFrame.Shape.StyledPanel)
        self.lo_badge.setMargin(4)

        lang_lo_row.addWidget(self.lo_badge)
        lang_lo_row.addSpacing(8)
        lang_lo_row.addWidget(self.ui_lang_label)
        lang_lo_row.addWidget(self.ui_lang_combo)
        right_top.addLayout(lang_lo_row)

        lo_btn_row = QHBoxLayout()
        lo_btn_row.addStretch(1)
        self.btn_install_bundled_lo = QPushButton("")
        self.btn_install_bundled_lo.setStyleSheet(
            "QPushButton { background-color: #d97706; color: #ffffff; font-weight: bold; padding: 5px 10px; border-radius: 4px; }"
        )
        self.btn_install_bundled_lo.setVisible(False)
        self.btn_install_bundled_lo.clicked.connect(self._on_install_bundled_libreoffice)

        self.btn_choose_lo = QPushButton("")
        self.btn_choose_lo.clicked.connect(self._on_choose_soffice_dialog)

        lo_btn_row.addWidget(self.btn_install_bundled_lo)
        lo_btn_row.addWidget(self.btn_choose_lo)
        right_top.addLayout(lo_btn_row)

        top_row.addLayout(right_top)
        root_layout.addLayout(top_row)

        # --- Group 1: Multi-Directory & File Scan List ---
        self.group_folders = QGroupBox("")
        folders_layout = QVBoxLayout(self.group_folders)

        self.source_list = SourceListWidget(self)
        self.source_list.paths_dropped.connect(self.add_source_paths)
        self.source_list.delete_requested.connect(self.remove_selected_sources)
        self.source_list.open_requested.connect(_open_local_path)
        self.source_list.customContextMenuRequested.connect(self._show_source_context_menu)
        folders_layout.addWidget(self.source_list)

        folder_btn_row = QHBoxLayout()
        self.btn_add_folder = QPushButton("")
        self.btn_add_folder.setShortcut(QKeySequence("Ctrl+O"))
        self.btn_add_folder.clicked.connect(self._on_add_folder_dialog)

        self.btn_add_files = QPushButton("")
        self.btn_add_files.clicked.connect(self._on_add_files_dialog)

        self.btn_remove_selected = QPushButton("")
        self.btn_remove_selected.setShortcut(QKeySequence.StandardKey.Delete)
        self.btn_remove_selected.clicked.connect(self.remove_selected_sources)

        self.btn_clear_list = QPushButton("")
        self.btn_clear_list.setShortcut(QKeySequence("F5"))
        self.btn_clear_list.clicked.connect(self.clear_sources)

        folder_btn_row.addWidget(self.btn_add_folder)
        folder_btn_row.addWidget(self.btn_add_files)
        folder_btn_row.addStretch(1)
        folder_btn_row.addWidget(self.btn_remove_selected)
        folder_btn_row.addWidget(self.btn_clear_list)
        folders_layout.addLayout(folder_btn_row)
        root_layout.addWidget(self.group_folders, 2)

        # --- Group 2: Output Formats, In-Place Mode & Safety Options ---
        self.group_options = QGroupBox("")
        opts_layout = QVBoxLayout(self.group_options)

        fmt_row = QHBoxLayout()
        self.chk_docx = QCheckBox("")
        self.chk_docx.setChecked(True)
        self.chk_pdf = QCheckBox("")
        self.chk_pdf.setChecked(True)
        self.chk_odg = QCheckBox("")
        self.chk_odg.setChecked(False)
        fmt_row.addWidget(self.chk_docx)
        fmt_row.addSpacing(14)
        fmt_row.addWidget(self.chk_pdf)
        fmt_row.addSpacing(14)
        fmt_row.addWidget(self.chk_odg)
        fmt_row.addStretch(1)
        opts_layout.addLayout(fmt_row)

        self.mode_group = QButtonGroup(self)
        self.radio_inplace = QRadioButton("")
        self.radio_inplace.setChecked(True)
        self.radio_separate = QRadioButton("")
        self.mode_group.addButton(self.radio_inplace)
        self.mode_group.addButton(self.radio_separate)
        self.radio_inplace.toggled.connect(self._update_destination_controls)

        opts_layout.addWidget(self.radio_inplace)

        sep_row = QHBoxLayout()
        sep_row.addWidget(self.radio_separate)
        self.dest_edit = QLineEdit()
        self.dest_edit.setPlaceholderText(r"C:\Gerettete-Publisher-Dateien")
        self.btn_choose_dest = QPushButton("")
        self.btn_choose_dest.clicked.connect(self._on_choose_destination_dialog)
        sep_row.addWidget(self.dest_edit, 1)
        sep_row.addWidget(self.btn_choose_dest)
        opts_layout.addLayout(sep_row)

        flags_row = QHBoxLayout()
        self.chk_recursive = QCheckBox("")
        self.chk_recursive.setChecked(True)
        self.chk_overwrite = QCheckBox("")
        self.chk_overwrite.setChecked(False)
        flags_row.addWidget(self.chk_recursive)
        flags_row.addSpacing(18)
        flags_row.addWidget(self.chk_overwrite)
        flags_row.addStretch(1)
        opts_layout.addLayout(flags_row)

        self.safety_label = QLabel("")
        self.safety_label.setStyleSheet("color: #0b6e4f; font-size: 9pt;")
        opts_layout.addWidget(self.safety_label)

        root_layout.addWidget(self.group_options)
        self._update_destination_controls()

        # --- Action Row + Progress Bar + Live Log ---
        action_row = QHBoxLayout()
        self.btn_start = QPushButton("")
        self.btn_start.setShortcut(QKeySequence("Ctrl+Return"))
        self.btn_start.setMinimumHeight(36)
        self.btn_start.setStyleSheet(
            "QPushButton { background-color: #0b6e4f; color: #ffffff; font-weight: bold; padding: 6px 18px; border-radius: 4px; }"
            "QPushButton:disabled { background-color: #9ca3af; color: #f3f4f6; }"
        )
        self.btn_start.clicked.connect(self.start_conversion)

        self.btn_cancel = QPushButton("")
        self.btn_cancel.setMinimumHeight(36)
        self.btn_cancel.setEnabled(False)
        self.btn_cancel.clicked.connect(self.cancel_conversion)

        self.btn_export_report = QPushButton("")
        self.btn_export_report.setShortcut(QKeySequence("Ctrl+E"))
        self.btn_export_report.setMinimumHeight(36)
        self.btn_export_report.setEnabled(False)
        self.btn_export_report.clicked.connect(self._on_export_report_dialog)

        action_row.addWidget(self.btn_start)
        action_row.addWidget(self.btn_cancel)
        action_row.addStretch(1)
        action_row.addWidget(self.btn_export_report)
        root_layout.addLayout(action_row)

        self.progress_bar = QProgressBar()
        self.progress_bar.setMinimum(0)
        self.progress_bar.setMaximum(1)
        self.progress_bar.setValue(0)
        self.progress_bar.setFormat("%v / %m Dateien (%p%)")
        root_layout.addWidget(self.progress_bar)

        self.status_label = QLabel("")
        self.status_label.setWordWrap(True)
        root_layout.addWidget(self.status_label)

        self.log_view = QPlainTextEdit()
        self.log_view.setReadOnly(True)
        mono_font = QFont("Consolas")
        mono_font.setStyleHint(QFont.StyleHint.Monospace)
        mono_font.setPointSize(9)
        self.log_view.setFont(mono_font)
        self.log_view.setMinimumHeight(130)
        root_layout.addWidget(self.log_view, 2)

    def _on_language_changed(self, idx: int) -> None:
        code = self.ui_lang_combo.itemData(idx) or "de"
        if code in SUPPORTED_LANGUAGES:
            set_language(code)
            update_app_config({"ui_language": code})
            self.retranslate_ui()
            self._apply_lo_badge_text()

    def retranslate_ui(self) -> None:
        self.setWindowTitle(tr("window_title"))
        self.subtitle_label.setText(tr("subtitle"))
        self.ui_lang_label.setText(tr("label_ui_lang"))
        self.btn_install_bundled_lo.setText(tr("btn_install_bundled_lo"))
        self.btn_choose_lo.setText(tr("btn_choose_lo"))

        self.group_folders.setTitle(tr("group_folders"))
        self.btn_add_folder.setText(tr("btn_add_folder"))
        self.btn_add_files.setText(tr("btn_add_files"))
        self.btn_remove_selected.setText(tr("btn_remove_selected"))
        self.btn_clear_list.setText(tr("btn_clear_list"))

        self.group_options.setTitle(tr("group_options"))
        self.chk_docx.setText(tr("chk_docx"))
        self.chk_pdf.setText(tr("chk_pdf"))
        self.chk_odg.setText(tr("chk_odg"))
        self.radio_inplace.setText(tr("radio_inplace"))
        self.radio_separate.setText(tr("radio_separate"))
        self.btn_choose_dest.setText(tr("btn_choose_dest"))
        self.chk_recursive.setText(tr("chk_recursive"))
        self.chk_overwrite.setText(tr("chk_overwrite"))
        self.safety_label.setText(tr("safety_hint"))

        self.btn_start.setText(tr("btn_start"))
        self.btn_cancel.setText(tr("btn_cancel"))
        self.btn_export_report.setText(tr("btn_export_report"))

        # Accessibility names for screen readers & P-022 parity
        self.source_list.setAccessibleName(tr("group_folders"))
        self.log_view.setAccessibleName("Statusprotokoll")
        self.progress_bar.setAccessibleName("Fortschrittsanzeige")
        self.lo_badge.setAccessibleName("LibreOffice-Status")

        if self._worker is None and self._last_report is None:
            self.status_label.setText(tr("status_ready"))
        self._apply_lo_badge_text()

    def refresh_libreoffice_status(self) -> LibreOfficeDetection:
        self._lo_detection = detect_libreoffice(
            app_root=self._app_root,
            manual_path=self._manual_soffice,
            include_system=self._include_system_lo,
        )
        self._apply_lo_badge_text()
        return self._lo_detection

    def _apply_lo_badge_text(self) -> None:
        det = self._lo_detection
        if det is None:
            return
        if det.tier == "portable":
            self.lo_badge.setText(tr("badge_lo_portable"))
            self.lo_badge.setStyleSheet(
                "background-color: #e6f4ea; color: #0b6e4f; border: 1px solid #0b6e4f; border-radius: 4px; font-weight: bold;"
            )
            self.btn_install_bundled_lo.setVisible(False)
        elif det.tier == "system":
            self.lo_badge.setText(tr("badge_lo_system"))
            self.lo_badge.setStyleSheet(
                "background-color: #e6f4ea; color: #0b6e4f; border: 1px solid #0b6e4f; border-radius: 4px; font-weight: bold;"
            )
            self.btn_install_bundled_lo.setVisible(False)
        elif det.tier == "manual":
            self.lo_badge.setText(tr("badge_lo_manual"))
            self.lo_badge.setStyleSheet(
                "background-color: #e0f2fe; color: #0369a1; border: 1px solid #0369a1; border-radius: 4px; font-weight: bold;"
            )
            self.btn_install_bundled_lo.setVisible(False)
        elif det.tier == "installer":
            self.lo_badge.setText(tr("badge_lo_installer"))
            self.lo_badge.setStyleSheet(
                "background-color: #fef3c7; color: #92400e; border: 1px solid #d97706; border-radius: 4px; font-weight: bold;"
            )
            self.btn_install_bundled_lo.setVisible(True)
        else:
            self.lo_badge.setText(tr("badge_lo_missing"))
            self.lo_badge.setStyleSheet(
                "background-color: #fee2e2; color: #991b1b; border: 1px solid #dc2626; border-radius: 4px; font-weight: bold;"
            )
            self.btn_install_bundled_lo.setVisible(False)
        self.lo_badge.setToolTip(det.detail)

    def set_manual_soffice_path(self, path: str | Path | None) -> LibreOfficeDetection:
        cleaned = str(path or "").strip()
        self._manual_soffice = cleaned or None
        update_app_config({"manual_soffice_path": self._manual_soffice or ""})
        return self.refresh_libreoffice_status()

    def _on_choose_soffice_dialog(self) -> None:
        initial = str(self._lo_detection.soffice_path.parent) if (self._lo_detection and self._lo_detection.soffice_path) else ""
        chosen, _ = QFileDialog.getOpenFileName(
            self,
            "LibreOffice soffice.com / soffice.exe auswählen",
            initial,
            "LibreOffice (soffice.com soffice.exe);;Alle Dateien (*.*)",
        )
        if chosen:
            self.set_manual_soffice_path(chosen)
            self._append_log(f"LibreOffice gesetzt: {chosen}")

    def _on_install_bundled_libreoffice(self) -> None:
        if not self._lo_detection or not self._lo_detection.installer_path:
            return
        try:
            launch_bundled_installer(self._lo_detection.installer_path)
            self._append_log(f"Installer gestartet: {self._lo_detection.installer_path}")
        except Exception as exc:
            QMessageBox.critical(self, "Installer-Fehler", str(exc))

    def _update_destination_controls(self) -> None:
        separate = self.radio_separate.isChecked()
        self.dest_edit.setEnabled(separate)
        self.btn_choose_dest.setEnabled(separate)

    def _on_choose_destination_dialog(self) -> None:
        chosen = QFileDialog.getExistingDirectory(self, "Zielordner auswählen", self.dest_edit.text().strip())
        if chosen:
            self.dest_edit.setText(chosen)

    def add_source_path(self, raw_path: str | Path) -> bool:
        cleaned = str(raw_path or "").strip().strip("\"'")
        if not cleaned:
            return False
        try:
            raw_candidate = Path(os.path.expandvars(os.path.expanduser(cleaned)))
            if has_link_or_junction_in_chain(raw_candidate):
                return False
            resolved = raw_candidate.resolve()
        except (OSError, ValueError):
            return False
        if not resolved.exists():
            return False
        if resolved.is_file():
            allowed = {".pub", ".odg"} if self._allow_odg_input else {".pub"}
            if resolved.suffix.lower() not in allowed:
                return False

        norm_target = os.path.normcase(str(resolved))
        for i in range(self.source_list.count()):
            existing = self.source_list.item(i).data(Qt.ItemDataRole.UserRole)
            if existing and os.path.normcase(str(existing)) == norm_target:
                return False

        prefix = "📁" if resolved.is_dir() else "📄"
        item = QListWidgetItem(f"{prefix}  {resolved}")
        item.setData(Qt.ItemDataRole.UserRole, str(resolved))
        item.setToolTip(str(resolved))
        self.source_list.addItem(item)
        return True

    def add_source_paths(self, paths: Sequence[str | Path]) -> int:
        added = 0
        for p in paths:
            if self.add_source_path(p):
                added += 1
        return added

    def get_source_paths(self) -> list[str]:
        return [
            str(self.source_list.item(i).data(Qt.ItemDataRole.UserRole))
            for i in range(self.source_list.count())
        ]

    def _on_add_folder_dialog(self) -> None:
        chosen = QFileDialog.getExistingDirectory(self, "Ordner mit Publisher-Dateien (.pub) hinzufügen", "")
        if chosen:
            self.add_source_path(chosen)

    def _on_add_files_dialog(self) -> None:
        filt = "Publisher-Dateien (*.pub *.odg)" if self._allow_odg_input else "Publisher-Dateien (*.pub)"
        files, _ = QFileDialog.getOpenFileNames(self, "Publisher-Dateien auswählen", "", filt)
        if files:
            self.add_source_paths(files)

    def remove_selected_sources(self) -> None:
        for item in self.source_list.selectedItems():
            row = self.source_list.row(item)
            if row >= 0:
                self.source_list.takeItem(row)

    def clear_sources(self) -> None:
        self.source_list.clear()
        if self._worker is None:
            self.status_label.setText(tr("status_ready"))
            self.status_label.setStyleSheet("")

    def _show_source_context_menu(self, pos) -> None:
        selected = self.source_list.selectedItems()
        if not selected:
            return
        menu = QMenu(self)
        first_path = selected[0].data(Qt.ItemDataRole.UserRole)
        if first_path:
            act_open = QAction("Im Explorer öffnen", self)
            act_open.triggered.connect(lambda: _open_local_path(first_path))
            menu.addAction(act_open)
            menu.addSeparator()
        act_remove = QAction(tr("btn_remove_selected"), self)
        act_remove.triggered.connect(self.remove_selected_sources)
        menu.addAction(act_remove)
        menu.exec(self.source_list.mapToGlobal(pos))

    def _append_log(self, line: str) -> None:
        stamp = datetime.now().strftime("%H:%M:%S")
        self.log_view.appendPlainText(f"[{stamp}] {line}")

    def _selected_formats(self) -> tuple[str, ...]:
        fmts: list[str] = []
        if self.chk_docx.isChecked():
            fmts.append("docx")
        if self.chk_pdf.isChecked():
            fmts.append("pdf")
        if self.chk_odg.isChecked():
            fmts.append("odg")
        return tuple(fmts)

    def _set_busy(self, busy: bool) -> None:
        self.btn_start.setEnabled(not busy)
        self.btn_cancel.setEnabled(busy)
        self.btn_add_folder.setEnabled(not busy)
        self.btn_add_files.setEnabled(not busy)
        self.btn_remove_selected.setEnabled(not busy)
        self.btn_clear_list.setEnabled(not busy)
        self.chk_docx.setEnabled(not busy)
        self.chk_pdf.setEnabled(not busy)
        self.chk_odg.setEnabled(not busy)
        self.radio_inplace.setEnabled(not busy)
        self.radio_separate.setEnabled(not busy)
        self.chk_recursive.setEnabled(not busy)
        self.chk_overwrite.setEnabled(not busy)
        self.btn_choose_lo.setEnabled(not busy)
        if busy:
            self.dest_edit.setEnabled(False)
            self.btn_choose_dest.setEnabled(False)
        else:
            self._update_destination_controls()

    def start_conversion(self) -> bool:
        """Validates inputs and starts the background ConversionWorker. Returns True if started."""
        if self._worker is not None and self._worker.isRunning():
            return False

        sources = self.get_source_paths()
        if not sources:
            self.status_label.setText(tr("status_no_sources"))
            self.status_label.setStyleSheet("color: #b45309; font-weight: bold;")
            return False

        formats = self._selected_formats()
        if not formats:
            self.status_label.setText(tr("status_no_formats"))
            self.status_label.setStyleSheet("color: #b45309; font-weight: bold;")
            return False

        in_place = self.radio_inplace.isChecked()
        dest_dir: Path | None = None
        if not in_place:
            raw_dest = self.dest_edit.text().strip().strip("\"'")
            if not raw_dest:
                self.status_label.setText(tr("status_no_dest"))
                self.status_label.setStyleSheet("color: #b45309; font-weight: bold;")
                return False
            raw_dest_path = Path(raw_dest)
            if has_link_or_junction_in_chain(raw_dest_path):
                self.status_label.setText("Sicherheitsstopp: Zielordner darf kein Symlink oder keine Junction sein.")
                self.status_label.setStyleSheet("color: #991b1b; font-weight: bold;")
                return False
            dest_dir = raw_dest_path

        det = self.refresh_libreoffice_status()
        if not det.is_ready or det.soffice_path is None:
            self.status_label.setText(tr("status_lo_missing"))
            self.status_label.setStyleSheet("color: #991b1b; font-weight: bold;")
            return False

        options = ConversionOptions(
            formats=formats,
            in_place=in_place,
            destination_dir=dest_dir,
            recursive=self.chk_recursive.isChecked(),
            overwrite_existing=self.chk_overwrite.isChecked(),
            soffice_path=det.soffice_path,
            app_root=self._app_root,
            allow_odg_input=self._allow_odg_input,
        )

        self.log_view.clear()
        mode_txt = "In-Place (neben Originaldatei)" if in_place else f"Zielordner: {dest_dir}"
        self._append_log(f"Starte Lauf | Formate: {', '.join(formats)} | Modus: {mode_txt}")
        self._append_log(f"LibreOffice ({det.tier}): {det.soffice_path}")

        self.progress_bar.setMinimum(0)
        self.progress_bar.setMaximum(1)
        self.progress_bar.setValue(0)
        self.status_label.setStyleSheet("")
        self.btn_export_report.setEnabled(False)

        self._set_busy(True)
        self._worker = ConversionWorker(sources=sources, options=options, parent=self)
        self._worker.progress_step.connect(self._on_worker_progress)
        self._worker.file_finished.connect(self._on_worker_file_done)
        self._worker.batch_finished.connect(self._on_worker_batch_finished)
        self._worker.batch_failed.connect(self._on_worker_batch_failed)
        self._worker.start()
        return True

    def cancel_conversion(self) -> None:
        if self._worker is not None and self._worker.isRunning():
            self.btn_cancel.setEnabled(False)
            self._append_log("Abbruch angefordert – laufender LibreOffice-Prozess wird sauber gestoppt ...")
            self._worker.request_cancel()

    def _on_worker_progress(self, idx: int, total: int, filepath: str) -> None:
        self.progress_bar.setMaximum(max(1, total))
        self.progress_bar.setValue(max(0, idx - 1))
        self.status_label.setText(tr("status_processing", idx=idx, total=total, name=Path(filepath).name))

    def _on_worker_file_done(self, idx: int, total: int, result_obj: object) -> None:
        res: FileConversionResult = result_obj  # type: ignore[assignment]
        self.progress_bar.setMaximum(max(1, total))
        self.progress_bar.setValue(idx)
        icon_map = {
            "ok": "✓",
            "skipped_existing": "↷",
            "cloud_only": "☁",
            "invalid_signature": "⚠",
            "error": "✗",
            "cancelled": "⏹",
        }
        icon = icon_map.get(res.overall_status, "•")
        self._append_log(f"{icon} [{idx}/{total}] {res.source_path} -> {res.message}")

    def _persist_automatic_reports(self, report: BatchConversionReport) -> None:
        stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
        try:
            logs_dir = get_config_dir() / "logs"
            logs_dir.mkdir(parents=True, exist_ok=True)
            csv_p = write_csv_report(report, logs_dir / f"PUB-Rettung-Protokoll-{stamp}.csv")
            json_p = write_json_report(report, logs_dir / f"PUB-Rettung-Bericht-{stamp}.json")
            self._append_log(f"Protokoll gespeichert: {csv_p}")
            if not report.in_place and report.destination_dir and report.total_files > 0:
                dest = Path(report.destination_dir)
                write_csv_report(report, dest / f"PUB-Rettung-Protokoll-{stamp}.csv")
                write_json_report(report, dest / f"PUB-Rettung-Bericht-{stamp}.json")
            _ = json_p
        except OSError as exc:
            self._append_log(f"Hinweis: Automatisches Log konnte nicht geschrieben werden ({exc}).")

    def _on_worker_batch_finished(self, report_obj: object) -> None:
        report: BatchConversionReport = report_obj  # type: ignore[assignment]
        self._last_report = report
        self._worker = None
        self._set_busy(False)
        self.btn_export_report.setEnabled(True)

        for warn in report.scan_warnings:
            self._append_log(f"⚠ Scan-Warnung: {warn}")

        if report.total_files > 0:
            self._persist_automatic_reports(report)

        if report.cancelled:
            msg = tr("status_cancelled", done=report.total_files)
            self.status_label.setText(msg)
            self.status_label.setStyleSheet("color: #b45309; font-weight: bold;")
            self._append_log(msg)
        elif report.total_files == 0:
            msg = tr("status_no_pub_found")
            self.status_label.setText(msg)
            self.status_label.setStyleSheet("color: #b45309; font-weight: bold;")
            self._append_log(msg)
        else:
            msg = tr(
                "status_done",
                converted=report.converted_count,
                skipped=report.skipped_count,
                errors=report.error_count,
                total=report.total_files,
            )
            self.status_label.setText(msg)
            color = "#0b6e4f" if report.error_count == 0 else "#b45309"
            self.status_label.setStyleSheet(f"color: {color}; font-weight: bold;")
            self._append_log(msg)

    def _on_worker_batch_failed(self, err_msg: str) -> None:
        self._worker = None
        self._set_busy(False)
        self.status_label.setText(f"Fehler: {err_msg}")
        self.status_label.setStyleSheet("color: #991b1b; font-weight: bold;")
        self._append_log(f"✗ Schwerer Fehler: {err_msg}")

    def export_last_report(self, target_path: str | Path) -> Path | None:
        if self._last_report is None:
            return None
        target = Path(target_path)
        if target.suffix.lower() == ".json":
            written = write_json_report(self._last_report, target)
        else:
            if target.suffix.lower() != ".csv":
                target = target.with_suffix(".csv")
            written = write_csv_report(self._last_report, target)
        self.status_label.setText(tr("status_report_saved", path=written.name))
        return written

    def _on_export_report_dialog(self) -> None:
        if self._last_report is None:
            return
        stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
        default_name = f"PUB-Rettung-Protokoll-{stamp}.csv"
        chosen, _ = QFileDialog.getSaveFileName(
            self,
            "Abschlussbericht speichern",
            default_name,
            "CSV-Bericht (*.csv);;JSON-Bericht (*.json)",
        )
        if chosen:
            try:
                self.export_last_report(chosen)
            except OSError as exc:
                QMessageBox.warning(self, "Bericht-Fehler", str(exc))

    def closeEvent(self, event) -> None:
        if self._worker is not None and self._worker.isRunning():
            self._worker.request_cancel()
            self._worker.wait(5000)
        event.accept()


def launch_gui(initial_paths: Sequence[str] | None = None) -> int:
    app = QApplication.instance() or QApplication(sys.argv)
    win = PublisherRescueWindow()
    if initial_paths:
        win.add_source_paths(initial_paths)
    win.show()
    return int(app.exec())


def main() -> int:
    return launch_gui(sys.argv[1:])


if __name__ == "__main__":
    raise SystemExit(main())
