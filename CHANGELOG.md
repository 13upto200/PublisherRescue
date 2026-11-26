# Changelog

## 2.0.0 — 2026-11-26

- Added PySide6 desktop GUI (`pub_rescue/gui.py`, modeled on `PDFtoPDFocr`) with multi-folder Drag & Drop scan list, live progress bar (`X / N`), live file log, instant cancellation, and CSV/JSON report export.
- Added shared zero-dependency Python core (`pub_rescue/core.py`) and Dual-Use JSON CLI (`python -m pub_rescue scan ... --json` and `detect-lo --json`).
- Changed default workflow to recursive multi-folder **In-Place** conversion, creating both editable Word (`.docx`) and archival PDF (`.pdf`) directly next to each source `.pub` file while keeping optional Separate-Folder mode.
- Implemented reliable 2-stage `.docx` pipeline (`soffice --convert-to pdf:draw_pdf_Export` followed by `soffice --infilter=writer_pdf_import --convert-to "docx:Office Open XML Text"`, with optional `pdf2docx` preference when installed) and isolated `UserInstallation` profile handling without host `PYTHONHOME`/`PYTHONPATH` leakage.
- Added OneDrive Cloud-Only placeholder attribute detection (`FILE_ATTRIBUTE_OFFLINE`, `FILE_ATTRIBUTE_RECALL_ON_OPEN`, `FILE_ATTRIBUTE_RECALL_ON_DATA_ACCESS`) and strict overwrite protection by default.
- Added 4-stage LibreOffice auto-detection (`Portable` folder runtime -> `System` install -> bundled offline `Installer` with 1-click GUI install button -> `Manual` selection).
- Added Windows complete distribution builder (`scripts/build_windows_bundle.py`, `PUB-Rettung.spec`, pure-ASCII launchers, and `THIRD_PARTY_LICENSES.txt` / `NOTICE` for `MIT`, `LGPL-3.0`, and `MPL-2.0`).

## 0.1.0 — 2026-11-20

- Initial development import of the existing GUI tool PUB-Rettung 1.0.
- Shared conversion core extracted from the GUI.
- Rejects files without the expected Publisher CFB/OLE header before conversion (false-positive protection).
- Added a scriptable PowerShell CLI and machine-readable CSV conversion results.
- Added bilingual README, agent skill and initial syntax tests.
- Plan-D repository and OneDrive mirror integration; no binary or Store release.
