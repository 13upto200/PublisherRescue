# Changelog

## [Unreleased]

### Security (2026-12-20)
- Reject symlinks and NTFS mount-point junctions fail-closed across the full ancestor chain (`is_link_or_junction()`, `has_link_or_junction_in_chain()`) before path resolution in `inspect_input_file()`, `scan_sources()`, `resolve_output_paths()`, `_publish_staged_file()`, `write_csv_report()`, `write_json_report()`, LibreOffice discovery/installer helpers, and GUI/CLI wrappers, preventing outbound UNC/SMB metadata traversal and In-Place output clobbering outside scanned folders while remaining transparent to OneDrive Files On-Demand attributes.
- Classify output directory collisions (e.g. an existing `Flyer.pdf/` folder) as `"error"` instead of `"skipped_existing"`, write CSV/JSON reports atomically via `.tmp` + `os.replace()`, and pass canonical resolved source paths to `soffice`.
- Add a 32 MiB bounded ZIP stream cap (`MAX_XML_ENTRY_BYTES`), fail-safe handling for corrupt/encrypted ZIP streams and unsupported XML encodings, and strict XML DTD/entity rejection (`<!DOCTYPE` / `<!ENTITY`) in `is_valid_docx_file()`, `extract_docx_plain_text()`, and `is_valid_odg_file()`, and neutralize spreadsheet formula prefixes (`=`, `+`, `-`, `@`, `\t`, `\r`, `\n` including Unicode leading whitespace, `CWE-1236`) in `write_csv_report()`.
- Restrict bundled offline installer discovery/execution (`INSTALLER_GLOB_PATTERNS`, `launch_bundled_installer()`) and manual `soffice` resolution (`resolve_manual_soffice()`) to genuine `LibreOffice*` installers and `soffice`/`libreoffice` binaries.
- Enforce MIT/GPL frozen-bundle license isolation by disabling `pdf2docx` (`GPL-3.0-only` / `PyMuPDF` `AGPL-3.0`) under `sys.frozen` and excluding `pdf2docx`, `fitz`, and `pymupdf` in `PUB-Rettung.spec`; bump `dev` floor to `pytest>=9.1.1` (`GHSA-6w46-j5rx-g56g` / `CVE-2025-7117`), document `PyInstaller` (`GPL-2.0-or-later WITH Bootloader-exception`) in `THIRD_PARTY_LICENSES.txt`, and harden `.gitignore` against sync-conflict and lock-guard artifacts.

### Fixed (2026-11-21)
- Prevented `StandardOutput`/`StandardError` pipe buffer deadlocks in `Invoke-LocalConversion` (`PubRettung.Core.ps1`) when LibreOffice emits >4 KB of console output by draining both streams asynchronously before awaiting process exit and decoupling the WinForms UI pump via an optional `-OnTick` callback.
- Added `Test-OdgHeader` (ZIP local header + central directory check) so corrupt or non-ZIP `.odg` exports and pre-existing broken `.odg` files are flagged (`error` / `bestehend/prüfen`, exit code `1`) instead of being reported as valid.
- Added `Inspect-PublisherInput` and `Test-CloudPlaceholderAttributes` (`Offline`, `RecallOnOpen`, `RecallOnDataAccess`) with `FileShare.ReadWrite | FileShare.Delete` and full-byte read loops so OneDrive cloud placeholders (`offline/prüfen`) and locked files (`lesefehler`) are neither hydrated unintentionally nor misclassified as invalid OLE2 headers.
- Enforced source/destination separation (`Test-SafeDestinationPath`), per-file error isolation in `Convert-Publisher.ps1` (preserving batch continuation and CSV report generation), directory-collision guards at `.pdf`/`.odg` target paths, wildcard-safe `[IO.File]::Move` for bracket/Umlaut paths, drive-root-safe `Get-DefaultDestinationPath` / `Get-RelativeSubdirectory`, and `$PWD`-aware `Resolve-NormalizedPath` across `PubRettung.Core.ps1`, `Convert-Publisher.ps1`, and `PUB-Rettung.ps1` so relative paths (`..\`, `.\`) honor PowerShell `Set-Location`.
- Added UTF-8 BOM verification for Windows PowerShell 5.1 Umlaut safety and 10 automated regression tests in `tests/Test-BugsweepResilience.ps1`.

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
