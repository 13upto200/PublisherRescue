# Changelog

## [Unreleased]

### Fixed (2026-11-21)
- Prevented `StandardOutput`/`StandardError` pipe buffer deadlocks in `Invoke-LocalConversion` (`PubRettung.Core.ps1`) when LibreOffice emits >4 KB of console output by draining both streams asynchronously before awaiting process exit and decoupling the WinForms UI pump via an optional `-OnTick` callback.
- Added `Test-OdgHeader` (ZIP local header + central directory check) so corrupt or non-ZIP `.odg` exports and pre-existing broken `.odg` files are flagged (`error` / `bestehend/prüfen`, exit code `1`) instead of being reported as valid.
- Added `Inspect-PublisherInput` and `Test-CloudPlaceholderAttributes` (`Offline`, `RecallOnOpen`, `RecallOnDataAccess`) with `FileShare.ReadWrite | FileShare.Delete` and full-byte read loops so OneDrive cloud placeholders (`offline/prüfen`) and locked files (`lesefehler`) are neither hydrated unintentionally nor misclassified as invalid OLE2 headers.
- Enforced source/destination separation (`Test-SafeDestinationPath`), per-file error isolation in `Convert-Publisher.ps1` (preserving batch continuation and CSV report generation), directory-collision guards at `.pdf`/`.odg` target paths, wildcard-safe `[IO.File]::Move` for bracket/Umlaut paths, drive-root-safe `Get-DefaultDestinationPath` / `Get-RelativeSubdirectory`, and `$PWD`-aware `Resolve-NormalizedPath` across `PubRettung.Core.ps1`, `Convert-Publisher.ps1`, and `PUB-Rettung.ps1` so relative paths (`..\`, `.\`) honor PowerShell `Set-Location`.
- Added UTF-8 BOM verification for Windows PowerShell 5.1 Umlaut safety and 10 automated regression tests in `tests/Test-BugsweepResilience.ps1`.

## 0.1.0 — 2026-11-20

- Initial development import of the existing GUI tool PUB-Rettung 1.0.
- Shared conversion core extracted from the GUI.
- Rejects files without the expected Publisher CFB/OLE header before conversion (false-positive protection).
- Added a scriptable PowerShell CLI and machine-readable CSV conversion results.
- Added bilingual README, agent skill and initial syntax tests.
- Plan-D repository and OneDrive mirror integration; no binary or Store release.
