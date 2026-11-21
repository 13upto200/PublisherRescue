#requires -Version 5.1
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$files = @('PUB-Rettung.ps1', 'PubRettung.Core.ps1', 'Convert-Publisher.ps1', 'tests\Test-Syntax.ps1', 'tests\Test-BugsweepResilience.ps1')
foreach ($name in $files) {
    $path = Join-Path $root $name
    $bytes = [IO.File]::ReadAllBytes($path)
    if ($bytes.Length -lt 3 -or $bytes[0] -ne 0xEF -or $bytes[1] -ne 0xBB -or $bytes[2] -ne 0xBF) {
        throw "UTF-8-BOM fehlt für Windows PowerShell 5.1 Umlaut-Sicherheit: $name"
    }
    $tokens = $null
    $errors = $null
    [void][System.Management.Automation.Language.Parser]::ParseFile($path, [ref]$tokens, [ref]$errors)
    if ($errors.Count -gt 0) {
        foreach ($item in $errors) { Write-Error "$name : $($item.Message)" }
        exit 1
    }
    Write-Output "OK Syntax & UTF-8-BOM: $name"
}
foreach ($name in @('README.md', 'LICENSE', 'SKILL.md', 'llms.txt', 'llm.txt', 'Start-PUB-Rettung.cmd')) {
    if (-not [IO.File]::Exists((Join-Path $root $name))) { throw "Pflichtdatei fehlt: $name" }
}
. (Join-Path $root 'PubRettung.Core.ps1')
$temp = [IO.Path]::GetTempFileName()
try {
    [IO.File]::WriteAllText($temp, 'not an OLE publisher file')
    if (Test-PublisherSignature $temp) { throw 'Plain-text renamed to .pub accepted unexpectedly.' }
    [IO.File]::WriteAllBytes($temp, [byte[]](0xD0,0xCF,0x11,0xE0,0xA1,0xB1,0x1A,0xE1))
    if (-not (Test-PublisherSignature $temp)) { throw 'OLE signature check rejects header.' }
} finally { Remove-Item -LiteralPath $temp -Force -ErrorAction SilentlyContinue }

& (Join-Path $PSScriptRoot 'Test-BugsweepResilience.ps1')
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
Write-Output 'Alle Syntax-, Signatur-, Mindeststruktur- und Resilienztests bestanden.'
