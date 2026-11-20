#requires -Version 5.1
<#
.SYNOPSIS
  Konvertiert Publisher-Dateien (.pub) lokal nach PDF und optional ODG.
.EXAMPLE
  .\Convert-Publisher.ps1 -Source 'C:\Dokumente\Publisher' -Destination 'C:\Dokumente\Gerettet' -Recursive -Odg
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string] $Source,
    [Parameter(Mandatory = $true)][string] $Destination,
    [switch] $Recursive,
    [switch] $Odg,
    [string] $LibreOffice = '',
    [ValidateRange(5,3600)][int] $TimeoutSeconds = 240
)
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'PubRettung.Core.ps1')

function Add-Result {
    param([System.Collections.ArrayList] $Rows, [string] $InputPath, [string] $Pdf,
          [string] $PdfStatus, [string] $OdgPath, [string] $OdgStatus, [string] $Note)
    [void]$Rows.Add([pscustomobject]@{
        'Publisher-Datei' = $InputPath
        'PDF-Datei' = $Pdf
        'PDF-Status' = $PdfStatus
        'ODG-Datei' = $OdgPath
        'ODG-Status' = $OdgStatus
        'Hinweis' = $Note
    })
}

$temporaryRoot = ''
$rows = New-Object System.Collections.ArrayList
$pdfErrors = 0
$odgErrors = 0
$invalidExists = 0
try {
    $sourcePath = [IO.Path]::GetFullPath($Source)
    $destinationPath = [IO.Path]::GetFullPath($Destination)
    if (-not (Test-Path -LiteralPath $sourcePath)) { throw "Quelle nicht gefunden: $sourcePath" }
    if (-not $LibreOffice) { $LibreOffice = Find-LibreOffice }
    if (-not $LibreOffice -or -not (Test-Path -LiteralPath $LibreOffice -PathType Leaf)) {
        throw 'LibreOffice fehlt. Installieren Sie LibreOffice und/oder verwenden Sie -LibreOffice <Pfad-zu-soffice.com>.'
    }
    $oneFile = Test-Path -LiteralPath $sourcePath -PathType Leaf
    if ($oneFile) {
        if ([IO.Path]::GetExtension($sourcePath) -ine '.pub') { throw 'Die Quelldatei muss die Erweiterung .pub haben.' }
        $root = Split-Path -Path $sourcePath -Parent
        $files = @(Get-Item -LiteralPath $sourcePath)
    } else {
        $root = $sourcePath
        $scanArgs = @{ LiteralPath=$sourcePath; Filter='*.pub'; File=$true; ErrorAction='Stop' }
        if ($Recursive) { $scanArgs.Recurse = $true }
        $files = @(Get-ChildItem @scanArgs | Where-Object { $_.Extension -ieq '.pub' -and -not $_.Name.StartsWith('~$') } | Sort-Object FullName)
    }
    if ($files.Count -eq 0) { Write-Output 'Keine Publisher-Dateien gefunden.'; exit 3 }
    [IO.Directory]::CreateDirectory($destinationPath) | Out-Null
    $temporaryRoot = Join-Path ([IO.Path]::GetTempPath()) ('PUB-Rettung-' + [guid]::NewGuid().ToString('N'))
    [IO.Directory]::CreateDirectory($temporaryRoot) | Out-Null
    $profileDir = Join-Path $temporaryRoot 'office-profile'
    [IO.Directory]::CreateDirectory($profileDir) | Out-Null
    $profileUri = ([Uri]::new($profileDir)).AbsoluteUri

    foreach ($file in $files) {
        $relativeDir = $file.DirectoryName.Substring($root.TrimEnd('\').Length).TrimStart('\')
        $targetDir = $destinationPath
        if ($relativeDir) { $targetDir = Join-Path $destinationPath $relativeDir }
        [IO.Directory]::CreateDirectory($targetDir) | Out-Null
        $stem = [IO.Path]::GetFileNameWithoutExtension($file.Name)
        $pdfPath = Join-Path $targetDir ($stem + '.pdf')
        $odgPath = Join-Path $targetDir ($stem + '.odg')
        $pdfStatus = 'ausstehend'
        $odgStatus = 'nicht gewählt'
        $note = ''
        if (-not (Test-PublisherSignature $file.FullName)) {
            $pdfErrors++
            $pdfStatus = 'ungültig/prüfen'
            $note = 'Keine typische Publisher-/OLE2-Dateisignatur; keine Konvertierung versucht.'
            Add-Result -Rows $rows -InputPath $file.FullName -Pdf $pdfPath -PdfStatus $pdfStatus -OdgPath $odgPath -OdgStatus 'nicht versucht' -Note $note
            Write-Output "[$pdfStatus] $($file.Name): $note"
            continue
        }
        $stage = Join-Path $temporaryRoot ([guid]::NewGuid().ToString('N'))
        [IO.Directory]::CreateDirectory($stage) | Out-Null
        if (Test-Path -LiteralPath $pdfPath -PathType Leaf) {
            if (Test-PdfHeader $pdfPath) { $pdfStatus = 'bestehend' }
            else { $pdfStatus = 'bestehend/prüfen'; $invalidExists++; $note = 'Bestehende Datei hat keinen gültigen PDF-Header.' }
        } else {
            $r = Invoke-LocalConversion -OfficeExe $LibreOffice -ProfileUri $profileUri -InputFile $file.FullName `
                -StageFolder $stage -Format 'pdf:draw_pdf_Export' -ExpectedFile ($stem + '.pdf') -TimeoutSeconds $TimeoutSeconds
            if ($r.Status -eq 'ok') {
                Move-Item -LiteralPath $r.File -Destination $pdfPath -ErrorAction Stop
                $pdfStatus = 'ok'
            } else { $pdfStatus = 'fehler'; $pdfErrors++; $note = $r.Message }
        }
        if ($Odg) {
            if (Test-Path -LiteralPath $odgPath -PathType Leaf) { $odgStatus = 'bestehend' }
            else {
                $r = Invoke-LocalConversion -OfficeExe $LibreOffice -ProfileUri $profileUri -InputFile $file.FullName `
                    -StageFolder $stage -Format 'odg:draw8' -ExpectedFile ($stem + '.odg') -TimeoutSeconds $TimeoutSeconds
                if ($r.Status -eq 'ok') {
                    Move-Item -LiteralPath $r.File -Destination $odgPath -ErrorAction Stop
                    $odgStatus = 'ok'
                } else { $odgStatus = 'fehler'; $odgErrors++; $note = ($note + ' ODG: ' + $r.Message).Trim() }
            }
        }
        Add-Result -Rows $rows -InputPath $file.FullName -Pdf $pdfPath -PdfStatus $pdfStatus `
            -OdgPath $odgPath -OdgStatus $odgStatus -Note $note
        Write-Output "[$pdfStatus/$odgStatus] $($file.Name) $note"
    }
    $report = Join-Path $destinationPath ('PUB-Rettung-Protokoll-' + (Get-Date).ToString('yyyyMMdd-HHmmssfff') + '.csv')
    $rows | Export-Csv -LiteralPath $report -Delimiter ';' -NoTypeInformation -Encoding UTF8
    Write-Output "Bericht: $report"
    Write-Output "Dateien: $($files.Count); PDF-Fehler: $pdfErrors; ODG-Fehler: $odgErrors; vorhandene PDFs zu prüfen: $invalidExists"
    if (($pdfErrors + $odgErrors + $invalidExists) -gt 0) { exit 1 }
    exit 0
} catch {
    [Console]::Error.WriteLine('PUB-Rettung: ' + $_.Exception.Message)
    exit 2
} finally {
    if ($temporaryRoot -and (Test-Path -LiteralPath $temporaryRoot)) {
        Remove-Item -LiteralPath $temporaryRoot -Recurse -Force -ErrorAction SilentlyContinue
    }
}
