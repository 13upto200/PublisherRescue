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
    $sourcePath = Resolve-NormalizedPath -Path $Source
    $destinationPath = Resolve-NormalizedPath -Path $Destination
    $oneFile = [IO.File]::Exists($sourcePath)
    $isDir = [IO.Directory]::Exists($sourcePath)
    if (-not $oneFile -and -not $isDir) { throw "Quelle nicht gefunden: $sourcePath" }

    $destCheck = Test-SafeDestinationPath -SourcePath $sourcePath -DestinationPath $destinationPath -SourceIsFile $oneFile -Recursive ([bool]$Recursive)
    if (-not $destCheck.Ok) { throw $destCheck.Message }

    if ($LibreOffice) { $LibreOffice = Resolve-NormalizedPath -Path $LibreOffice } else { $LibreOffice = Find-LibreOffice }
    if (-not $LibreOffice -or -not [IO.File]::Exists($LibreOffice)) {
        throw 'LibreOffice fehlt. Installieren Sie LibreOffice und/oder verwenden Sie -LibreOffice <Pfad-zu-soffice.com>.'
    }
    if ($oneFile) {
        if ([IO.Path]::GetExtension($sourcePath) -ine '.pub') { throw 'Die Quelldatei muss die Erweiterung .pub haben.' }
        $root = Split-Path -Path $sourcePath -Parent
        $files = @([IO.FileInfo]::new($sourcePath))
    } else {
        $root = $sourcePath
        $scanArgs = @{ LiteralPath = $sourcePath; Filter = '*.pub'; File = $true; ErrorAction = 'Stop' }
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
        $stem = [IO.Path]::GetFileNameWithoutExtension($file.Name)
        $relativeDir = Get-RelativeSubdirectory -RootFolder $root -FileDirectory $file.DirectoryName
        $targetDir = if ($relativeDir) { Join-Path $destinationPath $relativeDir } else { $destinationPath }
        $pdfPath = Join-Path $targetDir ($stem + '.pdf')
        $odgPath = Join-Path $targetDir ($stem + '.odg')
        $pdfStatus = 'ausstehend'
        $odgStatus = if ($Odg) { 'ausstehend' } else { 'nicht gewählt' }
        $note = ''

        try {
            $inputCheck = Inspect-PublisherInput -Path $file.FullName
            if ($inputCheck.Status -ne 'ok') {
                $pdfErrors++
                $pdfStatus = switch ($inputCheck.Status) {
                    'cloud_placeholder' { 'offline/prüfen' }
                    'io_error'          { 'lesefehler' }
                    default             { 'ungültig/prüfen' }
                }
                $note = $inputCheck.Message
                Add-Result -Rows $rows -InputPath $file.FullName -Pdf $pdfPath -PdfStatus $pdfStatus -OdgPath $odgPath -OdgStatus 'nicht versucht' -Note $note
                Write-Output "[$pdfStatus] $($file.Name): $note"
                continue
            }

            if ([IO.File]::Exists($targetDir)) {
                throw "Zielunterordner wird durch eine bestehende Datei blockiert: $targetDir"
            }
            [IO.Directory]::CreateDirectory($targetDir) | Out-Null
            $stage = ''

            if ([IO.Directory]::Exists($pdfPath)) {
                $pdfStatus = 'fehler'
                $pdfErrors++
                $note = "Am PDF-Zielpfad existiert bereits ein gleichnamiger Ordner: $pdfPath"
            } elseif ([IO.File]::Exists($pdfPath)) {
                if (Test-PdfHeader $pdfPath) {
                    $pdfStatus = 'bestehend'
                } else {
                    $pdfStatus = 'bestehend/prüfen'
                    $invalidExists++
                    $note = 'Bestehende Datei hat keinen gültigen PDF-Header.'
                }
            } else {
                if (-not $stage) { $stage = Join-Path $temporaryRoot ([guid]::NewGuid().ToString('N')); [IO.Directory]::CreateDirectory($stage) | Out-Null }
                $r = Invoke-LocalConversion -OfficeExe $LibreOffice -ProfileUri $profileUri -InputFile $file.FullName `
                    -StageFolder $stage -Format 'pdf:draw_pdf_Export' -ExpectedFile ($stem + '.pdf') -TimeoutSeconds $TimeoutSeconds
                if ($r.Status -eq 'ok') {
                    [IO.File]::Move($r.File, $pdfPath)
                    $pdfStatus = 'ok'
                } else {
                    $pdfStatus = 'fehler'
                    $pdfErrors++
                    $note = $r.Message
                }
            }

            if ($Odg) {
                if ([IO.Directory]::Exists($odgPath)) {
                    $odgStatus = 'fehler'
                    $odgErrors++
                    $note = ($note + " ODG: Am ODG-Zielpfad existiert bereits ein gleichnamiger Ordner: $odgPath").Trim()
                } elseif ([IO.File]::Exists($odgPath)) {
                    if (Test-OdgHeader $odgPath) {
                        $odgStatus = 'bestehend'
                    } else {
                        $odgStatus = 'bestehend/prüfen'
                        $invalidExists++
                        $note = ($note + ' ODG: Bestehende Datei hat keinen gültigen ODG-/ZIP-Header.').Trim()
                    }
                } else {
                    if (-not $stage) { $stage = Join-Path $temporaryRoot ([guid]::NewGuid().ToString('N')); [IO.Directory]::CreateDirectory($stage) | Out-Null }
                    $rOdg = Invoke-LocalConversion -OfficeExe $LibreOffice -ProfileUri $profileUri -InputFile $file.FullName `
                        -StageFolder $stage -Format 'odg:draw8' -ExpectedFile ($stem + '.odg') -TimeoutSeconds $TimeoutSeconds
                    if ($rOdg.Status -eq 'ok') {
                        [IO.File]::Move($rOdg.File, $odgPath)
                        $odgStatus = 'ok'
                    } else {
                        $odgStatus = 'fehler'
                        $odgErrors++
                        $note = ($note + ' ODG: ' + $rOdg.Message).Trim()
                    }
                }
            }
        } catch {
            if ($pdfStatus -eq 'ausstehend') {
                $pdfStatus = 'fehler'
                $pdfErrors++
            } elseif ($Odg -and $odgStatus -eq 'ausstehend') {
                $odgStatus = 'fehler'
                $odgErrors++
            } else {
                $pdfErrors++
            }
            if ($Odg -and $odgStatus -eq 'ausstehend') { $odgStatus = 'nicht versucht' }
            $note = ($note + ' ' + $_.Exception.Message).Trim()
        }

        Add-Result -Rows $rows -InputPath $file.FullName -Pdf $pdfPath -PdfStatus $pdfStatus `
            -OdgPath $odgPath -OdgStatus $odgStatus -Note $note
        Write-Output "[$pdfStatus/$odgStatus] $($file.Name) $note"
    }
    $report = Join-Path $destinationPath ('PUB-Rettung-Protokoll-' + (Get-Date).ToString('yyyyMMdd-HHmmssfff') + '.csv')
    $rows | Export-Csv -LiteralPath $report -Delimiter ';' -NoTypeInformation -Encoding UTF8
    Write-Output "Bericht: $report"
    Write-Output "Dateien: $($files.Count); PDF-Fehler: $pdfErrors; ODG-Fehler: $odgErrors; vorhandene Ausgaben zu prüfen: $invalidExists"
    if (($pdfErrors + $odgErrors + $invalidExists) -gt 0) { exit 1 }
    exit 0
} catch {
    [Console]::Error.WriteLine('PUB-Rettung: ' + $_.Exception.Message)
    exit 2
} finally {
    if ($temporaryRoot -and [IO.Directory]::Exists($temporaryRoot)) {
        Remove-Item -LiteralPath $temporaryRoot -Recurse -Force -ErrorAction SilentlyContinue
    }
}
