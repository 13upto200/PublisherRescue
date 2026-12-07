#requires -Version 5.1
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

$root = Split-Path -Parent $PSScriptRoot
$corePath = Join-Path $root 'PubRettung.Core.ps1'
$cliPath = Join-Path $root 'Convert-Publisher.ps1'
. $corePath

$oleHeader = [byte[]](0xD0,0xCF,0x11,0xE0,0xA1,0xB1,0x1A,0xE1,0x01,0x02,0x03,0x04,0x05,0x06,0x07,0x08)
$psExe = (Get-Process -Id $PID).Path
if (-not $psExe -or -not (Test-Path -LiteralPath $psExe -PathType Leaf)) {
    $psExe = Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'
}

function New-TestDir {
    $p = Join-Path ([IO.Path]::GetTempPath()) ('pubrescue-test-' + [guid]::NewGuid().ToString('N'))
    [IO.Directory]::CreateDirectory($p) | Out-Null
    return $p
}

function Write-ValidOdgZip([string] $Path) {
    $fs = [IO.File]::Open($Path, [IO.FileMode]::Create, [IO.FileAccess]::ReadWrite, [IO.FileShare]::None)
    try {
        $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Create, $false)
        try {
            $entry = $zip.CreateEntry('mimetype', [System.IO.Compression.CompressionLevel]::NoCompression)
            $sw = New-Object System.IO.StreamWriter($entry.Open(), [System.Text.Encoding]::ASCII)
            try { $sw.Write('application/vnd.oasis.opendocument.graphics') } finally { $sw.Dispose() }
        } finally {
            $zip.Dispose()
        }
    } finally {
        $fs.Dispose()
    }
}

function New-FakeLibreOffice([string] $Dir, [string] $Mode = 'valid') {
    $helper = Join-Path $Dir ('fake_lo_' + $Mode + '.ps1')
    $cmd = Join-Path $Dir ('fake_lo_' + $Mode + '.cmd')
    $scriptBody = @'
param([string] $Mode)
$fmt = ''
$outDir = ''
$rest = @($args)
for ($i = 0; $i -lt $rest.Count; $i++) {
    if ($rest[$i] -eq '--convert-to' -and ($i + 1) -lt $rest.Count) { $fmt = $rest[$i + 1] }
    if ($rest[$i] -eq '--outdir' -and ($i + 1) -lt $rest.Count) { $outDir = $rest[$i + 1] }
}
$inFile = $rest[$rest.Count - 1]
$stem = [IO.Path]::GetFileNameWithoutExtension($inFile)
if ($Mode -eq 'noisy') {
    [Console]::Error.WriteLine(('WARN-STDERR-' * 4096))
    [Console]::Out.WriteLine(('INFO-STDOUT-' * 4096))
}
if ($fmt -like 'pdf*') {
    $pdfOut = Join-Path $outDir ($stem + '.pdf')
    [IO.File]::WriteAllBytes($pdfOut, [Text.Encoding]::ASCII.GetBytes("%PDF-1.4`n1 0 obj<<>>endobj`n%%EOF"))
} elseif ($fmt -like 'odg*') {
    $odgOut = Join-Path $outDir ($stem + '.odg')
    if ($Mode -eq 'corrupt_odg') {
        [IO.File]::WriteAllBytes($odgOut, [Text.Encoding]::ASCII.GetBytes('NOT_A_VALID_ZIP_CONTAINER_DATA'))
    } else {
        Add-Type -AssemblyName System.IO.Compression
        $fs = [IO.File]::Open($odgOut, [IO.FileMode]::Create, [IO.FileAccess]::ReadWrite, [IO.FileShare]::None)
        try {
            $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Create, $false)
            try {
                $e = $zip.CreateEntry('mimetype')
                $w = New-Object System.IO.StreamWriter($e.Open(), [System.Text.Encoding]::ASCII)
                try { $w.Write('application/vnd.oasis.opendocument.graphics') } finally { $w.Dispose() }
            } finally { $zip.Dispose() }
        } finally { $fs.Dispose() }
    }
}
exit 0
'@
    [IO.File]::WriteAllText($helper, $scriptBody, [System.Text.UTF8Encoding]::new($true))
    $cmdBody = "@echo off`r`n`"$psExe`" -NoProfile -ExecutionPolicy Bypass -File `"$helper`" $Mode %*`r`n"
    [IO.File]::WriteAllText($cmd, $cmdBody, [System.Text.Encoding]::ASCII)
    return $cmd
}

$passed = 0
$failed = 0

function Run-Test([string] $Name, [scriptblock] $Body) {
    try {
        & $Body
        $script:passed++
        Write-Output "[PASS] $Name"
    } catch {
        $script:failed++
        Write-Output "[FAIL] $Name :: $($_.Exception.Message)"
    }
}

Run-Test '1. Pipe deadlock prevention on large stdout/stderr (>96KB)' {
    $tmp = New-TestDir
    try {
        $lo = New-FakeLibreOffice $tmp 'noisy'
        $stage = Join-Path $tmp 'stage'
        [IO.Directory]::CreateDirectory($stage) | Out-Null
        $sw = [Diagnostics.Stopwatch]::StartNew()
        $res = Invoke-LocalConversion -OfficeExe $lo -ProfileUri 'file:///C:/tmp' -InputFile 'C:\dummy\sample.pub' `
            -StageFolder $stage -Format 'pdf:draw_pdf_Export' -ExpectedFile 'sample.pdf' -TimeoutSeconds 25
        $sw.Stop()
        if ($res.Status -ne 'ok') { throw "Expected status ok, got $($res.Status): $($res.Message)" }
        if ($sw.Elapsed.TotalSeconds -ge 22.0) { throw "Conversion hung near timeout ($($sw.Elapsed.TotalSeconds)s)" }
    } finally { Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue }
}

Run-Test '2. ODG ZIP header validation and corrupt existing ODG detection' {
    $tmp = New-TestDir
    try {
        if (-not (Get-Command Test-OdgHeader -ErrorAction SilentlyContinue)) { throw 'Test-OdgHeader function missing' }
        $badOdg = Join-Path $tmp 'bad.odg'
        [IO.File]::WriteAllBytes($badOdg, [Text.Encoding]::ASCII.GetBytes('NOT_A_ZIP_FILE_123456789012345'))
        if (Test-OdgHeader $badOdg) { throw 'Test-OdgHeader accepted non-ZIP file' }

        $goodOdg = Join-Path $tmp 'good.odg'
        Write-ValidOdgZip $goodOdg
        if (-not (Test-OdgHeader $goodOdg)) { throw 'Test-OdgHeader rejected valid ODG ZIP' }

        $loBad = New-FakeLibreOffice $tmp 'corrupt_odg'
        $stage = Join-Path $tmp 'stage'
        [IO.Directory]::CreateDirectory($stage) | Out-Null
        $res = Invoke-LocalConversion -OfficeExe $loBad -ProfileUri 'file:///C:/tmp' -InputFile 'C:\dummy\sample.pub' `
            -StageFolder $stage -Format 'odg:draw8' -ExpectedFile 'sample.odg' -TimeoutSeconds 25
        if ($res.Status -ne 'error') { throw "Expected corrupt ODG export to fail, got $($res.Status)" }

        $src = Join-Path $tmp 'src'
        $dst = Join-Path $tmp 'dst'
        [IO.Directory]::CreateDirectory($src) | Out-Null
        [IO.Directory]::CreateDirectory($dst) | Out-Null
        [IO.File]::WriteAllBytes((Join-Path $src 'doc.pub'), $oleHeader)
        [IO.File]::WriteAllBytes((Join-Path $dst 'doc.pdf'), [Text.Encoding]::ASCII.GetBytes('%PDF-1.4 valid existing'))
        [IO.File]::WriteAllBytes((Join-Path $dst 'doc.odg'), [Text.Encoding]::ASCII.GetBytes('CORRUPT_EXISTING_ODG_DATA'))
        $loGood = New-FakeLibreOffice $tmp 'valid'
        & $psExe -NoProfile -ExecutionPolicy Bypass -File $cliPath -Source $src -Destination $dst -Odg -LibreOffice $loGood | Out-Null
        if ($LASTEXITCODE -ne 1) { throw "Expected exit code 1 for corrupt existing ODG, got $LASTEXITCODE" }
        $csv = Get-ChildItem -LiteralPath $dst -Filter 'PUB-Rettung-Protokoll-*.csv' | Select-Object -First 1
        $row = Import-Csv -LiteralPath $csv.FullName -Delimiter ';' | Select-Object -First 1
        if ($row.'ODG-Status' -ne 'bestehend/prüfen') { throw "Expected ODG-Status 'bestehend/prüfen', got '$($row.'ODG-Status')'" }

        # Positiver ODG-only-Lauf bei bereits vorhandener gültiger PDF-Datei:
        $dst2 = Join-Path $tmp 'dst_odg_only'
        [IO.Directory]::CreateDirectory($dst2) | Out-Null
        [IO.File]::WriteAllBytes((Join-Path $dst2 'doc.pdf'), [Text.Encoding]::ASCII.GetBytes('%PDF-1.4 valid existing'))
        & $psExe -NoProfile -ExecutionPolicy Bypass -File $cliPath -Source $src -Destination $dst2 -Odg -LibreOffice $loGood | Out-Null
        if ($LASTEXITCODE -ne 0) { throw "Expected exit code 0 for ODG-only conversion with existing valid PDF, got $LASTEXITCODE" }
        if (-not (Test-OdgHeader (Join-Path $dst2 'doc.odg'))) { throw 'Expected valid ODG to be created alongside existing PDF' }
        $csv2 = Get-ChildItem -LiteralPath $dst2 -Filter 'PUB-Rettung-Protokoll-*.csv' | Select-Object -First 1
        $row2 = Import-Csv -LiteralPath $csv2.FullName -Delimiter ';' | Select-Object -First 1
        if ($row2.'PDF-Status' -ne 'bestehend' -or $row2.'ODG-Status' -ne 'ok') {
            throw "Expected PDF-Status='bestehend' and ODG-Status='ok', got '$($row2.'PDF-Status')' / '$($row2.'ODG-Status')'"
        }
    } finally { Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue }
}

Run-Test '3. Shared write-handle tolerance and honest locked-file io_error reporting' {
    $tmp = New-TestDir
    try {
        if (-not (Get-Command Inspect-PublisherInput -ErrorAction SilentlyContinue)) { throw 'Inspect-PublisherInput missing' }
        $sharedPub = Join-Path $tmp 'shared.pub'
        [IO.File]::WriteAllBytes($sharedPub, $oleHeader)
        $writerHandle = [IO.File]::Open($sharedPub, [IO.FileMode]::Open, [IO.FileAccess]::ReadWrite, [IO.FileShare]::Read)
        try {
            if (-not (Test-PublisherSignature $sharedPub)) { throw 'Test-PublisherSignature failed when file opened with FileShare.Read' }
            $insp = Inspect-PublisherInput $sharedPub
            if ($insp.Status -ne 'ok') { throw "Expected status ok under shared write handle, got $($insp.Status)" }
        } finally { $writerHandle.Dispose() }

        $lockedDir = Join-Path $tmp 'locked_src'
        $dst = Join-Path $tmp 'locked_dst'
        [IO.Directory]::CreateDirectory($lockedDir) | Out-Null
        [IO.Directory]::CreateDirectory($dst) | Out-Null
        $exclPub = Join-Path $lockedDir 'exclusive.pub'
        [IO.File]::WriteAllBytes($exclPub, $oleHeader)
        $exclHandle = [IO.File]::Open($exclPub, [IO.FileMode]::Open, [IO.FileAccess]::ReadWrite, [IO.FileShare]::None)
        try {
            $insp2 = Inspect-PublisherInput $exclPub
            if ($insp2.Status -ne 'io_error') { throw "Expected io_error on exclusive lock, got $($insp2.Status)" }
            $lo = New-FakeLibreOffice $tmp 'valid'
            & $psExe -NoProfile -ExecutionPolicy Bypass -File $cliPath -Source $lockedDir -Destination $dst -LibreOffice $lo | Out-Null
            if ($LASTEXITCODE -ne 1) { throw "Expected exit 1 on locked input, got $LASTEXITCODE" }
            $csv = Get-ChildItem -LiteralPath $dst -Filter 'PUB-Rettung-Protokoll-*.csv' | Select-Object -First 1
            $row = Import-Csv -LiteralPath $csv.FullName -Delimiter ';' | Select-Object -First 1
            if ($row.'PDF-Status' -ne 'lesefehler') { throw "Expected PDF-Status 'lesefehler', got '$($row.'PDF-Status')'" }
        } finally { $exclHandle.Dispose() }
    } finally { Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue }
}

Run-Test '4. OneDrive / Offline cloud-placeholder preflight without hydration' {
    $tmp = New-TestDir
    try {
        if (-not (Get-Command Test-CloudPlaceholderAttributes -ErrorAction SilentlyContinue)) { throw 'Test-CloudPlaceholderAttributes missing' }
        if (-not (Test-CloudPlaceholderAttributes 0x00400000)) { throw 'Did not detect FILE_ATTRIBUTE_RECALL_ON_DATA_ACCESS' }
        if (-not (Test-CloudPlaceholderAttributes 0x00040000)) { throw 'Did not detect FILE_ATTRIBUTE_RECALL_ON_OPEN' }
        if (-not (Test-CloudPlaceholderAttributes 0x00001000)) { throw 'Did not detect FILE_ATTRIBUTE_OFFLINE' }
        if (Test-CloudPlaceholderAttributes 0x00000020) { throw 'False positive on normal Archive attribute' }

        $src = Join-Path $tmp 'cloud_src'
        $dst = Join-Path $tmp 'cloud_dst'
        [IO.Directory]::CreateDirectory($src) | Out-Null
        [IO.Directory]::CreateDirectory($dst) | Out-Null
        $cloudPub = Join-Path $src 'placeholder.pub'
        [IO.File]::WriteAllBytes($cloudPub, $oleHeader)
        [IO.File]::SetAttributes($cloudPub, ([IO.File]::GetAttributes($cloudPub) -bor [IO.FileAttributes]::Offline))
        try {
            $insp = Inspect-PublisherInput $cloudPub
            if ($insp.Status -ne 'cloud_placeholder') { throw "Expected cloud_placeholder, got $($insp.Status)" }
            $lo = New-FakeLibreOffice $tmp 'valid'
            & $psExe -NoProfile -ExecutionPolicy Bypass -File $cliPath -Source $src -Destination $dst -LibreOffice $lo | Out-Null
            if ($LASTEXITCODE -ne 1) { throw "Expected exit 1 on cloud placeholder, got $LASTEXITCODE" }
            $csv = Get-ChildItem -LiteralPath $dst -Filter 'PUB-Rettung-Protokoll-*.csv' | Select-Object -First 1
            $row = Import-Csv -LiteralPath $csv.FullName -Delimiter ';' | Select-Object -First 1
            if ($row.'PDF-Status' -ne 'offline/prüfen') { throw "Expected PDF-Status 'offline/prüfen', got '$($row.'PDF-Status')'" }
        } finally {
            [IO.File]::SetAttributes($cloudPub, [IO.FileAttributes]::Normal)
        }
    } finally { Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue }
}

Run-Test '5. Source/Destination overlap and file-as-destination rejection' {
    $tmp = New-TestDir
    try {
        if (-not (Get-Command Test-SafeDestinationPath -ErrorAction SilentlyContinue)) { throw 'Test-SafeDestinationPath missing' }
        $src = Join-Path $tmp 'pubs'
        [IO.Directory]::CreateDirectory($src) | Out-Null
        [IO.File]::WriteAllBytes((Join-Path $src 'item.pub'), $oleHeader)
        $lo = New-FakeLibreOffice $tmp 'valid'

        # Unter Windows PowerShell 5.1 wandelt 2>$null Stderr-Zeilen bei ErrorActionPreference='Stop'
        # in terminierende RemoteExceptions um; daher lokal 'Continue' setzen, um ExitCode 2 zu prüfen.
        $prevEap = $ErrorActionPreference
        $ErrorActionPreference = 'Continue'
        try {
            $errSame = (& $psExe -NoProfile -ExecutionPolicy Bypass -File $cliPath -Source $src -Destination $src -LibreOffice $lo 2>&1 | Out-String)
            $rcSame = $LASTEXITCODE
            $nestedDst = Join-Path $src 'gerettet'
            $errNested = (& $psExe -NoProfile -ExecutionPolicy Bypass -File $cliPath -Source $src -Destination $nestedDst -Recursive -LibreOffice $lo 2>&1 | Out-String)
            $rcNested = $LASTEXITCODE
            $fileDst = Join-Path $tmp 'already_a_file.txt'
            [IO.File]::WriteAllText($fileDst, 'not a folder')
            $errFile = (& $psExe -NoProfile -ExecutionPolicy Bypass -File $cliPath -Source $src -Destination $fileDst -LibreOffice $lo 2>&1 | Out-String)
            $rcFile = $LASTEXITCODE
        } finally {
            $ErrorActionPreference = $prevEap
        }

        if ($rcSame -ne 2) { throw "Expected exit 2 when Source == Destination, got $rcSame ($errSame)" }
        if ($rcNested -ne 2) { throw "Expected exit 2 when Destination is inside Source directory, got $rcNested ($errNested)" }
        if (Test-Path -LiteralPath $nestedDst) { throw 'Nested destination inside Source should not have been created' }
        if ($rcFile -ne 2) { throw "Expected exit 2 when Destination is an existing file, got $rcFile ($errFile)" }
    } finally { Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue }
}

Run-Test '6. Per-file batch error isolation and directory-collision guard at output path' {
    $tmp = New-TestDir
    try {
        $src = Join-Path $tmp 'in'
        $dst = Join-Path $tmp 'out'
        [IO.Directory]::CreateDirectory($src) | Out-Null
        [IO.Directory]::CreateDirectory($dst) | Out-Null
        [IO.File]::WriteAllBytes((Join-Path $src 'a_collision.pub'), $oleHeader)
        [IO.File]::WriteAllBytes((Join-Path $src 'b_ok.pub'), $oleHeader)
        $collidingDir = Join-Path $dst 'a_collision.pdf'
        [IO.Directory]::CreateDirectory($collidingDir) | Out-Null

        $lo = New-FakeLibreOffice $tmp 'valid'
        & $psExe -NoProfile -ExecutionPolicy Bypass -File $cliPath -Source $src -Destination $dst -LibreOffice $lo | Out-Null
        if ($LASTEXITCODE -ne 1) { throw "Expected exit 1 on single-file collision, got $LASTEXITCODE" }
        if (Test-Path -LiteralPath (Join-Path $collidingDir 'a_collision.pdf')) {
            throw 'PDF was silently moved inside colliding directory a_collision.pdf\'
        }
        if (-not (Test-PdfHeader (Join-Path $dst 'b_ok.pdf'))) {
            throw 'Second file b_ok.pub was not converted after error on first file'
        }
        $csv = Get-ChildItem -LiteralPath $dst -Filter 'PUB-Rettung-Protokoll-*.csv' | Select-Object -First 1
        if (-not $csv) { throw 'CSV report was not written after single-file failure' }
        $rows = @(Import-Csv -LiteralPath $csv.FullName -Delimiter ';')
        if ($rows.Count -ne 2) { throw "Expected 2 CSV rows, got $($rows.Count)" }
    } finally { Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue }
}

Run-Test '7. Wildcard brackets [2020] and German Umlaute in source and destination paths' {
    $tmp = New-TestDir
    try {
        $srcRoot = Join-Path $tmp 'Quellen [2020]'
        $srcSub = Join-Path $srcRoot 'Vereinsheft [Entwurf] äöüß'
        $dstRoot = Join-Path $tmp 'Gerettet [2026] äöüß'
        [IO.Directory]::CreateDirectory($srcSub) | Out-Null
        [IO.File]::WriteAllBytes((Join-Path $srcSub 'Ausgabe [Nr 1] äöüß.pub'), $oleHeader)
        $lo = New-FakeLibreOffice $tmp 'valid'
        & $psExe -NoProfile -ExecutionPolicy Bypass -File $cliPath -Source $srcRoot -Destination $dstRoot -Recursive -Odg -LibreOffice $lo | Out-Null
        if ($LASTEXITCODE -ne 0) { throw "Expected exit 0 for bracket/umlaut paths, got $LASTEXITCODE" }
        $expectedPdf = Join-Path (Join-Path $dstRoot 'Vereinsheft [Entwurf] äöüß') 'Ausgabe [Nr 1] äöüß.pdf'
        $expectedOdg = Join-Path (Join-Path $dstRoot 'Vereinsheft [Entwurf] äöüß') 'Ausgabe [Nr 1] äöüß.odg'
        if (-not (Test-PdfHeader $expectedPdf)) { throw "Missing or invalid PDF at bracket path: $expectedPdf" }
        if (-not (Test-OdgHeader $expectedOdg)) { throw "Missing or invalid ODG at bracket path: $expectedOdg" }
    } finally { Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue }
}

Run-Test '8. Drive-root default destination path and relative subdirectory calculation' {
    if (-not (Get-Command Get-DefaultDestinationPath -ErrorAction SilentlyContinue)) { throw 'Get-DefaultDestinationPath missing' }
    if (-not (Get-Command Get-RelativeSubdirectory -ErrorAction SilentlyContinue)) { throw 'Get-RelativeSubdirectory missing' }

    $driveDefault = Get-DefaultDestinationPath 'C:\' 'C:\Users\Public\Desktop'
    $resolved = [IO.Path]::GetFullPath($driveDefault)
    if ($resolved -ne 'C:\Users\Public\Desktop\Laufwerk-C-gerettet') {
        throw "Unexpected drive-root default destination: $resolved"
    }
    $normalDefault = Get-DefaultDestinationPath 'C:\Daten\Publisher' 'C:\Users\Public\Desktop'
    if ($normalDefault -ne 'C:\Daten\Publisher-gerettet') {
        throw "Unexpected folder default destination: $normalDefault"
    }
    if ((Get-RelativeSubdirectory 'C:\' 'C:\') -ne '') { throw 'Expected empty relative dir for C:\ at root' }
    if ((Get-RelativeSubdirectory 'C:\' 'C:\Archiv\2026') -ne 'Archiv\2026') { throw 'Unexpected relative dir from C:\' }
    if ((Get-RelativeSubdirectory 'C:/Daten/' 'C:\Daten\Hefte') -ne 'Hefte') { throw 'Unexpected relative dir with mixed slashes' }
}


Run-Test '9. Relative paths (.\ and ..\) honor PowerShell $PWD after Set-Location' {
    $tmp = New-TestDir
    $otherCwd = New-TestDir
    $origEnvCwd = [System.Environment]::CurrentDirectory
    try {
        $workSub = Join-Path $tmp 'arbeitsordner\unterordner'
        $inDir = Join-Path $workSub 'eingang [rel]'
        $toolsDir = Join-Path $tmp 'arbeitsordner\tools'
        [IO.Directory]::CreateDirectory($inDir) | Out-Null
        [IO.Directory]::CreateDirectory($toolsDir) | Out-Null
        [IO.File]::WriteAllBytes((Join-Path $inDir 'relativ.pub'), $oleHeader)
        $lo = New-FakeLibreOffice $toolsDir 'valid'
        $loName = [IO.Path]::GetFileName($lo)

        # Simuliere Divergenz zwischen [Environment]::CurrentDirectory und PowerShells $PWD:
        $wrapper = Join-Path $tmp 'run_in_pwd.ps1'
        $wrapperBody = @"
Set-StrictMode -Version Latest
`$ErrorActionPreference = 'Stop'
[System.Environment]::CurrentDirectory = '$otherCwd'
Set-Location -LiteralPath '$workSub'
& '$cliPath' -Source '.\eingang [rel]' -Destination '..\ausgang_gerettet' -LibreOffice ('..\tools\' + '$loName')
exit `$LASTEXITCODE
"@
        [IO.File]::WriteAllText($wrapper, $wrapperBody, [System.Text.UTF8Encoding]::new($true))
        & $psExe -NoProfile -ExecutionPolicy Bypass -File $wrapper | Out-Null
        if ($LASTEXITCODE -ne 0) { throw "Expected exit 0 for relative paths after Set-Location, got $LASTEXITCODE" }
        $expectedPdf = Join-Path $tmp 'arbeitsordner\ausgang_gerettet\relativ.pdf'
        if (-not (Test-PdfHeader $expectedPdf)) { throw "PDF not created at $PWD-relative destination: $expectedPdf" }
        if (Test-Path -LiteralPath (Join-Path $otherCwd 'ausgang_gerettet')) {
            throw 'Relative destination resolved against stale [Environment]::CurrentDirectory instead of $PWD'
        }
    } finally {
        [System.Environment]::CurrentDirectory = $origEnvCwd
        Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue
        Remove-Item -LiteralPath $otherCwd -Recurse -Force -ErrorAction SilentlyContinue
    }
}

Run-Test '10. Timeout enforcement and CancelRequested handling in Invoke-LocalConversion' {
    $tmp = New-TestDir
    try {
        $slowCmd = Join-Path $tmp 'slow_lo.cmd'
        [IO.File]::WriteAllText($slowCmd, "@echo off`r`nping -n 8 127.0.0.1 >nul`r`nexit /b 0`r`n", [Text.Encoding]::ASCII)
        $stage = Join-Path $tmp 'stage'
        [IO.Directory]::CreateDirectory($stage) | Out-Null

        $sw = [Diagnostics.Stopwatch]::StartNew()
        $resTimeout = Invoke-LocalConversion -OfficeExe $slowCmd -ProfileUri 'file:///C:/tmp' -InputFile 'C:\dummy\slow.pub' `
            -StageFolder $stage -Format 'pdf:draw_pdf_Export' -ExpectedFile 'slow.pdf' -TimeoutSeconds 1
        $sw.Stop()
        if ($resTimeout.Status -ne 'error' -or $resTimeout.Message -notmatch 'Zeitlimit') {
            throw "Expected timeout error, got $($resTimeout.Status): $($resTimeout.Message)"
        }
        if ($sw.Elapsed.TotalSeconds -ge 5.5) {
            throw "Timeout kill took too long ($($sw.Elapsed.TotalSeconds)s)"
        }

        $script:CancelRequested = $false
        $resCancel = Invoke-LocalConversion -OfficeExe $slowCmd -ProfileUri 'file:///C:/tmp' -InputFile 'C:\dummy\cancel.pub' `
            -StageFolder $stage -Format 'pdf:draw_pdf_Export' -ExpectedFile 'cancel.pdf' -TimeoutSeconds 15 `
            -OnTick { $script:CancelRequested = $true }
        if ($resCancel.Status -ne 'cancelled' -or $resCancel.Message -notmatch 'abgebrochen') {
            throw "Expected cancelled status, got $($resCancel.Status): $($resCancel.Message)"
        }
    } finally {
        $script:CancelRequested = $false
        Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue
    }
}

Write-Output "Ergebnis Bugsweep-Resilienztests: $passed bestanden, $failed fehlgeschlagen."
if ($failed -gt 0) { exit 1 }
exit 0
