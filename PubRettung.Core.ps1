#requires -Version 5.1
# PUB-Rettung: lokale Stapelkonvertierung von Microsoft-Publisher-Dateien.
# Benötigt LibreOffice. Keine Verbindung zu Microsoft Publisher und kein Upload.
# Originaldateien werden weder verändert noch gelöscht.

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

$script:CancelRequested = $false
$script:IsBusy = $false
$script:LogBox = $null

function Find-LibreOffice {
    $candidates = New-Object 'System.Collections.Generic.List[string]'
    if ($env:ProgramFiles) {
        $candidates.Add((Join-Path $env:ProgramFiles 'LibreOffice\program\soffice.com'))
        $candidates.Add((Join-Path $env:ProgramFiles 'LibreOffice\program\soffice.exe'))
    }
    if (${env:ProgramFiles(x86)}) {
        $candidates.Add((Join-Path ${env:ProgramFiles(x86)} 'LibreOffice\program\soffice.com'))
        $candidates.Add((Join-Path ${env:ProgramFiles(x86)} 'LibreOffice\program\soffice.exe'))
    }
    foreach ($name in @('soffice.com', 'soffice.exe', 'libreoffice.exe')) {
        $cmd = Get-Command $name -ErrorAction SilentlyContinue | Select-Object -First 1
        if ($cmd -and $cmd.Source) { $candidates.Add([string]$cmd.Source) }
    }
    foreach ($candidate in $candidates) {
        if (Test-Path -LiteralPath $candidate -PathType Leaf) { return $candidate }
    }
    return ''
}

function Append-Status {
    param([string] $Message)
    $time = (Get-Date).ToString('HH:mm:ss')
    $script:LogBox.AppendText("[$time] $Message`r`n")
    $script:LogBox.SelectionStart = $script:LogBox.TextLength
    $script:LogBox.ScrollToCaret()
}

function Quote-WindowsArg {
    param([AllowEmptyString()][string] $Value)
    # Windows CreateProcess / CommandLineToArgvW kompatibel: auch Pfade mit Leerzeichen.
    if ($Value.Length -eq 0) { return '""' }
    if ($Value -notmatch '[\s"]') { return $Value }
    $result = '"'
    $slashes = 0
    foreach ($ch in $Value.ToCharArray()) {
        if ($ch -eq '\') {
            $slashes++
        } elseif ($ch -eq '"') {
            $result += ('\' * (2 * $slashes + 1)) + '"'
            $slashes = 0
        } else {
            $result += ('\' * $slashes) + [string] $ch
            $slashes = 0
        }
    }
    $result += ('\' * (2 * $slashes)) + '"'
    return $result
}

function Stop-OurProcess {
    param([System.Diagnostics.Process] $Process)
    try {
        if (-not $Process.HasExited) {
            # Bei soffice.com unter Windows ggf. den Kindprozess ebenfalls beenden.
            $pidToStop = $Process.Id
            $taskkill = Join-Path $env:WINDIR 'System32\taskkill.exe'
            if (Test-Path -LiteralPath $taskkill) {
                & $taskkill /PID $pidToStop /T /F *> $null
            } else {
                $Process.Kill()
            }
        }
    } catch { }
}

function Test-PdfHeader {
    param([string] $Path)
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { return $false }
    $stream = $null
    try {
        $stream = [System.IO.File]::OpenRead($Path)
        if ($stream.Length -lt 8) { return $false }
        $header = New-Object byte[] 5
        $n = $stream.Read($header, 0, 5)
        return ($n -eq 5 -and [System.Text.Encoding]::ASCII.GetString($header) -eq '%PDF-')
    } catch { return $false }
    finally { if ($null -ne $stream) { $stream.Dispose() } }
}

function Test-PublisherSignature {
    param([string] $Path)
    # CFB/OLE2-Header: fuer Publisher 2.0 und spaeter notwendige, aber nicht hinreichende Bedingung.
    # Publisher 1.0 hat ein anderes Format und wird vom hier benutzten LO-Filter nicht unterstuetzt.
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { return $false }
    $stream = $null
    try {
        $stream = [System.IO.File]::OpenRead($Path)
        if ($stream.Length -lt 8) { return $false }
        $actual = New-Object byte[] 8
        [void]$stream.Read($actual, 0, 8)
        $expected = [byte[]](0xD0,0xCF,0x11,0xE0,0xA1,0xB1,0x1A,0xE1)
        for ($i=0; $i -lt 8; $i++) { if ($actual[$i] -ne $expected[$i]) { return $false } }
        return $true
    } catch { return $false }
    finally { if ($null -ne $stream) { $stream.Dispose() } }
}

function Invoke-LocalConversion {
    param(
        [string] $OfficeExe,
        [string] $ProfileUri,
        [string] $InputFile,
        [string] $StageFolder,
        [string] $Format,
        [string] $ExpectedFile,
        [int] $TimeoutSeconds = 240
    )
    $argsList = @(
        "-env:UserInstallation=$ProfileUri",
        '--headless', '--nologo', '--nodefault', '--nofirststartwizard',
        '--convert-to', $Format,
        '--outdir', $StageFolder,
        $InputFile
    )
    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = $OfficeExe
    $psi.Arguments = (($argsList | ForEach-Object { Quote-WindowsArg $_ }) -join ' ')
    $psi.UseShellExecute = $false
    $psi.CreateNoWindow = $true
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError = $true

    $process = New-Object System.Diagnostics.Process
    $process.StartInfo = $psi
    try {
        if (-not $process.Start()) { return @{ Status='error'; Message='LibreOffice konnte nicht gestartet werden.' } }
        $clock = [System.Diagnostics.Stopwatch]::StartNew()
        while (-not $process.HasExited) {
            # Die Oberfläche bleibt bedienbar, auch wenn ein Dokument länger braucht.
            [System.Windows.Forms.Application]::DoEvents()
            if ($script:CancelRequested) {
                Stop-OurProcess $process
                return @{ Status='cancelled'; Message='Durch Benutzer abgebrochen.' }
            }
            if ($clock.Elapsed.TotalSeconds -gt $TimeoutSeconds) {
                Stop-OurProcess $process
                return @{ Status='error'; Message="Zeitlimit ($TimeoutSeconds Sekunden) überschritten." }
            }
            Start-Sleep -Milliseconds 130
        }
        $stdout = $process.StandardOutput.ReadToEnd().Trim()
        $stderr = $process.StandardError.ReadToEnd().Trim()
        $exitCode = $process.ExitCode
        $details = ($stderr + ' ' + $stdout).Trim()
        if ($details.Length -gt 400) { $details = $details.Substring(0, 400) }
        if ($exitCode -ne 0) {
            return @{ Status='error'; Message="LibreOffice-Exitcode $exitCode. $details" }
        }
        $expectedPath = Join-Path $StageFolder $ExpectedFile
        if (-not (Test-Path -LiteralPath $expectedPath -PathType Leaf)) {
            return @{ Status='error'; Message="Keine Ausgabedatei erzeugt. $details" }
        }
        if ((Get-Item -LiteralPath $expectedPath).Length -lt 8) {
            return @{ Status='error'; Message='Die erzeugte Datei ist leer oder zu klein.' }
        }
        if ($Format.StartsWith('pdf') -and -not (Test-PdfHeader $expectedPath)) {
            return @{ Status='error'; Message='Die erzeugte Datei hat keinen gültigen PDF-Dateikopf.' }
        }
        return @{ Status='ok'; Message='Export erfolgreich.'; File=$expectedPath }
    } catch {
        return @{ Status='error'; Message=$_.Exception.Message }
    } finally {
        $process.Dispose()
    }
}

function Select-Folder {
    param([string] $Prompt, [string] $InitialPath)
    $dialog = New-Object System.Windows.Forms.FolderBrowserDialog
    $dialog.Description = $Prompt
    $dialog.ShowNewFolderButton = $true
    if ($InitialPath -and (Test-Path -LiteralPath $InitialPath -PathType Container)) {
        $dialog.SelectedPath = $InitialPath
    }
    if ($dialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        $ret = $dialog.SelectedPath
    } else {
        $ret = ''
    }
    $dialog.Dispose()
    return $ret
}

function Add-Row {
    param($Rows, [string] $InputFile, [string] $Pdf, [string] $PdfStatus,
          [string] $Odg, [string] $OdgStatus, [string] $Message)
    $Rows.Add([pscustomobject]@{
        'Publisher-Datei' = $InputFile
        'PDF-Datei'       = $Pdf
        'PDF-Status'      = $PdfStatus
        'ODG-Datei'       = $Odg
        'ODG-Status'      = $OdgStatus
        'Hinweis'         = $Message
    })
}

