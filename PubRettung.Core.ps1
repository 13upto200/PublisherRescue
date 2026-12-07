#requires -Version 5.1
# PUB-Rettung: lokale Stapelkonvertierung von Microsoft-Publisher-Dateien.
# Benötigt LibreOffice. Keine Verbindung zu Microsoft Publisher und kein Upload.
# Originaldateien werden weder verändert noch gelöscht.

Add-Type -AssemblyName System.IO.Compression -ErrorAction SilentlyContinue
Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction SilentlyContinue
try {
    Add-Type -AssemblyName System.Windows.Forms -ErrorAction Stop
    Add-Type -AssemblyName System.Drawing -ErrorAction Stop
} catch {
    # Im reinen Headless-/CLI-Betrieb (z. B. PowerShell 7 ohne Desktop-Pack) optional.
}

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
        if ($candidate -and [System.IO.File]::Exists($candidate)) { return $candidate }
    }
    return ''
}

function Append-Status {
    param([string] $Message)
    if ($null -eq $script:LogBox) { return }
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
            if ([System.IO.File]::Exists($taskkill)) {
                & $taskkill /PID $pidToStop /T /F *> $null
            } else {
                $Process.Kill()
            }
        }
    } catch { }
}

function Resolve-NormalizedPath {
    param([Parameter(Mandatory = $true)][string] $Path)
    $trimmed = $Path.Trim()
    if ([string]::IsNullOrWhiteSpace($trimmed)) {
        throw 'Pfad darf nicht leer sein.'
    }
    if ([System.IO.Path]::IsPathRooted($trimmed)) {
        if ($trimmed.StartsWith('\\') -or $trimmed.StartsWith('//') -or ($trimmed.Length -ge 3 -and $trimmed[1] -eq ':' -and ($trimmed[2] -eq '\' -or $trimmed[2] -eq '/'))) {
            return [System.IO.Path]::GetFullPath($trimmed)
        }
        if ($trimmed.Length -eq 2 -and $trimmed[1] -eq ':') {
            return [System.IO.Path]::GetFullPath($trimmed + '\')
        }
    }
    $pwdVar = Get-Variable -Name PWD -ErrorAction SilentlyContinue
    $baseDir = if ($null -ne $pwdVar -and $null -ne $pwdVar.Value -and $pwdVar.Value.Provider -and $pwdVar.Value.Provider.Name -eq 'FileSystem' -and $pwdVar.Value.ProviderPath) {
        $pwdVar.Value.ProviderPath
    } else {
        [System.Environment]::CurrentDirectory
    }
    return [System.IO.Path]::GetFullPath([System.IO.Path]::Combine($baseDir, $trimmed))
}

function Test-CloudPlaceholderAttributes {
    param([int] $Attributes)
    # FILE_ATTRIBUTE_OFFLINE (0x1000), FILE_ATTRIBUTE_RECALL_ON_OPEN (0x40000),
    # FILE_ATTRIBUTE_RECALL_ON_DATA_ACCESS (0x400000): nicht lokal geladene Cloud-Platzhalter.
    $mask = 0x00001000 -bor 0x00040000 -bor 0x00400000
    return (($Attributes -band $mask) -ne 0)
}

function Test-PdfHeader {
    param([string] $Path)
    if ([string]::IsNullOrWhiteSpace($Path)) { return $false }
    $stream = $null
    try {
        $Path = Resolve-NormalizedPath -Path $Path
        if (-not [System.IO.File]::Exists($Path)) { return $false }
        $attrs = [int][System.IO.File]::GetAttributes($Path)
        if (Test-CloudPlaceholderAttributes $attrs) { return $false }
        $share = [System.IO.FileShare]::ReadWrite -bor [System.IO.FileShare]::Delete
        $stream = [System.IO.File]::Open($Path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, $share)
        if ($stream.Length -lt 8) { return $false }
        $header = New-Object byte[] 5
        $offset = 0
        while ($offset -lt 5) {
            $n = $stream.Read($header, $offset, 5 - $offset)
            if ($n -le 0) { break }
            $offset += $n
        }
        return ($offset -eq 5 -and [System.Text.Encoding]::ASCII.GetString($header) -eq '%PDF-')
    } catch { return $false }
    finally { if ($null -ne $stream) { $stream.Dispose() } }
}

function Test-OdgHeader {
    param([string] $Path)
    # OpenDocument Drawing (.odg) ist ein ZIP-Container (PK\x03\x04 + gültiges Central Directory).
    if ([string]::IsNullOrWhiteSpace($Path)) { return $false }
    $stream = $null
    try {
        $Path = Resolve-NormalizedPath -Path $Path
        if (-not [System.IO.File]::Exists($Path)) { return $false }
        $attrs = [int][System.IO.File]::GetAttributes($Path)
        if (Test-CloudPlaceholderAttributes $attrs) { return $false }
        $share = [System.IO.FileShare]::ReadWrite -bor [System.IO.FileShare]::Delete
        $stream = [System.IO.File]::Open($Path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, $share)
        if ($stream.Length -lt 22) { return $false }
        $sig = New-Object byte[] 4
        $offset = 0
        while ($offset -lt 4) {
            $n = $stream.Read($sig, $offset, 4 - $offset)
            if ($n -le 0) { break }
            $offset += $n
        }
        if ($offset -lt 4 -or $sig[0] -ne 0x50 -or $sig[1] -ne 0x4B -or $sig[2] -ne 0x03 -or $sig[3] -ne 0x04) {
            return $false
        }
        $stream.Position = 0
        $zip = New-Object System.IO.Compression.ZipArchive($stream, [System.IO.Compression.ZipArchiveMode]::Read, $true)
        try {
            return ($zip.Entries.Count -ge 1)
        } finally {
            $zip.Dispose()
        }
    } catch { return $false }
    finally { if ($null -ne $stream) { $stream.Dispose() } }
}

function Inspect-PublisherInput {
    param([string] $Path)
    # Unterscheidet fehlende Dateien, Cloud-Platzhalter, Dateisperren/I/O-Fehler und ungültige Signaturen,
    # ohne OneDrive-Platzhalter ungewollt zu hydratisieren oder Dateisperren als Formatfehler zu melden.
    if ([string]::IsNullOrWhiteSpace($Path)) {
        return @{ Status = 'missing'; Message = 'Dateipfad ist leer.' }
    }
    try {
        $Path = Resolve-NormalizedPath -Path $Path
    } catch {
        return @{ Status = 'missing'; Message = ('Ungültiger Dateipfad: ' + $_.Exception.Message) }
    }
    if ([System.IO.Directory]::Exists($Path)) {
        return @{ Status = 'missing'; Message = 'Pfad verweist auf einen Ordner statt auf eine Datei.' }
    }
    if (-not [System.IO.File]::Exists($Path)) {
        return @{ Status = 'missing'; Message = 'Quelldatei wurde nicht gefunden.' }
    }
    try {
        $attrs = [int][System.IO.File]::GetAttributes($Path)
        if (Test-CloudPlaceholderAttributes $attrs) {
            return @{
                Status  = 'cloud_placeholder'
                Message = 'Datei ist ein nicht lokal geladener Cloud-Platzhalter (z. B. OneDrive). Bitte zuerst lokal verfügbar machen.'
            }
        }
    } catch {
        return @{ Status = 'io_error'; Message = ('Dateiattribute konnten nicht gelesen werden: ' + $_.Exception.Message) }
    }
    $stream = $null
    try {
        $share = [System.IO.FileShare]::ReadWrite -bor [System.IO.FileShare]::Delete
        $stream = [System.IO.File]::Open($Path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, $share)
        if ($stream.Length -lt 8) {
            return @{
                Status  = 'invalid_signature'
                Message = 'Keine typische Publisher-/OLE2-Dateisignatur; keine Konvertierung versucht.'
            }
        }
        $actual = New-Object byte[] 8
        $offset = 0
        while ($offset -lt 8) {
            $n = $stream.Read($actual, $offset, 8 - $offset)
            if ($n -le 0) { break }
            $offset += $n
        }
        if ($offset -lt 8) {
            return @{
                Status  = 'invalid_signature'
                Message = 'Keine typische Publisher-/OLE2-Dateisignatur; keine Konvertierung versucht.'
            }
        }
        $expected = [byte[]](0xD0,0xCF,0x11,0xE0,0xA1,0xB1,0x1A,0xE1)
        for ($i = 0; $i -lt 8; $i++) {
            if ($actual[$i] -ne $expected[$i]) {
                return @{
                    Status  = 'invalid_signature'
                    Message = 'Keine typische Publisher-/OLE2-Dateisignatur; keine Konvertierung versucht.'
                }
            }
        }
        return @{ Status = 'ok'; Message = '' }
    } catch {
        return @{
            Status  = 'io_error'
            Message = ('Quelldatei konnte nicht gelesen werden (gesperrt oder kein Zugriff): ' + $_.Exception.Message)
        }
    } finally {
        if ($null -ne $stream) { $stream.Dispose() }
    }
}

function Test-PublisherSignature {
    param([string] $Path)
    # CFB/OLE2-Header: für Publisher 2.0 und später notwendige, aber nicht hinreichende Bedingung.
    # Publisher 1.0 hat ein anderes Format und wird vom hier benutzten LO-Filter nicht unterstützt.
    $check = Inspect-PublisherInput -Path $Path
    return ($check.Status -eq 'ok')
}

function Get-DefaultDestinationPath {
    param(
        [Parameter(Mandatory = $true)][string] $SourceFolder,
        [string] $FallbackParent = ''
    )
    $full = Resolve-NormalizedPath -Path $SourceFolder
    $root = [System.IO.Path]::GetPathRoot($full)
    if ($root -and [string]::Equals($full.TrimEnd('\', '/'), $root.TrimEnd('\', '/'), [System.StringComparison]::OrdinalIgnoreCase)) {
        if (-not $FallbackParent) { $FallbackParent = [Environment]::GetFolderPath('Desktop') }
        if (-not $FallbackParent) { $FallbackParent = [System.IO.Path]::GetTempPath() }
        $driveToken = ($root -replace '[^A-Za-z0-9]+', '').Trim()
        if (-not $driveToken) { $driveToken = 'Quelle' }
        return (Join-Path $FallbackParent ("Laufwerk-$driveToken-gerettet"))
    }
    $trimmed = $full.TrimEnd('\', '/')
    $parent = Split-Path -Path $trimmed -Parent
    $leaf = Split-Path -Path $trimmed -Leaf
    if (-not $parent) {
        if (-not $FallbackParent) { $FallbackParent = [Environment]::GetFolderPath('Desktop') }
        $parent = $FallbackParent
    }
    return (Join-Path $parent ($leaf + '-gerettet'))
}

function Get-RelativeSubdirectory {
    param(
        [Parameter(Mandatory = $true)][string] $RootFolder,
        [Parameter(Mandatory = $true)][string] $FileDirectory
    )
    $rootFull = (Resolve-NormalizedPath -Path $RootFolder).TrimEnd('\', '/')
    $dirFull = (Resolve-NormalizedPath -Path $FileDirectory).TrimEnd('\', '/')
    if ([string]::Equals($rootFull, $dirFull, [System.StringComparison]::OrdinalIgnoreCase)) {
        return ''
    }
    $prefix = $rootFull + '\'
    if ($dirFull.StartsWith($prefix, [System.StringComparison]::OrdinalIgnoreCase)) {
        return $dirFull.Substring($prefix.Length).TrimStart('\', '/')
    }
    return ''
}

function Test-SafeDestinationPath {
    param(
        [Parameter(Mandatory = $true)][string] $SourcePath,
        [Parameter(Mandatory = $true)][string] $DestinationPath,
        [bool] $SourceIsFile = $false,
        [bool] $Recursive = $true
    )
    if ([string]::IsNullOrWhiteSpace($DestinationPath)) {
        return @{ Ok = $false; Message = 'Zielordner darf nicht leer sein.' }
    }
    try {
        $srcFull = Resolve-NormalizedPath -Path $SourcePath
        $dstFull = Resolve-NormalizedPath -Path $DestinationPath
    } catch {
        return @{ Ok = $false; Message = ('Ungültiges Pfadformat: ' + $_.Exception.Message) }
    }
    if ([System.IO.File]::Exists($dstFull)) {
        return @{ Ok = $false; Message = "Der Zielpfad verweist auf eine bestehende Datei statt auf einen Ordner: $dstFull" }
    }
    if (-not $SourceIsFile) {
        $srcNorm = $srcFull.TrimEnd('\', '/')
        $dstNorm = $dstFull.TrimEnd('\', '/')
        if ([string]::Equals($srcNorm, $dstNorm, [System.StringComparison]::OrdinalIgnoreCase)) {
            return @{ Ok = $false; Message = 'Quellordner und Zielordner dürfen nicht identisch sein. Bitte einen separaten Zielordner wählen.' }
        }
        $srcRoot = [System.IO.Path]::GetPathRoot($srcFull)
        $isDriveRoot = ($srcRoot -and [string]::Equals($srcNorm, $srcRoot.TrimEnd('\', '/'), [System.StringComparison]::OrdinalIgnoreCase))
        if ((-not $isDriveRoot) -or $Recursive) {
            $srcPrefix = $srcNorm + '\'
            if (($dstNorm + '\').StartsWith($srcPrefix, [System.StringComparison]::OrdinalIgnoreCase)) {
                return @{ Ok = $false; Message = 'Der Zielordner darf nicht innerhalb des Quellordners liegen. Bitte einen separaten Zielordner außerhalb der Quelle wählen.' }
            }
        }
    }
    return @{ Ok = $true; Message = '' }
}

function Invoke-LocalConversion {
    param(
        [string] $OfficeExe,
        [string] $ProfileUri,
        [string] $InputFile,
        [string] $StageFolder,
        [string] $Format,
        [string] $ExpectedFile,
        [int] $TimeoutSeconds = 240,
        [scriptblock] $OnTick = $null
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
        # Beide Pipe-Puffer sofort asynchron entleeren, damit soffice bei >4 KB Konsolenausgabe nicht blockiert.
        $stdoutTask = $process.StandardOutput.ReadToEndAsync()
        $stderrTask = $process.StandardError.ReadToEndAsync()
        $clock = [System.Diagnostics.Stopwatch]::StartNew()
        while (-not $process.HasExited) {
            if ($null -ne $OnTick) { & $OnTick }
            $cancelVar = Get-Variable -Name CancelRequested -Scope Script -ErrorAction SilentlyContinue
            if ($null -ne $cancelVar -and [bool]$cancelVar.Value) {
                Stop-OurProcess $process
                try { [void]$stdoutTask.Wait(500) } catch { }
                try { [void]$stderrTask.Wait(500) } catch { }
                return @{ Status='cancelled'; Message='Durch Benutzer abgebrochen.' }
            }
            if ($clock.Elapsed.TotalSeconds -gt $TimeoutSeconds) {
                Stop-OurProcess $process
                try { [void]$stdoutTask.Wait(500) } catch { }
                try { [void]$stderrTask.Wait(500) } catch { }
                return @{ Status='error'; Message="Zeitlimit ($TimeoutSeconds Sekunden) überschritten." }
            }
            Start-Sleep -Milliseconds 80
        }
        $process.WaitForExit()
        try { [void]$stdoutTask.Wait(5000) } catch { }
        try { [void]$stderrTask.Wait(5000) } catch { }
        $stdout = if ($stdoutTask.Status -eq [System.Threading.Tasks.TaskStatus]::RanToCompletion -and $null -ne $stdoutTask.Result) { $stdoutTask.Result.Trim() } else { '' }
        $stderr = if ($stderrTask.Status -eq [System.Threading.Tasks.TaskStatus]::RanToCompletion -and $null -ne $stderrTask.Result) { $stderrTask.Result.Trim() } else { '' }
        $exitCode = $process.ExitCode
        $details = ($stderr + ' ' + $stdout).Trim()
        if ($details.Length -gt 400) { $details = $details.Substring(0, 400) }
        if ($exitCode -ne 0) {
            return @{ Status='error'; Message="LibreOffice-Exitcode $exitCode. $details" }
        }
        $expectedPath = Join-Path $StageFolder $ExpectedFile
        if (-not [System.IO.File]::Exists($expectedPath)) {
            return @{ Status='error'; Message="Keine Ausgabedatei erzeugt. $details" }
        }
        if (([System.IO.FileInfo]::new($expectedPath)).Length -lt 8) {
            return @{ Status='error'; Message='Die erzeugte Datei ist leer oder zu klein.' }
        }
        if ($Format.StartsWith('pdf', [System.StringComparison]::OrdinalIgnoreCase) -and -not (Test-PdfHeader $expectedPath)) {
            return @{ Status='error'; Message='Die erzeugte Datei hat keinen gültigen PDF-Dateikopf.' }
        }
        if ($Format.StartsWith('odg', [System.StringComparison]::OrdinalIgnoreCase) -and -not (Test-OdgHeader $expectedPath)) {
            return @{ Status='error'; Message='Die erzeugte Datei hat keinen gültigen ODG-/ZIP-Dateikopf.' }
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
    try {
        $dialog.Description = $Prompt
        $dialog.ShowNewFolderButton = $true
        if ($InitialPath) {
            try {
                $normInit = Resolve-NormalizedPath -Path $InitialPath
                if ([System.IO.Directory]::Exists($normInit)) { $dialog.SelectedPath = $normInit }
            } catch { }
        }
        if ($dialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
            return $dialog.SelectedPath
        }
        return ''
    } finally {
        $dialog.Dispose()
    }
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
