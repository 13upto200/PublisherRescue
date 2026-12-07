#requires -Version 5.1
# Dieses GUI verwendet die gemeinsame Konvertierungslogik von PubRettung.Core.ps1.
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()
. (Join-Path $PSScriptRoot "PubRettung.Core.ps1")

# ------------------------- Benutzeroberfläche -------------------------
$form = New-Object System.Windows.Forms.Form
$form.Text = 'PUB-Rettung 1.0 - Microsoft Publisher nach PDF'
$form.StartPosition = 'CenterScreen'
$form.Size = New-Object System.Drawing.Size(890, 670)
$form.MinimumSize = New-Object System.Drawing.Size(790, 600)
$form.Font = New-Object System.Drawing.Font('Segoe UI', 9)

$headline = New-Object System.Windows.Forms.Label
$headline.Text = 'Publisher-Dateien retten: .pub  ->  .pdf (und optional .odg)'
$headline.Font = New-Object System.Drawing.Font('Segoe UI Semibold', 13)
$headline.AutoSize = $true
$headline.Location = New-Object System.Drawing.Point(20, 18)
$form.Controls.Add($headline)

$intro = New-Object System.Windows.Forms.Label
$intro.Text = 'Konvertiert lokal mit LibreOffice, ohne Publisher. Originale bleiben unverändert. Prüfe komplexe PDFs nachher visuell.'
$intro.AutoSize = $true
$intro.Location = New-Object System.Drawing.Point(22, 53)
$form.Controls.Add($intro)

function New-FieldLabel([string]$Text, [int]$Y) {
    $label = New-Object System.Windows.Forms.Label
    $label.Text = $Text
    $label.Location = New-Object System.Drawing.Point(22, $Y)
    $label.Size = New-Object System.Drawing.Size(820, 21)
    $form.Controls.Add($label)
}
function New-FieldBox([int]$Y) {
    $tb = New-Object System.Windows.Forms.TextBox
    $tb.Location = New-Object System.Drawing.Point(22, $Y)
    $tb.Size = New-Object System.Drawing.Size(716, 26)
    $tb.Anchor = 'Top,Left,Right'
    $form.Controls.Add($tb)
    return $tb
}
function New-BrowseButton([int]$Y) {
    $btn = New-Object System.Windows.Forms.Button
    $btn.Text = 'Wählen ...'
    $btn.Location = New-Object System.Drawing.Point(747, $Y - 1)
    $btn.Size = New-Object System.Drawing.Size(104, 30)
    $btn.Anchor = 'Top,Right'
    $form.Controls.Add($btn)
    return $btn
}

New-FieldLabel '1. Ordner mit Publisher-Dateien (.pub)' 82
$srcBox = New-FieldBox 105
$browseSrc = New-BrowseButton 105

New-FieldLabel '2. Zielordner für die geretteten Dateien' 146
$dstBox = New-FieldBox 169
$browseDst = New-BrowseButton 169

New-FieldLabel '3. LibreOffice-Programm (soffice.com oder soffice.exe)' 210
$loBox = New-FieldBox 233
$loBox.Text = Find-LibreOffice
$browseLo = New-BrowseButton 233

$subfoldersCheck = New-Object System.Windows.Forms.CheckBox
$subfoldersCheck.Text = 'Unterordner durchsuchen; Ordnerstruktur erhalten'
$subfoldersCheck.Checked = $true
$subfoldersCheck.Location = New-Object System.Drawing.Point(24, 280)
$subfoldersCheck.AutoSize = $true
$form.Controls.Add($subfoldersCheck)

$odgCheck = New-Object System.Windows.Forms.CheckBox
$odgCheck.Text = 'Zusätzlich bearbeitbare .odg-Dateien archivieren'
$odgCheck.Checked = $true
$odgCheck.Location = New-Object System.Drawing.Point(24, 305)
$odgCheck.AutoSize = $true
$form.Controls.Add($odgCheck)

$hint = New-Object System.Windows.Forms.Label
$hint.Text = 'Bereits vorhandene PDF/ODG-Dateien werden niemals überschrieben. Protokoll als CSV im Zielordner.'
$hint.Location = New-Object System.Drawing.Point(24, 335)
$hint.Size = New-Object System.Drawing.Size(820, 25)
$form.Controls.Add($hint)

$goBtn = New-Object System.Windows.Forms.Button
$goBtn.Text = 'Konvertierung starten'
$goBtn.Location = New-Object System.Drawing.Point(22, 370)
$goBtn.Size = New-Object System.Drawing.Size(218, 37)
$goBtn.BackColor = [System.Drawing.Color]::FromArgb(218, 232, 244)
$form.Controls.Add($goBtn)

$cancelBtn = New-Object System.Windows.Forms.Button
$cancelBtn.Text = 'Abbrechen'
$cancelBtn.Enabled = $false
$cancelBtn.Location = New-Object System.Drawing.Point(250, 370)
$cancelBtn.Size = New-Object System.Drawing.Size(125, 37)
$form.Controls.Add($cancelBtn)

$progress = New-Object System.Windows.Forms.ProgressBar
$progress.Location = New-Object System.Drawing.Point(22, 423)
$progress.Size = New-Object System.Drawing.Size(829, 18)
$progress.Anchor = 'Top,Left,Right'
$form.Controls.Add($progress)

$stat = New-Object System.Windows.Forms.Label
$stat.Text = 'Bereit.'
$stat.Location = New-Object System.Drawing.Point(22, 448)
$stat.Size = New-Object System.Drawing.Size(830, 22)
$stat.Anchor = 'Top,Left,Right'
$form.Controls.Add($stat)

$script:LogBox = New-Object System.Windows.Forms.TextBox
$script:LogBox.Multiline = $true
$script:LogBox.ReadOnly = $true
$script:LogBox.ScrollBars = 'Vertical'
$script:LogBox.Location = New-Object System.Drawing.Point(22, 475)
$script:LogBox.Size = New-Object System.Drawing.Size(829, 136)
$script:LogBox.Anchor = 'Top,Bottom,Left,Right'
$script:LogBox.Font = New-Object System.Drawing.Font('Consolas', 8.5)
$form.Controls.Add($script:LogBox)

$script:DestinationManuallyChosen = $false
$browseSrc.Add_Click({
    $selection = Select-Folder 'Ordner mit .pub-Dateien wählen' $srcBox.Text
    if ($selection) {
        $srcBox.Text = $selection
        if (-not $script:DestinationManuallyChosen) {
            $dstBox.Text = Get-DefaultDestinationPath -SourceFolder $selection
        }
    }
})
$browseDst.Add_Click({
    $selection = Select-Folder 'Zielordner für PDF und ODG wählen' $dstBox.Text
    if ($selection) {
        $dstBox.Text = $selection
        $script:DestinationManuallyChosen = $true
    }
})
$browseLo.Add_Click({
    $dialog = New-Object System.Windows.Forms.OpenFileDialog
    try {
        $dialog.Title = 'LibreOffice soffice.com oder soffice.exe auswählen'
        $dialog.Filter = 'LibreOffice (soffice.com / soffice.exe)|soffice.com;soffice.exe|Alle Dateien|*.*'
        if ($loBox.Text) {
            try {
                $normLo = Resolve-NormalizedPath -Path $loBox.Text
                if ([System.IO.File]::Exists($normLo)) { $dialog.InitialDirectory = Split-Path -Path $normLo -Parent }
            } catch { }
        }
        if ($dialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { $loBox.Text = $dialog.FileName }
    } finally {
        $dialog.Dispose()
    }
})
$cancelBtn.Add_Click({
    $script:CancelRequested = $true
    $cancelBtn.Enabled = $false
    Append-Status 'Abbruch angefordert. Das laufende Dokument wird gestoppt.'
})
$form.Add_FormClosing({
    if ($script:IsBusy) {
        $_.Cancel = $true
        $script:CancelRequested = $true
        Append-Status 'Zum Schließen wird die laufende Konvertierung zuerst beendet.'
    }
})

$goBtn.Add_Click({
    if ($script:IsBusy) { return }
    $src = $srcBox.Text.Trim().Trim('"')
    $dst = $dstBox.Text.Trim().Trim('"')
    $office = $loBox.Text.Trim().Trim('"')
    if ($src) { try { $src = Resolve-NormalizedPath -Path $src } catch { $src = '' } }
    if (-not $src -or -not [System.IO.Directory]::Exists($src)) {
        [System.Windows.Forms.MessageBox]::Show('Bitte einen existierenden Quellordner wählen.', 'Quellordner fehlt') | Out-Null
        return
    }
    if (-not $dst) {
        [System.Windows.Forms.MessageBox]::Show('Bitte einen Zielordner eingeben oder wählen.', 'Zielordner fehlt') | Out-Null
        return
    }
    $dstValidation = Test-SafeDestinationPath -SourcePath $src -DestinationPath $dst -SourceIsFile $false -Recursive ([bool]$subfoldersCheck.Checked)
    if (-not $dstValidation.Ok) {
        [System.Windows.Forms.MessageBox]::Show($dstValidation.Message, 'Ungültiger Zielordner') | Out-Null
        return
    }
    $dst = Resolve-NormalizedPath -Path $dst
    if ($office) { try { $office = Resolve-NormalizedPath -Path $office } catch { $office = '' } }
    if (-not $office -or -not [System.IO.File]::Exists($office)) {
        [System.Windows.Forms.MessageBox]::Show('LibreOffice wurde nicht gefunden. Bitte von www.libreoffice.org installieren und danach soffice.com auswählen.', 'LibreOffice fehlt') | Out-Null
        return
    }
    $script:IsBusy = $true
    $script:CancelRequested = $false
    $goBtn.Enabled = $false
    $cancelBtn.Enabled = $true
    $browseSrc.Enabled = $false
    $browseDst.Enabled = $false
    $browseLo.Enabled = $false
    $subfoldersCheck.Enabled = $false
    $odgCheck.Enabled = $false
    $srcBox.Enabled = $false
    $dstBox.Enabled = $false
    $loBox.Enabled = $false
    $tempRoot = ''
    $uiPump = { [System.Windows.Forms.Application]::DoEvents() }

    try {
        $src = Resolve-NormalizedPath -Path $src
        $dst = Resolve-NormalizedPath -Path $dst
        [System.IO.Directory]::CreateDirectory($dst) | Out-Null

        $script:LogBox.Clear()
        Append-Status "Quelle: $src"
        Append-Status "Ziel: $dst"
        Append-Status 'Suche Publisher-Dateien ...'
        $scanErrors = @()
        if ($subfoldersCheck.Checked) {
            $files = @(Get-ChildItem -LiteralPath $src -Filter '*.pub' -File -Recurse -ErrorAction SilentlyContinue -ErrorVariable +scanErrors |
                Where-Object { $_.Extension -ieq '.pub' -and -not $_.Name.StartsWith('~$') } | Sort-Object FullName)
        } else {
            $files = @(Get-ChildItem -LiteralPath $src -Filter '*.pub' -File -ErrorAction SilentlyContinue -ErrorVariable +scanErrors |
                Where-Object { $_.Extension -ieq '.pub' -and -not $_.Name.StartsWith('~$') } | Sort-Object FullName)
        }
        $total = $files.Count
        $progress.Minimum = 0
        $progress.Maximum = [Math]::Max(1, $total)
        $progress.Value = 0
        Append-Status "$total Publisher-Dateien gefunden."
        foreach ($scanError in $scanErrors) { Append-Status ('WARNUNG Dateisuche: ' + $scanError.Exception.Message) }
        if ($total -eq 0) {
            $stat.Text = 'Keine .pub-Dateien gefunden.'
            return
        }

        $rows = New-Object 'System.Collections.Generic.List[object]'
        $ok = 0
        $fail = 0
        $skipped = 0
        $invalidExisting = 0
        $odgOk = 0
        $odgFail = 0
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ('PUB-Rettung-' + [guid]::NewGuid().ToString('N'))
        [System.IO.Directory]::CreateDirectory($tempRoot) | Out-Null
        $loProfile = Join-Path $tempRoot 'office-profile'
        [System.IO.Directory]::CreateDirectory($loProfile) | Out-Null
        $profileUri = ([System.Uri]::new($loProfile)).AbsoluteUri

        for ($i = 0; $i -lt $total; $i++) {
            [System.Windows.Forms.Application]::DoEvents()
            if ($script:CancelRequested) { break }
            $file = $files[$i]
            $relativeDir = Get-RelativeSubdirectory -RootFolder $src -FileDirectory $file.DirectoryName
            $outSubdir = if ($relativeDir) { Join-Path $dst $relativeDir } else { $dst }
            $baseName = [System.IO.Path]::GetFileNameWithoutExtension($file.Name)
            $pdfDest = Join-Path $outSubdir ($baseName + '.pdf')
            $odgDest = Join-Path $outSubdir ($baseName + '.odg')
            $odgStatus = 'nicht gewählt'
            $message = ''

            $stat.Text = "Dokument $($i + 1) von $total : $($file.Name)"
            Append-Status "[$($i + 1)/$total] $($file.FullName)"

            $inputCheck = Inspect-PublisherInput -Path $file.FullName
            if ($inputCheck.Status -ne 'ok') {
                $fail++
                $pdfStatus = switch ($inputCheck.Status) {
                    'cloud_placeholder' { 'offline/prüfen' }
                    'io_error'          { 'lesefehler' }
                    default             { 'ungültig/prüfen' }
                }
                $message = $inputCheck.Message
                Append-Status ('  EINGABE-WARNUNG: ' + $message)
                Add-Row $rows $file.FullName $pdfDest $pdfStatus $odgDest 'nicht versucht' $message
                $progress.Value = $i + 1
                continue
            }

            $pdfIsDir = [System.IO.Directory]::Exists($pdfDest)
            $odgIsDir = $odgCheck.Checked -and [System.IO.Directory]::Exists($odgDest)
            $pdfNeeded = (-not $pdfIsDir) -and (-not [System.IO.File]::Exists($pdfDest))
            $odgNeeded = $odgCheck.Checked -and (-not $odgIsDir) -and (-not [System.IO.File]::Exists($odgDest))

            if ($pdfIsDir) {
                $pdfStatus = 'fehler'
                $fail++
                $message = "Am PDF-Zielpfad existiert bereits ein gleichnamiger Ordner: $pdfDest"
                Append-Status ('  PDF-FEHLER: ' + $message)
            } elseif ($pdfNeeded) {
                $pdfStatus = 'ausstehend'
            } elseif (Test-PdfHeader $pdfDest) {
                $pdfStatus = 'bestehend'
            } else {
                $pdfStatus = 'bestehend/prüfen'
                $invalidExisting++
                $message = 'Die bestehende PDF hat keinen gültigen PDF-Dateikopf. Sie wurde nicht überschrieben.'
                Append-Status ('  PRÜFHINWEIS: ' + $message)
            }

            if ($odgCheck.Checked -and (-not $odgNeeded)) {
                if ($odgIsDir) {
                    $odgStatus = 'fehler'
                    $odgFail++
                    $odgMsg = "Am ODG-Zielpfad existiert bereits ein gleichnamiger Ordner: $odgDest"
                    $message = ($message + ' ODG: ' + $odgMsg).Trim()
                    Append-Status ('  ODG-FEHLER: ' + $odgMsg)
                } elseif (Test-OdgHeader $odgDest) {
                    $odgStatus = 'bestehend'
                } else {
                    $odgStatus = 'bestehend/prüfen'
                    $invalidExisting++
                    $odgMsg = 'Die bestehende ODG hat keinen gültigen ODG-/ZIP-Dateikopf. Sie wurde nicht überschrieben.'
                    $message = ($message + ' ODG: ' + $odgMsg).Trim()
                    Append-Status ('  PRÜFHINWEIS: ' + $odgMsg)
                }
            }

            if (-not $pdfNeeded -and -not $odgNeeded) {
                if (-not $pdfIsDir -and -not $odgIsDir) { $skipped++ }
                Append-Status '  Übersprungen: Ausgabedateien existieren bereits.'
                Add-Row $rows $file.FullName $pdfDest $pdfStatus $odgDest $odgStatus (($message + ' Keine Datei überschrieben').Trim())
                $progress.Value = $i + 1
                continue
            }

            try {
                if ([System.IO.File]::Exists($outSubdir)) {
                    throw "Zielunterordner wird durch eine bestehende Datei blockiert: $outSubdir"
                }
                [System.IO.Directory]::CreateDirectory($outSubdir) | Out-Null
                $stageDir = Join-Path $tempRoot ('document-' + ($i + 1).ToString('D6'))
                [System.IO.Directory]::CreateDirectory($stageDir) | Out-Null
                if ($pdfNeeded) {
                    $res = Invoke-LocalConversion -OfficeExe $office -ProfileUri $profileUri -InputFile $file.FullName `
                        -StageFolder $stageDir -Format 'pdf:draw_pdf_Export' -ExpectedFile ($baseName + '.pdf') -OnTick $uiPump
                    if ($res.Status -eq 'ok') {
                        [System.IO.File]::Move($res.File, $pdfDest)
                        $pdfStatus = 'ok'
                        $ok++
                        Append-Status '  PDF: erfolgreich.'
                    } elseif ($res.Status -eq 'cancelled') {
                        $pdfStatus = 'abgebrochen'
                        $message = $res.Message
                    } else {
                        $pdfStatus = 'fehler'
                        $message = ($message + ' ' + $res.Message).Trim()
                        $fail++
                        Append-Status ('  PDF-FEHLER: ' + $res.Message)
                    }
                } elseif (-not $pdfIsDir) {
                    $skipped++
                    Append-Status ('  PDF existiert; wird nicht überschrieben. Status: ' + $pdfStatus)
                }
                if ($odgCheck.Checked -and $odgNeeded) {
                    if (-not $script:CancelRequested) {
                        try {
                            $res2 = Invoke-LocalConversion -OfficeExe $office -ProfileUri $profileUri -InputFile $file.FullName `
                                -StageFolder $stageDir -Format 'odg:draw8' -ExpectedFile ($baseName + '.odg') -OnTick $uiPump
                            if ($res2.Status -eq 'ok') {
                                [System.IO.File]::Move($res2.File, $odgDest)
                                $odgStatus = 'ok'
                                $odgOk++
                                Append-Status '  ODG: erfolgreich (bearbeitbares Format).'
                            } elseif ($res2.Status -eq 'cancelled') {
                                $odgStatus = 'abgebrochen'
                            } else {
                                $odgStatus = 'fehler'
                                $odgFail++
                                $message = ($message + ' ODG: ' + $res2.Message).Trim()
                                Append-Status ('  ODG-WARNUNG: ' + $res2.Message)
                            }
                        } catch {
                            $odgStatus = 'fehler'
                            $odgFail++
                            $message = ($message + ' ODG: ' + $_.Exception.Message).Trim()
                            Append-Status ('  ODG-WARNUNG: ' + $_.Exception.Message)
                        }
                    } else {
                        $odgStatus = 'abgebrochen'
                    }
                }
            } catch {
                if ($pdfStatus -eq 'ausstehend') {
                    $pdfStatus = 'fehler'
                    $fail++
                    if ($odgCheck.Checked -and $odgNeeded -and $odgStatus -eq 'nicht gewählt') {
                        $odgStatus = 'nicht versucht'
                    }
                } elseif ($odgCheck.Checked -and $odgNeeded -and $odgStatus -eq 'nicht gewählt') {
                    $odgStatus = 'fehler'
                    $odgFail++
                }
                $message = ($message + ' ' + $_.Exception.Message).Trim()
                Append-Status ('  FEHLER: ' + $_.Exception.Message)
            }
            Add-Row $rows $file.FullName $pdfDest $pdfStatus $odgDest $odgStatus $message
            $progress.Value = $i + 1
        }

        $logName = 'PUB-Rettung-Protokoll-' + (Get-Date).ToString('yyyyMMdd-HHmmssfff') + '.csv'
        $csvPath = Join-Path $dst $logName
        $rows | Export-Csv -LiteralPath $csvPath -NoTypeInformation -Delimiter ';' -Encoding UTF8
        Append-Status "Protokoll: $csvPath"
        $stat.Text = "Fertig. Neue PDFs: $ok | Fehler: $fail | Bereits vorhanden: $skipped | Zu prüfen: $invalidExisting | Neue ODGs: $odgOk | ODG-Fehler: $odgFail"
        if ($script:CancelRequested) {
            $stat.Text = 'Abgebrochen. Bis dahin erzeugte Ergebnisse sind gespeichert. ' + $stat.Text
        }
        Append-Status $stat.Text
        [System.Windows.Forms.MessageBox]::Show(
            "$($stat.Text)`r`n`r`nBericht: $csvPath`r`n`r`nBitte PDF-Inhalte visuell kontrollieren und .pub-Originale behalten.",
            'PUB-Rettung: Durchlauf beendet'
        ) | Out-Null
    } catch {
        Append-Status ('SCHWERER FEHLER: ' + $_.Exception.Message)
        $stat.Text = 'Konvertierung mit Fehler beendet. Details im Fenster.'
        [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, 'Fehler') | Out-Null
    } finally {
        if ($tempRoot -and [System.IO.Directory]::Exists($tempRoot)) {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force -ErrorAction SilentlyContinue
        }
        $script:IsBusy = $false
        $goBtn.Enabled = $true
        $cancelBtn.Enabled = $false
        $browseSrc.Enabled = $true
        $browseDst.Enabled = $true
        $browseLo.Enabled = $true
        $subfoldersCheck.Enabled = $true
        $odgCheck.Enabled = $true
        $srcBox.Enabled = $true
        $dstBox.Enabled = $true
        $loBox.Enabled = $true
    }
})

[void]$form.ShowDialog()
$form.Dispose()
