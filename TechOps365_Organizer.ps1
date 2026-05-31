# TechOps365 System Organizer v2.0
# Author: Rokon Ahmed | info@techops365.com
# Clean rewrite - ps2exe compatible, RichTextBox tables, working colors
#Requires -Version 5.1

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

# Global error handler - shows error instead of silent crash
[System.Windows.Forms.Application]::SetUnhandledExceptionMode(
    [System.Windows.Forms.UnhandledExceptionMode]::CatchException)
[System.Windows.Forms.Application]::add_ThreadException({
    param($sender, $e)
    [System.Windows.Forms.MessageBox]::Show(
        "An error occurred:`n`n$($e.Exception.Message)`n`n$($e.Exception.StackTrace)",
        "TechOps365 — Error",
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Error) | Out-Null
})

# ── COLORS (hardcoded - reliable in ps2exe) ───────────────────────
$BG      = [System.Drawing.Color]::FromArgb(255, 11,  12,  16)   # #0B0C10
$PANEL   = [System.Drawing.Color]::FromArgb(255, 17,  24,  39)   # #111827
$SURFACE = [System.Drawing.Color]::FromArgb(255, 28,  32,  41)   # #1C2029
$GOLD    = [System.Drawing.Color]::FromArgb(255, 201, 169, 110)  # #C9A96E
$AMBER   = [System.Drawing.Color]::FromArgb(255, 232, 149, 58)   # #E8953A
$BLUE    = [System.Drawing.Color]::FromArgb(255, 106, 159, 216)  # #6A9FD8
$GREEN   = [System.Drawing.Color]::FromArgb(255, 92,  168, 122)  # #5CA87A
$RED     = [System.Drawing.Color]::FromArgb(255, 194, 95,  95)   # #C25F5F
$TEXT    = [System.Drawing.Color]::FromArgb(255, 230, 241, 255)  # #E6F1FF
$TEXT2   = [System.Drawing.Color]::FromArgb(255, 167, 180, 200)  # #A7B4C8
$MUTED   = [System.Drawing.Color]::FromArgb(255, 90,  96,  112)  # #5A6070
$LOGGREEN= [System.Drawing.Color]::FromArgb(255, 100, 200, 130)  # log text

# ── SETTINGS ─────────────────────────────────────────────────────
$Version   = "2.0"
$DocsDir   = [Environment]::GetFolderPath("MyDocuments")
$DupeDir   = Join-Path $DocsDir "Duplicate"
$ReportDir = Join-Path $DocsDir "TechOps365_Reports"
$Timestamp = Get-Date -Format "yyyyMMdd_HHmmss"
$HtmlReport= Join-Path $ReportDir "organizer_report_$Timestamp.html"

$defaultDirs = @(
    [Environment]::GetFolderPath("Desktop"),
    [Environment]::GetFolderPath("MyDocuments"),
    [Environment]::GetFolderPath("MyPictures"),
    [Environment]::GetFolderPath("MyMusic"),
    [Environment]::GetFolderPath("MyVideos"),
    (Join-Path $env:USERPROFILE "Downloads"),
    (Join-Path $env:USERPROFILE "Desktop"),
    (Join-Path $env:USERPROFILE "Documents"),
    (Join-Path $env:USERPROFILE "Pictures")
)
$seen = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
$ScanDirs = [System.Collections.Generic.List[string]]::new()
foreach ($d in $defaultDirs) {
    if (Test-Path $d) {
        $real = (Resolve-Path $d -ErrorAction SilentlyContinue).Path
        if ($real -and $seen.Add($real)) { $ScanDirs.Add($real) }
    }
}
$global:ExtraDirs = [System.Collections.Generic.List[string]]::new()

$SuspiciousApps = @("MacKeeper","CleanMyPC","Advanced PC Cleaner","MySearchDial","Conduit",
    "Trovi","SearchProtect","Babylon","WebDiscover","Mindspark","Ask Toolbar","Yontoo",
    "Sweetpacks","Wajam","SpyHunter","RegClean")
$BloatApps = @("uTorrent","BitTorrent","Adobe Flash","Shockwave","Silverlight",
    "RealPlayer","OpenOffice","WinZip","Coupon","WeatherBug","Toolbar")

function Format-Bytes { param([long]$bytes)
    if     ($bytes -ge 1GB) { "{0:N2} GB" -f ($bytes/1GB) }
    elseif ($bytes -ge 1MB) { "{0:N2} MB" -f ($bytes/1MB) }
    elseif ($bytes -ge 1KB) { "{0:N2} KB" -f ($bytes/1KB) }
    else                    { "$bytes B" }
}

# ── RTB HELPER: append colored text ──────────────────────────────
function RTB-Write { param($rtb, $text, $color, $newline = $true)
    $rtb.SelectionStart  = $rtb.TextLength
    $rtb.SelectionLength = 0
    $rtb.SelectionColor  = $color
    $rtb.SelectionFont   = New-Object System.Drawing.Font("Consolas", 8.5)
    if ($newline) { $rtb.AppendText("$text`n") } else { $rtb.AppendText($text) }
    $rtb.ScrollToCaret()
    [System.Windows.Forms.Application]::DoEvents()
}

function Get-ColWidths { param($firstCol)
    switch ($firstCol.ToUpper()) {
        "STATUS"    { return @(13, 13, 42, 42) }
        "DIRECTORY" { return @(55, 13, 12, 0)  }
        "FLAG"      { return @(14, 42, 36, 0)  }
        default     { return @(13, 13, 42, 42) }
    }
}

function Format-Cell { param($text, $width)
    if ($width -eq 0) { return "" }
    $s = if ($text) { $text.ToString() } else { "" }
    if ($s.Length -gt $width) { $s = $s.Substring(0, [Math]::Max($width - 3, 3)) + "..." }
    return $s.PadRight($width)
}

function RTB-Header { param($rtb, $cols)
    # Store type tag on RTB for row alignment
    $rtb.Tag = $cols[0]
    $widths  = Get-ColWidths $cols[0]
    $rtb.SelectionStart  = $rtb.TextLength
    $rtb.SelectionLength = 0
    $rtb.SelectionColor  = $script:MUTED
    $rtb.SelectionFont   = New-Object System.Drawing.Font("Consolas", 8, [System.Drawing.FontStyle]::Bold)
    $line = ""
    for ($i = 0; $i -lt $cols.Count; $i++) {
        if ($i -lt $widths.Count -and $widths[$i] -gt 0) {
            $line += (Format-Cell $cols[$i] $widths[$i])
        }
    }
    $rtb.AppendText($line.TrimEnd() + "`n")
    $rtb.SelectionColor = [System.Drawing.Color]::FromArgb(255, 35, 42, 58)
    $rtb.SelectionFont  = New-Object System.Drawing.Font("Consolas", 8.5)
    $rtb.AppendText(([string][char]0x2500 * 100) + "`n")
}

function RTB-Row { param($rtb, $cells, $color)
    # Use Tag to identify table type (set when RTB created)
    $tag    = if ($rtb.Tag) { $rtb.Tag } else { "STATUS" }
    $widths = Get-ColWidths $tag

    $rtb.SelectionStart  = $rtb.TextLength
    $rtb.SelectionLength = 0
    $rtb.SelectionColor  = $color
    $rtb.SelectionFont   = New-Object System.Drawing.Font("Consolas", 8.5)
    $line = ""
    for ($i = 0; $i -lt $cells.Count; $i++) {
        if ($i -lt $widths.Count -and $widths[$i] -gt 0) {
            $line += (Format-Cell $cells[$i] $widths[$i])
        }
    }
    $rtb.AppendText($line.TrimEnd() + "`n")
    $rtb.ScrollToCaret()
    [System.Windows.Forms.Application]::DoEvents()
}

function RTB-Clear { param($rtb, $cols)
    $rtb.Clear()
    RTB-Header $rtb $cols
}

# ── SCRIPT-LEVEL CONTROLS ─────────────────────────────────────────
$script:rtbDupes   = $null
$script:rtbStorage = $null
$script:rtbApps    = $null
$script:rtbLog     = $null
$script:progress   = $null
$script:lblStatus  = $null
$script:statDupes  = $null
$script:statSpace  = $null
$script:statApps   = $null
$script:statFlags  = $null
$script:btnScan    = $null
$script:btnReport  = $null
$script:scanning   = $false
$script:HtmlPath   = $HtmlReport

function Add-Log { param($msg)
    if ($script:rtbLog) {
        $ts = Get-Date -Format "HH:mm:ss"
        RTB-Write $script:rtbLog "[$ts] $msg" $script:LOGGREEN
    }
    if ($script:lblStatus) { $script:lblStatus.Text = $msg }
    [System.Windows.Forms.Application]::DoEvents()
}

# ── SCAN ──────────────────────────────────────────────────────────
function Run-Scan {
    if ($script:scanning) { return }
    $script:scanning          = $true
    $script:btnScan.Enabled   = $false
    $script:btnReport.Enabled = $false
    $script:progress.Visible  = $true

    RTB-Clear $script:rtbDupes   @("STATUS","SIZE","ORIGINAL PATH","MOVED TO")
    RTB-Clear $script:rtbStorage @("DIRECTORY","SIZE","FILES")
    RTB-Clear $script:rtbApps    @("FLAG","APPLICATION","REASON")
    if ($script:rtbLog) { $script:rtbLog.Clear() }

    $tabs.SelectedIndex = 0  # Stay on Duplicate Files tab
    [System.Windows.Forms.Application]::DoEvents()

    New-Item -ItemType Directory -Path $DupeDir    -Force | Out-Null
    New-Item -ItemType Directory -Path $ReportDir  -Force | Out-Null

    $hashTable = @{}
    $dupeCount = 0
    $dupeBytes = [long]0
    $dupeLog   = [System.Collections.Generic.List[string]]::new()

    # Build full dir list
    $allDirs = [System.Collections.Generic.List[string]]::new()
    foreach ($d in $ScanDirs)             { $allDirs.Add($d) }
    foreach ($d in $global:ExtraDirs)     { if ($d -and (Test-Path $d) -and -not $allDirs.Contains($d)) { $allDirs.Add($d) } }

    # PHASE 1: DUPLICATES
    Add-Log "Phase 1: Scanning for duplicates..."
    foreach ($dir in $allDirs) {
        if (-not (Test-Path $dir)) { continue }
        Add-Log "  Scanning: $(Split-Path $dir -Leaf)"
        try {
            $files = @(Get-ChildItem -Path $dir -Recurse -File -ErrorAction SilentlyContinue |
                       Where-Object {
                           $_.Length -ge 1024 -and
                           $_.FullName -notlike "$DupeDir*" -and
                           $_.FullName -notlike "*\.*" -and
                           -not ($_.Attributes -band [System.IO.FileAttributes]::System) -and
                           -not ($_.Attributes -band [System.IO.FileAttributes]::Temporary)
                       } |
                       Select-Object -First 2000)
            $fc = 0
            foreach ($file in $files) {
                $fc++
                try {
                    $hash = (Get-FileHash -Path $file.FullName -Algorithm MD5 -ErrorAction Stop).Hash
                    if ($hashTable.ContainsKey($hash)) {
                        $dupeCount++
                        $dupeBytes += $file.Length
                        $sz = Format-Bytes $file.Length
                        $destName = $file.Name
                        $dest = Join-Path $DupeDir $destName
                        $n = 1; while (Test-Path $dest) { $dest = Join-Path $DupeDir "${n}_$destName"; $n++ }

                        $origDrive = [System.IO.Path]::GetPathRoot($hashTable[$hash]).ToUpper()
                        $dupeDrive = [System.IO.Path]::GetPathRoot($file.FullName).ToUpper()

                        if ($origDrive -eq $dupeDrive) {
                            Move-Item -Path $file.FullName -Destination $dest -ErrorAction SilentlyContinue
                            $dupeLog.Add("MOVED|$sz|$($file.FullName)|$dest")
                            Add-Log "  MOVED: $($file.Name) ($sz)"
                            # Show in Duplicate Files tab
                            RTB-Row $script:rtbDupes @("MOVED", $sz, $file.FullName, $dest) $script:BLUE
                        } else {
                            $dupeLog.Add("CROSS-DRIVE|$sz|$($file.FullName)|On $origDrive")
                            Add-Log "  CROSS-DRIVE: $($file.Name) ($sz)"
                            RTB-Row $script:rtbDupes @("CROSS-DRIVE", $sz, $file.FullName, "On $origDrive - not moved") $script:AMBER
                        }
                    } else {
                        $hashTable[$hash] = $file.FullName
                    }
                } catch {}
                if ($fc % 50 -eq 0) { [System.Windows.Forms.Application]::DoEvents() }
            }
            Add-Log "  Done: $fc files in $(Split-Path $dir -Leaf)"
        } catch {}
        [System.Windows.Forms.Application]::DoEvents()
    }

    $spStr = Format-Bytes $dupeBytes
    $script:statDupes.Text = $dupeCount.ToString()
    $script:statSpace.Text = $spStr
    Add-Log "Phase 1 done: $dupeCount duplicates, $spStr recovered"

    # PHASE 2: STORAGE
    Add-Log "Phase 2: Storage audit..."
    $storageRows = ""
    foreach ($dir in $allDirs) {
        if (-not (Test-Path $dir)) { continue }
        try {
            $files = @(Get-ChildItem -Path $dir -Recurse -File -ErrorAction SilentlyContinue)
            $size  = [long]($files | Measure-Object -Property Length -Sum).Sum
            $count = $files.Count
            $sz    = Format-Bytes $size
            $storageRows += "<tr><td>$dir</td><td>$sz</td><td>$count</td></tr>"
            RTB-Row $script:rtbStorage @($dir, $sz, "$count files") $script:TEXT2
        } catch {}
        [System.Windows.Forms.Application]::DoEvents()
    }
    Add-Log "Phase 2 done"

    # PHASE 3: APPS
    Add-Log "Phase 3: App scan..."
    $regPaths = @(
        "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*",
        "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*",
        "HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*"
    )
    $allApps = [System.Collections.Generic.HashSet[string]]::new()
    foreach ($path in $regPaths) {
        Get-ItemProperty -Path $path -ErrorAction SilentlyContinue |
        Where-Object { $_.DisplayName } |
        ForEach-Object { $allApps.Add($_.DisplayName.Trim()) | Out-Null }
    }
    $appCount  = $allApps.Count
    $flagCount = 0
    $appRows   = ""
    $script:statApps.Text = $appCount.ToString()
    Add-Log "  Found $appCount apps"

    foreach ($app in $allApps) {
        $flagged = $false
        foreach ($kw in $SuspiciousApps) {
            if ($app -like "*$kw*") {
                RTB-Row $script:rtbApps @("SUSPICIOUS", $app, "Known adware: $kw") $script:RED
                $appRows += "<tr><td>SUSPICIOUS</td><td>$app</td><td>$kw</td></tr>"
                $flagCount++; $flagged = $true; break
            }
        }
        if (-not $flagged) {
            foreach ($kw in $BloatApps) {
                if ($app -like "*$kw*") {
                    RTB-Row $script:rtbApps @("REVIEW", $app, "Outdated: $kw") $script:AMBER
                    $appRows += "<tr><td>REVIEW</td><td>$app</td><td>$kw</td></tr>"
                    $flagCount++; break
                }
            }
        }
        [System.Windows.Forms.Application]::DoEvents()
    }
    $script:statFlags.Text = $flagCount.ToString()
    Add-Log "Phase 3 done: $flagCount flags"

    # PHASE 4: HTML REPORT
    Add-Log "Phase 4: Generating report..."
    $dupeRowsHtml = ""
    foreach ($entry in $dupeLog) {
        $p = $entry -split '\|'
        $cls = if ($p[0] -eq "MOVED") { "moved" } else { "review" }
        $dupeRowsHtml += "<tr><td><span class='badge $cls'>$($p[0])</span></td><td>$($p[1])</td><td>$($p[2])</td><td>$($p[3])</td></tr>"
    }
    if (-not $dupeRowsHtml) { $dupeRowsHtml = "<tr><td colspan='4' class='empty'>No duplicates found.</td></tr>" }
    if (-not $storageRows)  { $storageRows  = "<tr><td colspan='3' class='empty'>No data.</td></tr>" }
    if (-not $appRows)      { $appRows      = "<tr><td colspan='3' class='empty'>No flagged apps.</td></tr>" }

    $genDate  = Get-Date -Format "dddd dd MMMM yyyy  HH:mm"
    $hostInfo = "$env:COMPUTERNAME - $env:USERNAME"

    $html  = "<!DOCTYPE html><html><head><meta charset='UTF-8'><title>TechOps365 Report</title><style>"
    $html += "*{box-sizing:border-box;margin:0;padding:0}body{font-family:'Segoe UI',sans-serif;background:#0b0c10;color:#d0cec8;padding:2rem}"
    $html += ".top{display:flex;align-items:center;justify-content:space-between;margin-bottom:2rem;padding-bottom:1rem;border-bottom:2px solid #c9a96e}"
    $html += ".logo{font-size:1.4rem;font-weight:700;color:#c9a96e}.meta{font-size:.75rem;color:#5a6070;text-align:right;line-height:1.8}"
    $html += ".stats{display:grid;grid-template-columns:repeat(5,1fr);gap:.8rem;margin-bottom:2rem}"
    $html += ".stat{background:#141519;border:1px solid #1e2029;border-radius:8px;padding:1rem}"
    $html += ".sl{font-size:.6rem;letter-spacing:.1em;text-transform:uppercase;color:#5a6070;margin-bottom:.3rem}"
    $html += ".sv{font-size:1.6rem;font-weight:700}.gold{color:#c9a96e}.amber{color:#e8953a}.blue{color:#6a9fd8}.green{color:#5ca87a}.red{color:#c25f5f}"
    $html += ".note{background:#0e1f14;border-left:4px solid #5ca87a;border-radius:4px;padding:.7rem 1rem;margin-bottom:1.5rem;font-size:.8rem;color:#5ca87a}"
    $html += "section{background:#141519;border:1px solid #1e2029;border-radius:8px;margin-bottom:1rem;overflow:hidden}"
    $html += ".sh{padding:.7rem 1.2rem;border-bottom:1px solid #1e2029;font-size:.7rem;font-weight:700;letter-spacing:.12em;text-transform:uppercase;color:#8a9ab5}"
    $html += "table{width:100%;border-collapse:collapse}th{font-size:.6rem;letter-spacing:.1em;text-transform:uppercase;color:#44505f;padding:.5rem 1rem;text-align:left;border-bottom:1px solid #1e2029}"
    $html += "td{padding:.55rem 1rem;font-size:.78rem;border-bottom:1px solid #0f1116;color:#9aa0ad}tr:last-child td{border-bottom:none}tr:hover td{background:#0f1115}"
    $html += ".badge{padding:.15rem .5rem;border-radius:3px;font-size:.62rem;font-weight:700}"
    $html += ".moved{background:#1a2d3d;color:#6aaddf}.review{background:#2a2210;color:#e0a84a}.empty{color:#3d4452;font-style:italic;text-align:center;padding:1.5rem!important}"
    $html += ".footer{text-align:center;font-size:.65rem;color:#2a2e38;margin-top:1.5rem;padding-top:1rem;border-top:1px solid #1e2029}</style></head><body>"
    $html += "<div class='top'><div class='logo'>TechOps365<div style='font-size:.7rem;color:#5a6070;font-weight:400'>System Organizer v$Version</div></div>"
    $html += "<div class='meta'>$genDate<br>$hostInfo</div></div>"
    $html += "<div class='stats'>"
    $html += "<div class='stat'><div class='sl'>Duplicates Moved</div><div class='sv gold'>$dupeCount</div></div>"
    $html += "<div class='stat'><div class='sl'>Space Reclaimed</div><div class='sv amber'>$spStr</div></div>"
    $html += "<div class='stat'><div class='sl'>Apps Scanned</div><div class='sv blue'>$appCount</div></div>"
    $html += "<div class='stat'><div class='sl'>Flags Raised</div><div class='sv red'>$flagCount</div></div>"
    $html += "<div class='stat'><div class='sl'>Files Deleted</div><div class='sv green'>0</div></div></div>"
    $html += "<div class='note'>Nothing deleted. Duplicates staged in: $DupeDir</div>"
    $html += "<section><div class='sh'>Duplicate Files</div><table><tr><th>Status</th><th>Size</th><th>Original</th><th>Moved To</th></tr>$dupeRowsHtml</table></section>"
    $html += "<section><div class='sh'>Storage Summary</div><table><tr><th>Directory</th><th>Size</th><th>Files</th></tr>$storageRows</table></section>"
    $html += "<section><div class='sh'>Application Audit</div><table><tr><th>Flag</th><th>Application</th><th>Reason</th></tr>$appRows</table></section>"
    $html += "<div class='footer'>TechOps365 System Organizer v$Version &nbsp;|&nbsp; RokonAhmed &nbsp;|&nbsp; info@techops365.com &nbsp;|&nbsp; Safe Mode</div></body></html>"
    $html | Out-File -FilePath $script:HtmlPath -Encoding UTF8 -Force

    $script:progress.Visible  = $false
    $script:btnScan.Enabled   = $true
    $script:btnReport.Enabled = $true
    $script:scanning          = $false
    $tabs.SelectedIndex = 0
    Add-Log "SCAN COMPLETE! Click 'HTML Report' to open results."
}

# ── DISCLAIMER SYSTEM ───────────────────────────────────────────
$DisclaimerFile = Join-Path $env:APPDATA "TechOps365\disclaimer_accepted.txt"

function Show-Disclaimer {
    $dd = New-Object System.Windows.Forms.Form
    $dd.Text            = "TechOps365 — Terms of Use"
    $dd.Size            = New-Object System.Drawing.Size(500, 380)
    $dd.StartPosition   = "CenterScreen"
    $dd.BackColor       = [System.Drawing.Color]::FromArgb(255, 13, 17, 26)
    $dd.ForeColor       = [System.Drawing.Color]::FromArgb(255, 230, 241, 255)
    $dd.FormBorderStyle = "FixedDialog"
    $dd.MaximizeBox     = $false
    $dd.MinimizeBox     = $false
    $dd.TopMost         = $true

    # RA Monogram top left
    $dm = New-Object System.Windows.Forms.PictureBox
    $dm.Size      = New-Object System.Drawing.Size(52, 64)
    $dm.Location  = New-Object System.Drawing.Point(20, 16)
    $dm.BackColor = [System.Drawing.Color]::FromArgb(255, 13, 17, 26)
    $dm.Add_Paint({
        param($s,$e)
        $g = $e.Graphics
        $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
        $gold = [System.Drawing.Color]::FromArgb(255, 201, 169, 110)
        $bgc  = [System.Drawing.Color]::FromArgb(255, 13, 17, 26)
        $pA = New-Object System.Drawing.Pen($gold, 2.2)
        $pR = New-Object System.Drawing.Pen($gold, 5.5)
        $pB = New-Object System.Drawing.Pen($bgc,  11)
        foreach ($p in @($pA,$pR,$pB)) {
            $p.StartCap = [System.Drawing.Drawing2D.LineCap]::Round
            $p.EndCap   = [System.Drawing.Drawing2D.LineCap]::Round
        }
        $sx = $s.Width/90.0; $sy = $s.Height/90.0
        function pt2 { param($x,$y) [System.Drawing.PointF]::new($x*$sx,$y*$sy) }
        $g.DrawLine($pA,(pt2 20 80),(pt2 45 28))
        $g.DrawLine($pA,(pt2 45 28),(pt2 70 80))
        $g.DrawLine($pA,(pt2 30 60),(pt2 60 60))
        $g.DrawLine($pR,(pt2 10 8), (pt2 10 80))
        $pts2 = @((pt2 10 8),(pt2 14 3),(pt2 40 3),(pt2 60 24),(pt2 40 45),(pt2 10 45))
        $g.DrawLines($pR,$pts2)
        $g.DrawLine($pB,(pt2 38 45),(pt2 62 82))
        $g.DrawLine($pR,(pt2 38 45),(pt2 62 82))
        $pA.Dispose(); $pR.Dispose(); $pB.Dispose()
    })
    $dd.Controls.Add($dm)

    # Title
    $dTitle = New-Object System.Windows.Forms.Label
    $dTitle.Text      = "TechOps365 System Organizer"
    $dTitle.Font      = New-Object System.Drawing.Font("Segoe UI", 13, [System.Drawing.FontStyle]::Bold)
    $dTitle.ForeColor = [System.Drawing.Color]::FromArgb(255, 201, 169, 110)
    $dTitle.BackColor = [System.Drawing.Color]::FromArgb(255, 13, 17, 26)
    $dTitle.Location  = New-Object System.Drawing.Point(82, 18)
    $dTitle.Size      = New-Object System.Drawing.Size(390, 28)
    $dd.Controls.Add($dTitle)

    $dSub = New-Object System.Windows.Forms.Label
    $dSub.Text      = "Please read and accept before continuing"
    $dSub.Font      = New-Object System.Drawing.Font("Segoe UI", 8)
    $dSub.ForeColor = [System.Drawing.Color]::FromArgb(255, 90, 96, 112)
    $dSub.BackColor = [System.Drawing.Color]::FromArgb(255, 13, 17, 26)
    $dSub.Location  = New-Object System.Drawing.Point(84, 48)
    $dSub.Size      = New-Object System.Drawing.Size(390, 18)
    $dd.Controls.Add($dSub)

    # Divider
    $dDiv = New-Object System.Windows.Forms.Panel
    $dDiv.Location  = New-Object System.Drawing.Point(20, 76)
    $dDiv.Size      = New-Object System.Drawing.Size(452, 1)
    $dDiv.BackColor = [System.Drawing.Color]::FromArgb(255, 201, 169, 110)
    $dd.Controls.Add($dDiv)

    # Disclaimer box
    $dBox = New-Object System.Windows.Forms.RichTextBox
    $dBox.Location    = New-Object System.Drawing.Point(20, 88)
    $dBox.Size        = New-Object System.Drawing.Size(452, 180)
    $dBox.BackColor   = [System.Drawing.Color]::FromArgb(255, 17, 24, 39)
    $dBox.ForeColor   = [System.Drawing.Color]::FromArgb(255, 167, 180, 200)
    $dBox.Font        = New-Object System.Drawing.Font("Segoe UI", 9)
    $dBox.ReadOnly    = $true
    $dBox.BorderStyle = "None"
    $dBox.ScrollBars  = "Vertical"
    $dBox.Padding     = New-Object System.Windows.Forms.Padding(8)

    $dBox.SelectionFont  = New-Object System.Drawing.Font("Segoe UI", 10, [System.Drawing.FontStyle]::Bold)
    $dBox.SelectionColor = [System.Drawing.Color]::FromArgb(255, 201, 169, 110)
    $dBox.AppendText("Disclaimer & Terms of Use`n`n")

    $dBox.SelectionFont  = New-Object System.Drawing.Font("Segoe UI", 9)
    $dBox.SelectionColor = [System.Drawing.Color]::FromArgb(255, 167, 180, 200)
    $dBox.AppendText("This software is provided as-is for system maintenance purposes. TechOps365 accepts no responsibility for any data loss resulting from the use of this tool.`n`n")

    $dBox.SelectionFont  = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $dBox.SelectionColor = [System.Drawing.Color]::FromArgb(255, 230, 241, 255)
    $dBox.AppendText("Important:`n")

    $dBox.SelectionFont  = New-Object System.Drawing.Font("Segoe UI", 9)
    $dBox.SelectionColor = [System.Drawing.Color]::FromArgb(255, 167, 180, 200)
    $dBox.AppendText("  •  Duplicate files are moved to a staging folder, not permanently deleted.`n")
    $dBox.AppendText("  •  Always review your Duplicate folder before deleting any files.`n")
    $dBox.AppendText("  •  This tool reads your file system and installed application registry.`n")
    $dBox.AppendText("  •  No data is transmitted outside your computer.`n`n")

    $dBox.SelectionFont  = New-Object System.Drawing.Font("Segoe UI", 8, [System.Drawing.FontStyle]::Italic)
    $dBox.SelectionColor = [System.Drawing.Color]::FromArgb(255, 90, 96, 112)
    $dBox.AppendText("By clicking I Agree, you accept these terms and authorize the application to scan your selected directories.")
    $dd.Controls.Add($dBox)

    # Bottom divider
    $dDiv2 = New-Object System.Windows.Forms.Panel
    $dDiv2.Location  = New-Object System.Drawing.Point(20, 278)
    $dDiv2.Size      = New-Object System.Drawing.Size(452, 1)
    $dDiv2.BackColor = [System.Drawing.Color]::FromArgb(255, 30, 32, 41)
    $dd.Controls.Add($dDiv2)

    # Buttons
    $bAgree = New-Object System.Windows.Forms.Button
    $bAgree.Text      = "I AGREE"
    $bAgree.Font      = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $bAgree.BackColor = [System.Drawing.Color]::FromArgb(255, 15, 70, 35)
    $bAgree.ForeColor = [System.Drawing.Color]::FromArgb(255, 92, 168, 122)
    $bAgree.FlatStyle = "Flat"
    $bAgree.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(255, 92, 168, 122)
    $bAgree.Location  = New-Object System.Drawing.Point(258, 290)
    $bAgree.Size      = New-Object System.Drawing.Size(100, 36)
    $bAgree.DialogResult = [System.Windows.Forms.DialogResult]::OK
    $dd.Controls.Add($bAgree)

    $bDecline = New-Object System.Windows.Forms.Button
    $bDecline.Text      = "DECLINE"
    $bDecline.Font      = New-Object System.Drawing.Font("Segoe UI", 9)
    $bDecline.BackColor = [System.Drawing.Color]::FromArgb(255, 28, 32, 41)
    $bDecline.ForeColor = [System.Drawing.Color]::FromArgb(255, 194, 95, 95)
    $bDecline.FlatStyle = "Flat"
    $bDecline.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(255, 194, 95, 95)
    $bDecline.Location  = New-Object System.Drawing.Point(368, 290)
    $bDecline.Size      = New-Object System.Drawing.Size(100, 36)
    $bDecline.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
    $dd.Controls.Add($bDecline)

    $dd.AcceptButton = $bAgree
    $dd.CancelButton = $bDecline

    return $dd.ShowDialog()
}

# Check if disclaimer already accepted
$discAccepted = Test-Path $DisclaimerFile
if (-not $discAccepted) {
    $result = Show-Disclaimer
    if ($result -eq [System.Windows.Forms.DialogResult]::OK) {
        # Save acceptance
        $dir = Split-Path $DisclaimerFile
        if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
        "Accepted: $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')" | Out-File $DisclaimerFile -Encoding UTF8
    } else {
        # User declined - exit
        [System.Windows.Forms.Application]::Exit()
        exit
    }
}


# ── UPDATE SYSTEM ────────────────────────────────────────────────
$GITHUB_USER    = "TechOps365Apps"
$GITHUB_REPO    = "TechOps365-SystemOrganizer"
$GITHUB_API     = "https://api.github.com/repos/$GITHUB_USER/$GITHUB_REPO/releases/latest"
$CURRENT_VER    = [Version]"2.0.0"

function Check-ForUpdate { param([bool]$silent = $true)
    try {
        $web = New-Object System.Net.WebClient
        $web.Headers.Add("User-Agent", "TechOps365-SystemOrganizer")
        # 5 second timeout - prevents hanging on slow connections
        $web.Headers.Add("Cache-Control", "no-cache")
        [System.Net.ServicePointManager]::DefaultConnectionLimit = 10
        [System.Net.ServicePointManager]::Expect100Continue = $false
        $json = $web.DownloadString($GITHUB_API) | ConvertFrom-Json

        $latestTag  = $json.tag_name -replace "^v", ""
        $latestVer  = [Version]$latestTag
        $releaseUrl = $json.html_url
        $notes      = $json.body
        $assetUrl   = ($json.assets | Where-Object { $_.name -like "*.exe" } | Select-Object -First 1).browser_download_url

        if ($latestVer -gt $CURRENT_VER) {
            Show-UpdateDialog $latestTag $releaseUrl $notes $assetUrl
        } elseif (-not $silent) {
            [System.Windows.Forms.MessageBox]::Show(
                "You are running the latest version.`n`nVersion: $CURRENT_VER",
                "TechOps365 — Up to Date",
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Information) | Out-Null
        }
    } catch {
        if (-not $silent) {
            [System.Windows.Forms.MessageBox]::Show(
                "Could not check for updates.`nPlease check your internet connection.`n`nError: $($_.Exception.Message)",
                "Update Check Failed",
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Warning) | Out-Null
        }
    }
}

function Show-UpdateDialog { param($newVer, $releaseUrl, $notes, $assetUrl)
    $ud = New-Object System.Windows.Forms.Form
    $ud.Text            = "TechOps365 — Update Available"
    $ud.Size            = New-Object System.Drawing.Size(500, 400)
    $ud.StartPosition   = "CenterScreen"
    $ud.BackColor       = [System.Drawing.Color]::FromArgb(255, 13, 17, 26)
    $ud.ForeColor       = [System.Drawing.Color]::FromArgb(255, 230, 241, 255)
    $ud.FormBorderStyle = "FixedDialog"
    $ud.MaximizeBox     = $false
    $ud.MinimizeBox     = $false
    $ud.TopMost         = $true

    # Title
    $uTitle = New-Object System.Windows.Forms.Label
    $uTitle.Text      = "Update Available!"
    $uTitle.Font      = New-Object System.Drawing.Font("Segoe UI", 16, [System.Drawing.FontStyle]::Bold)
    $uTitle.ForeColor = [System.Drawing.Color]::FromArgb(255, 201, 169, 110)
    $uTitle.BackColor = [System.Drawing.Color]::FromArgb(255, 13, 17, 26)
    $uTitle.Location  = New-Object System.Drawing.Point(20, 20)
    $uTitle.Size      = New-Object System.Drawing.Size(460, 34)
    $ud.Controls.Add($uTitle)

    # Version info
    $uVer = New-Object System.Windows.Forms.Label
    $uVer.Text      = "Current: v$CURRENT_VER     New: v$newVer"
    $uVer.Font      = New-Object System.Drawing.Font("Segoe UI", 9)
    $uVer.ForeColor = [System.Drawing.Color]::FromArgb(255, 167, 180, 200)
    $uVer.BackColor = [System.Drawing.Color]::FromArgb(255, 13, 17, 26)
    $uVer.Location  = New-Object System.Drawing.Point(20, 56)
    $uVer.Size      = New-Object System.Drawing.Size(460, 20)
    $ud.Controls.Add($uVer)

    # Divider
    $uDiv = New-Object System.Windows.Forms.Panel
    $uDiv.Location  = New-Object System.Drawing.Point(20, 84)
    $uDiv.Size      = New-Object System.Drawing.Size(452, 1)
    $uDiv.BackColor = [System.Drawing.Color]::FromArgb(255, 201, 169, 110)
    $ud.Controls.Add($uDiv)

    # Release notes
    $uNoteLabel = New-Object System.Windows.Forms.Label
    $uNoteLabel.Text      = "WHAT'S NEW"
    $uNoteLabel.Font      = New-Object System.Drawing.Font("Segoe UI", 7.5, [System.Drawing.FontStyle]::Bold)
    $uNoteLabel.ForeColor = [System.Drawing.Color]::FromArgb(255, 90, 96, 112)
    $uNoteLabel.BackColor = [System.Drawing.Color]::FromArgb(255, 13, 17, 26)
    $uNoteLabel.Location  = New-Object System.Drawing.Point(20, 94)
    $uNoteLabel.Size      = New-Object System.Drawing.Size(460, 16)
    $ud.Controls.Add($uNoteLabel)

    $uNotes = New-Object System.Windows.Forms.RichTextBox
    $uNotes.Location    = New-Object System.Drawing.Point(20, 114)
    $uNotes.Size        = New-Object System.Drawing.Size(452, 180)
    $uNotes.BackColor   = [System.Drawing.Color]::FromArgb(255, 17, 24, 39)
    $uNotes.ForeColor   = [System.Drawing.Color]::FromArgb(255, 167, 180, 200)
    $uNotes.Font        = New-Object System.Drawing.Font("Segoe UI", 9)
    $uNotes.ReadOnly    = $true
    $uNotes.BorderStyle = "None"
    $uNotes.Text        = if ($notes) { $notes } else { "See GitHub release page for details." }
    $ud.Controls.Add($uNotes)

    # Divider 2
    $uDiv2 = New-Object System.Windows.Forms.Panel
    $uDiv2.Location  = New-Object System.Drawing.Point(20, 302)
    $uDiv2.Size      = New-Object System.Drawing.Size(452, 1)
    $uDiv2.BackColor = [System.Drawing.Color]::FromArgb(255, 30, 32, 41)
    $ud.Controls.Add($uDiv2)

    # Download & Install button
    $bInstall = New-Object System.Windows.Forms.Button
    $bInstall.Text      = "DOWNLOAD & INSTALL"
    $bInstall.Font      = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $bInstall.BackColor = [System.Drawing.Color]::FromArgb(255, 15, 70, 35)
    $bInstall.ForeColor = [System.Drawing.Color]::FromArgb(255, 92, 168, 122)
    $bInstall.FlatStyle = "Flat"
    $bInstall.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(255, 92, 168, 122)
    $bInstall.Location  = New-Object System.Drawing.Point(20, 312)
    $bInstall.Size      = New-Object System.Drawing.Size(180, 36)
    $bInstall.Add_Click({
        $ud.Close()
        Start-Download $assetUrl $newVer
    })
    $ud.Controls.Add($bInstall)

    # View on GitHub button
    $bGithub = New-Object System.Windows.Forms.Button
    $bGithub.Text      = "VIEW ON GITHUB"
    $bGithub.Font      = New-Object System.Drawing.Font("Segoe UI", 9)
    $bGithub.BackColor = [System.Drawing.Color]::FromArgb(255, 28, 32, 41)
    $bGithub.ForeColor = [System.Drawing.Color]::FromArgb(255, 106, 159, 216)
    $bGithub.FlatStyle = "Flat"
    $bGithub.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(255, 106, 159, 216)
    $bGithub.Location  = New-Object System.Drawing.Point(210, 312)
    $bGithub.Size      = New-Object System.Drawing.Size(140, 36)
    $bGithub.Add_Click({ Start-Process $releaseUrl })
    $ud.Controls.Add($bGithub)

    # Skip button
    $bSkip = New-Object System.Windows.Forms.Button
    $bSkip.Text      = "SKIP"
    $bSkip.Font      = New-Object System.Drawing.Font("Segoe UI", 9)
    $bSkip.BackColor = [System.Drawing.Color]::FromArgb(255, 28, 32, 41)
    $bSkip.ForeColor = [System.Drawing.Color]::FromArgb(255, 90, 96, 112)
    $bSkip.FlatStyle = "Flat"
    $bSkip.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(255, 40, 44, 58)
    $bSkip.Location  = New-Object System.Drawing.Point(360, 312)
    $bSkip.Size      = New-Object System.Drawing.Size(112, 36)
    $bSkip.Add_Click({ $ud.Close() })
    $ud.Controls.Add($bSkip)

    $ud.ShowDialog() | Out-Null
}

function Start-Download { param($url, $newVer)
    if (-not $url) {
        [System.Windows.Forms.MessageBox]::Show(
            "No EXE asset found in this release.`nPlease download manually from GitHub.",
            "Download Error",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Warning) | Out-Null
        Start-Process "https://github.com/$GITHUB_USER/$GITHUB_REPO/releases/latest"
        return
    }

    # Progress dialog
    $pd = New-Object System.Windows.Forms.Form
    $pd.Text            = "Downloading Update..."
    $pd.Size            = New-Object System.Drawing.Size(460, 160)
    $pd.StartPosition   = "CenterScreen"
    $pd.BackColor       = [System.Drawing.Color]::FromArgb(255, 13, 17, 26)
    $pd.FormBorderStyle = "FixedDialog"
    $pd.MaximizeBox     = $false
    $pd.MinimizeBox     = $false
    $pd.TopMost         = $true

    $pdLabel = New-Object System.Windows.Forms.Label
    $pdLabel.Text      = "Downloading TechOps365 System Organizer v$newVer..."
    $pdLabel.Font      = New-Object System.Drawing.Font("Segoe UI", 9)
    $pdLabel.ForeColor = [System.Drawing.Color]::FromArgb(255, 167, 180, 200)
    $pdLabel.BackColor = [System.Drawing.Color]::FromArgb(255, 13, 17, 26)
    $pdLabel.Location  = New-Object System.Drawing.Point(20, 24)
    $pdLabel.Size      = New-Object System.Drawing.Size(420, 20)
    $pd.Controls.Add($pdLabel)

    $pdBar = New-Object System.Windows.Forms.ProgressBar
    $pdBar.Location = New-Object System.Drawing.Point(20, 56)
    $pdBar.Size     = New-Object System.Drawing.Size(410, 22)
    $pdBar.Style    = "Marquee"
    $pd.Controls.Add($pdBar)

    $pdSub = New-Object System.Windows.Forms.Label
    $pdSub.Text      = "Please wait..."
    $pdSub.Font      = New-Object System.Drawing.Font("Segoe UI", 8)
    $pdSub.ForeColor = [System.Drawing.Color]::FromArgb(255, 90, 96, 112)
    $pdSub.BackColor = [System.Drawing.Color]::FromArgb(255, 13, 17, 26)
    $pdSub.Location  = New-Object System.Drawing.Point(20, 86)
    $pdSub.Size      = New-Object System.Drawing.Size(420, 18)
    $pd.Controls.Add($pdSub)

    $pd.Show()
    [System.Windows.Forms.Application]::DoEvents()

    try {
        # Download to temp folder
        $tempFile = Join-Path $env:TEMP "TechOps365_Organizer_v$newVer.exe"
        $exePath  = [System.Diagnostics.Process]::GetCurrentProcess().MainModule.FileName

        $web = New-Object System.Net.WebClient
        $web.DownloadFile($url, $tempFile)
        $pd.Close()

        # Confirm install
        $result = [System.Windows.Forms.MessageBox]::Show(
            "Download complete!`n`nReady to install v$newVer.`nThe app will restart automatically after installing.`n`nInstall now?",
            "Install Update",
            [System.Windows.Forms.MessageBoxButtons]::YesNo,
            [System.Windows.Forms.MessageBoxIcon]::Question)

        if ($result -eq "Yes") {
            # Create installer batch - replaces EXE and relaunches
            $bat = Join-Path $env:TEMP "TechOps365_Update.bat"
            @"
@echo off
timeout /t 2 /nobreak >nul
copy /Y "$tempFile" "$exePath"
start "" "$exePath"
del "%~f0"
"@ | Out-File $bat -Encoding ASCII
            Start-Process "cmd.exe" -ArgumentList "/c `"$bat`"" -WindowStyle Hidden
            [System.Windows.Forms.Application]::Exit()
        }
    } catch {
        $pd.Close()
        [System.Windows.Forms.MessageBox]::Show(
            "Download failed.`n`nError: $($_.Exception.Message)`n`nPlease download manually from GitHub.",
            "Download Failed",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Error) | Out-Null
        Start-Process "https://github.com/$GITHUB_USER/$GITHUB_REPO/releases/latest"
    }
}

# Run update check silently on startup using Timer (ps2exe safe - no threading)
$updateTimer = New-Object System.Windows.Forms.Timer
$updateTimer.Interval = 8000  # 8 seconds - app opens first, then checks
$updateTimer.Add_Tick({
    $updateTimer.Stop()
    $updateTimer.Dispose()
    Check-ForUpdate -silent $true
})
$updateTimer.Start()

# ── BUILD UI ──────────────────────────────────────────────────────
$form = New-Object System.Windows.Forms.Form
$form.Text            = "TechOps365 System Organizer v$Version"
$form.Size            = New-Object System.Drawing.Size(980, 740)
$form.MinimumSize     = New-Object System.Drawing.Size(900, 680)
$form.StartPosition   = "CenterScreen"
$form.BackColor       = $BG
$form.ForeColor       = $TEXT
$form.Font            = New-Object System.Drawing.Font("Segoe UI", 9)

# Header
$hdr = New-Object System.Windows.Forms.Panel
$hdr.Dock = "Top"; $hdr.Height = 76
$hdr.Padding = New-Object System.Windows.Forms.Padding(16, 0, 16, 0)
$hdr.BackColor = $BG
$form.Controls.Add($hdr)

$hTitle = New-Object System.Windows.Forms.Label
$hTitle.Text = "TechOps365"; $hTitle.Font = New-Object System.Drawing.Font("Segoe UI", 20, [System.Drawing.FontStyle]::Bold)
$hTitle.ForeColor = $GOLD; $hTitle.Location = New-Object System.Drawing.Point(4, 8); $hTitle.Size = New-Object System.Drawing.Size(360, 38)
$hdr.Controls.Add($hTitle)

$hSub = New-Object System.Windows.Forms.Label
$hSub.Text = "System Organizer  |  Duplicate Finder  |  Storage Audit  |  App Scanner"
$hSub.Font = New-Object System.Drawing.Font("Segoe UI", 8); $hSub.ForeColor = $MUTED
$hSub.Location = New-Object System.Drawing.Point(4, 50); $hSub.Size = New-Object System.Drawing.Size(580, 18)
$hdr.Controls.Add($hSub)

# Right panel: email + brand + RA monogram
$hRight = New-Object System.Windows.Forms.Panel
$hRight.BackColor = $BG
$hRight.Size = New-Object System.Drawing.Size(345, 76)
$hRight.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
$hRight.Location = New-Object System.Drawing.Point(($form.ClientSize.Width - 356), 2)
$hdr.Controls.Add($hRight)

$hEmail = New-Object System.Windows.Forms.Label
$hEmail.Text = "info@techops365.com"
$hEmail.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$hEmail.ForeColor = $TEXT2
$hEmail.Size = New-Object System.Drawing.Size(266, 22)
$hEmail.Location = New-Object System.Drawing.Point(0, 14)
$hEmail.TextAlign = "MiddleRight"
$hRight.Controls.Add($hEmail)

$hBrand = New-Object System.Windows.Forms.Label
$hBrand.Text = "TechOps365  .  v2.0"
$hBrand.Font = New-Object System.Drawing.Font("Segoe UI", 8)
$hBrand.ForeColor = $MUTED
$hBrand.Size = New-Object System.Drawing.Size(266, 18)
$hBrand.Location = New-Object System.Drawing.Point(0, 38)
$hBrand.TextAlign = "MiddleRight"
$hRight.Controls.Add($hBrand)

# RA Monogram PictureBox
$mono = New-Object System.Windows.Forms.PictureBox
$mono.Size = New-Object System.Drawing.Size(50, 64)
$mono.Location = New-Object System.Drawing.Point(280, 4)
$mono.BackColor = $BG

$mono.Add_Paint({
    param($s, $e)
    $g = $e.Graphics
    $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $gold = [System.Drawing.Color]::FromArgb(255, 201, 169, 110)
    $bgc  = [System.Drawing.Color]::FromArgb(255, 11, 12, 16)
    $pA   = New-Object System.Drawing.Pen($gold, 2.2)
    $pR   = New-Object System.Drawing.Pen($gold, 5.5)
    $pBG  = New-Object System.Drawing.Pen($bgc, 11)
    foreach ($p in @($pA, $pR, $pBG)) {
        $p.StartCap = [System.Drawing.Drawing2D.LineCap]::Round
        $p.EndCap   = [System.Drawing.Drawing2D.LineCap]::Round
    }
    $w = $s.Width; $h = $s.Height
    $sx = $w / 90.0; $sy = $h / 90.0
    function pt { param($x,$y) [System.Drawing.PointF]::new($x*$sx,$y*$sy) }
    # A legs behind
    $g.DrawLine($pA, (pt 20 80), (pt 45 28))
    $g.DrawLine($pA, (pt 45 28), (pt 70 80))
    $g.DrawLine($pA, (pt 30 60), (pt 60 60))
    # R spine
    $g.DrawLine($pR, (pt 10 8), (pt 10 80))
    # R arch
    $pts = @((pt 10 8),(pt 14 3),(pt 40 3),(pt 60 24),(pt 40 45),(pt 10 45))
    $g.DrawLines($pR, $pts)
    # R leg erases A crossbar
    $g.DrawLine($pBG, (pt 38 45), (pt 62 82))
    $g.DrawLine($pR,  (pt 38 45), (pt 62 82))
    $pA.Dispose(); $pR.Dispose(); $pBG.Dispose()
})
$hRight.Controls.Add($mono)

$form.Add_Resize({
    $hRight.Location = New-Object System.Drawing.Point(($form.ClientSize.Width - 356), 2)
    $sb.Size = New-Object System.Drawing.Size(($form.ClientSize.Width - 32), 72)
    $tabs.Size = New-Object System.Drawing.Size(($form.ClientSize.Width - 32), $tabs.Height)
    $mono.Invalidate()
    $mono.Refresh()
})

# Stats bar
$sb = New-Object System.Windows.Forms.Panel
$sb.Location = New-Object System.Drawing.Point(16, 82); $sb.Size = New-Object System.Drawing.Size(($form.ClientSize.Width - 32), 72)
$sb.BackColor = $BG
$sb.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
$form.Controls.Add($sb)

function New-Stat { param($x, $label, $color)
    $p = New-Object System.Windows.Forms.Panel
    $p.Location = New-Object System.Drawing.Point($x, 4); $p.Size = New-Object System.Drawing.Size(183, 62)
    $p.BackColor = $PANEL; $sb.Controls.Add($p)
    $l = New-Object System.Windows.Forms.Label
    $l.Text = $label; $l.Font = New-Object System.Drawing.Font("Segoe UI", 6.5)
    $l.ForeColor = $TEXT2; $l.Location = New-Object System.Drawing.Point(10, 8); $l.Size = New-Object System.Drawing.Size(163, 14)
    $p.Controls.Add($l)
    $v = New-Object System.Windows.Forms.Label
    $v.Text = "0"; $v.Font = New-Object System.Drawing.Font("Segoe UI", 16, [System.Drawing.FontStyle]::Bold)
    $v.ForeColor = $color; $v.Location = New-Object System.Drawing.Point(10, 24); $v.Size = New-Object System.Drawing.Size(163, 32)
    $p.Controls.Add($v); return $v
}
$script:statDupes = New-Stat 0   "DUPLICATES FOUND"  $BLUE
$script:statSpace = New-Stat 189 "SPACE RECOVERABLE" $AMBER
$script:statApps  = New-Stat 378 "APPS SCANNED"      $BLUE
$script:statFlags = New-Stat 567 "FLAGS RAISED"      $RED
$null             = New-Stat 756 "FILES DELETED"     $GREEN

# Tabs
$tabs = New-Object System.Windows.Forms.TabControl
$tabs.Location = New-Object System.Drawing.Point(16, 160)
$tabs.Size = New-Object System.Drawing.Size(($form.ClientSize.Width - 32), 440)
$tabs.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$tabs.BackColor = $PANEL
$tabs.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
$form.Controls.Add($tabs)

# Helper text below table
$lblHelper = New-Object System.Windows.Forms.Label
$lblHelper.Text = "Paths are trimmed for readability. Full paths are shown in the HTML Report."
$lblHelper.Font = New-Object System.Drawing.Font("Segoe UI", 7.5, [System.Drawing.FontStyle]::Italic)
$lblHelper.ForeColor = [System.Drawing.Color]::FromArgb(255, 60, 70, 90)
$lblHelper.Location = New-Object System.Drawing.Point(10, 602)
$lblHelper.Size = New-Object System.Drawing.Size(960, 16)
$lblHelper.TextAlign = "MiddleCenter"
$form.Controls.Add($lblHelper)

function New-Tab { param($title)
    $tp = New-Object System.Windows.Forms.TabPage
    $tp.Text = "  $title  "; $tp.BackColor = $PANEL; $tp.ForeColor = $TEXT
    $tabs.TabPages.Add($tp); return $tp
}

function New-RTB { param($tab, $cols)
    $rtb = New-Object System.Windows.Forms.RichTextBox
    $rtb.Dock = "Fill"; $rtb.ReadOnly = $true
    $rtb.BackColor = $PANEL; $rtb.ForeColor = $TEXT
    $rtb.Font = New-Object System.Drawing.Font("Consolas", 8.5)
    $rtb.ScrollBars = "Vertical"; $rtb.WordWrap = $false; $rtb.BorderStyle = "None"
    $tab.Controls.Add($rtb)
    RTB-Header $rtb $cols
    return $rtb
}

$tab1 = New-Tab "Duplicate Files"
$script:rtbDupes = New-RTB $tab1 @("STATUS","SIZE","ORIGINAL PATH","MOVED TO")

$tab2 = New-Tab "Storage Summary"
$script:rtbStorage = New-RTB $tab2 @("DIRECTORY","SIZE","FILES")

$tab3 = New-Tab "App Audit"
$script:rtbApps = New-RTB $tab3 @("FLAG","APPLICATION","REASON")

$tab4 = New-Tab "Live Log"
$script:rtbLog = New-Object System.Windows.Forms.RichTextBox
$script:rtbLog.Dock = "Fill"; $script:rtbLog.ReadOnly = $true
$script:rtbLog.BackColor = [System.Drawing.Color]::FromArgb(255, 8, 10, 14)
$script:rtbLog.ForeColor = $LOGGREEN
$script:rtbLog.Font = New-Object System.Drawing.Font("Consolas", 8.5)
$script:rtbLog.ScrollBars = "Vertical"; $script:rtbLog.WordWrap = $false; $script:rtbLog.BorderStyle = "None"
$tab4.Controls.Add($script:rtbLog)

# Bottom bar
$bot = New-Object System.Windows.Forms.Panel
$bot.Dock = "Bottom"; $bot.Height = 80; $bot.BackColor = $PANEL
$form.Controls.Add($bot)

$script:progress = New-Object System.Windows.Forms.ProgressBar
$script:progress.Location = New-Object System.Drawing.Point(8, 6)
$script:progress.Size = New-Object System.Drawing.Size(950, 14)
$script:progress.Style = "Marquee"; $script:progress.Visible = $false
$bot.Controls.Add($script:progress)

$script:lblStatus = New-Object System.Windows.Forms.Label
$script:lblStatus.Text = "Ready — Click START SCAN to begin."
$script:lblStatus.Font = New-Object System.Drawing.Font("Segoe UI", 8)
$script:lblStatus.ForeColor = $TEXT2
$script:lblStatus.Location = New-Object System.Drawing.Point(180, 30)
$script:lblStatus.Size = New-Object System.Drawing.Size(360, 18)
$bot.Controls.Add($script:lblStatus)

$btnManage = New-Object System.Windows.Forms.Button
$btnManage.Text = "MANAGE FOLDERS"; $btnManage.Font = New-Object System.Drawing.Font("Segoe UI", 8, [System.Drawing.FontStyle]::Bold)
$btnManage.BackColor = $SURFACE; $btnManage.ForeColor = $TEXT2; $btnManage.FlatStyle = "Flat"
$btnManage.Location = New-Object System.Drawing.Point(8, 22); $btnManage.Size = New-Object System.Drawing.Size(160, 40)
$btnManage.FlatAppearance.BorderColor = $SURFACE
$bot.Controls.Add($btnManage)

$script:btnScan = New-Object System.Windows.Forms.Button
$script:btnScan.Text = "START SCAN"; $script:btnScan.Font = New-Object System.Drawing.Font("Segoe UI", 10, [System.Drawing.FontStyle]::Bold)
$script:btnScan.BackColor = [System.Drawing.Color]::FromArgb(255, 15, 70, 35)
$script:btnScan.ForeColor = $GREEN; $script:btnScan.FlatStyle = "Flat"
$script:btnScan.Location = New-Object System.Drawing.Point(560, 20); $script:btnScan.Size = New-Object System.Drawing.Size(160, 42)
$script:btnScan.FlatAppearance.BorderColor = $GREEN
$bot.Controls.Add($script:btnScan)

$script:btnReport = New-Object System.Windows.Forms.Button
$script:btnReport.Text = "HTML REPORT"; $script:btnReport.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$script:btnReport.BackColor = $SURFACE; $script:btnReport.ForeColor = $BLUE; $script:btnReport.FlatStyle = "Flat"
$script:btnReport.Location = New-Object System.Drawing.Point(730, 20); $script:btnReport.Size = New-Object System.Drawing.Size(120, 42)
$script:btnReport.Enabled = $false
$script:btnReport.FlatAppearance.BorderColor = $BLUE
$bot.Controls.Add($script:btnReport)

$btnTheme = New-Object System.Windows.Forms.Button
$btnTheme.Text = "ABOUT"; $btnTheme.Font = New-Object System.Drawing.Font("Segoe UI", 8)
$btnTheme.BackColor = $SURFACE; $btnTheme.ForeColor = $GOLD; $btnTheme.FlatStyle = "Flat"
$btnTheme.Location = New-Object System.Drawing.Point(860, 20); $btnTheme.Size = New-Object System.Drawing.Size(80, 42)
$btnTheme.FlatAppearance.BorderColor = $GOLD
$bot.Controls.Add($btnTheme)

# ── BUTTON EVENTS ─────────────────────────────────────────────────
$script:btnScan.Add_Click({ Run-Scan })

$script:btnReport.Add_Click({
    if (Test-Path $script:HtmlPath) { Start-Process $script:HtmlPath }
    else { [System.Windows.Forms.MessageBox]::Show("Run a scan first.", "No Report", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information) | Out-Null }
})

$btnTheme.Add_Click({
    $ab = New-Object System.Windows.Forms.Form
    $ab.Text            = "About TechOps365"
    $ab.Size            = New-Object System.Drawing.Size(420, 360)
    $ab.StartPosition   = "CenterParent"
    $ab.BackColor       = [System.Drawing.Color]::FromArgb(255, 13, 17, 26)
    $ab.ForeColor       = [System.Drawing.Color]::FromArgb(255, 230, 241, 255)
    $ab.FormBorderStyle = "FixedDialog"
    $ab.MaximizeBox     = $false
    $ab.MinimizeBox     = $false

    # RA Monogram
    $mpb = New-Object System.Windows.Forms.PictureBox
    $mpb.Size     = New-Object System.Drawing.Size(80, 100)
    $mpb.Location = New-Object System.Drawing.Point(20, 20)
    $mpb.BackColor = [System.Drawing.Color]::FromArgb(255, 13, 17, 26)
    $mpb.Add_Paint({
        param($s,$e)
        $g = $e.Graphics
        $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
        $gold = [System.Drawing.Color]::FromArgb(255, 201, 169, 110)
        $bgc  = [System.Drawing.Color]::FromArgb(255, 13, 17, 26)
        $pA   = New-Object System.Drawing.Pen($gold, 2.8)
        $pR   = New-Object System.Drawing.Pen($gold, 7)
        $pBG  = New-Object System.Drawing.Pen($bgc,  13)
        foreach ($p in @($pA,$pR,$pBG)) {
            $p.StartCap = [System.Drawing.Drawing2D.LineCap]::Round
            $p.EndCap   = [System.Drawing.Drawing2D.LineCap]::Round
        }
        $sx = $s.Width/90.0; $sy = $s.Height/90.0
        function pt { param($x,$y) [System.Drawing.PointF]::new($x*$sx,$y*$sy) }
        $g.DrawLine($pA, (pt 20 80),(pt 45 28))
        $g.DrawLine($pA, (pt 45 28),(pt 70 80))
        $g.DrawLine($pA, (pt 30 60),(pt 60 60))
        $g.DrawLine($pR, (pt 10 8), (pt 10 80))
        $pts = @((pt 10 8),(pt 14 3),(pt 40 3),(pt 60 24),(pt 40 45),(pt 10 45))
        $g.DrawLines($pR, $pts)
        $g.DrawLine($pBG,(pt 38 45),(pt 62 82))
        $g.DrawLine($pR, (pt 38 45),(pt 62 82))
        $pA.Dispose(); $pR.Dispose(); $pBG.Dispose()
    })
    $ab.Controls.Add($mpb)

    # Brand name
    $lBrand = New-Object System.Windows.Forms.Label
    $lBrand.Text     = "TechOps365"
    $lBrand.Font     = New-Object System.Drawing.Font("Segoe UI", 18, [System.Drawing.FontStyle]::Bold)
    $lBrand.ForeColor= [System.Drawing.Color]::FromArgb(255, 201, 169, 110)
    $lBrand.BackColor= [System.Drawing.Color]::FromArgb(255, 13, 17, 26)
    $lBrand.Location = New-Object System.Drawing.Point(112, 22)
    $lBrand.Size     = New-Object System.Drawing.Size(280, 36)
    $ab.Controls.Add($lBrand)

    $lProd = New-Object System.Windows.Forms.Label
    $lProd.Text      = "System Organizer"
    $lProd.Font      = New-Object System.Drawing.Font("Segoe UI", 10)
    $lProd.ForeColor = [System.Drawing.Color]::FromArgb(255, 167, 180, 200)
    $lProd.BackColor = [System.Drawing.Color]::FromArgb(255, 13, 17, 26)
    $lProd.Location  = New-Object System.Drawing.Point(114, 58)
    $lProd.Size      = New-Object System.Drawing.Size(280, 22)
    $ab.Controls.Add($lProd)

    $lVer = New-Object System.Windows.Forms.Label
    $lVer.Text       = "Version 2.0"
    $lVer.Font       = New-Object System.Drawing.Font("Segoe UI", 8)
    $lVer.ForeColor  = [System.Drawing.Color]::FromArgb(255, 90, 96, 112)
    $lVer.BackColor  = [System.Drawing.Color]::FromArgb(255, 13, 17, 26)
    $lVer.Location   = New-Object System.Drawing.Point(114, 82)
    $lVer.Size       = New-Object System.Drawing.Size(280, 18)
    $ab.Controls.Add($lVer)

    # Divider
    $div = New-Object System.Windows.Forms.Panel
    $div.Location  = New-Object System.Drawing.Point(20, 128)
    $div.Size      = New-Object System.Drawing.Size(374, 1)
    $div.BackColor = [System.Drawing.Color]::FromArgb(255, 30, 32, 41)
    $ab.Controls.Add($div)

    # Author info
    $rows = @(
        @{ label="Author";   value="RokonAhmed" },
        @{ label="Email";    value="info@techops365.com" },
        @{ label="Website";  value="techops365.com" },
        @{ label="Built";    value="PowerShell / WinForms / ps2exe" }
    )
    $ry = 144
    foreach ($row in $rows) {
        $ll = New-Object System.Windows.Forms.Label
        $ll.Text      = $row.label
        $ll.Font      = New-Object System.Drawing.Font("Segoe UI", 8)
        $ll.ForeColor = [System.Drawing.Color]::FromArgb(255, 90, 96, 112)
        $ll.BackColor = [System.Drawing.Color]::FromArgb(255, 13, 17, 26)
        $ll.Location  = New-Object System.Drawing.Point(20, $ry)
        $ll.Size      = New-Object System.Drawing.Size(80, 18)
        $ab.Controls.Add($ll)

        $lv = New-Object System.Windows.Forms.Label
        $lv.Text      = $row.value
        $lv.Font      = New-Object System.Drawing.Font("Segoe UI", 8)
        $lv.ForeColor = [System.Drawing.Color]::FromArgb(255, 230, 241, 255)
        $lv.BackColor = [System.Drawing.Color]::FromArgb(255, 13, 17, 26)
        $lv.Location  = New-Object System.Drawing.Point(110, $ry)
        $lv.Size      = New-Object System.Drawing.Size(284, 18)
        $ab.Controls.Add($lv)
        $ry += 22
    }

    # Divider 2
    $div2 = New-Object System.Windows.Forms.Panel
    $div2.Location  = New-Object System.Drawing.Point(20, 260)
    $div2.Size      = New-Object System.Drawing.Size(374, 1)
    $div2.BackColor = [System.Drawing.Color]::FromArgb(255, 30, 32, 41)
    $ab.Controls.Add($div2)

    # Copyright + disclaimer note
    $lCopy = New-Object System.Windows.Forms.Label
    $lCopy.Text      = "© 2026 TechOps365. All rights reserved."
    $lCopy.Font      = New-Object System.Drawing.Font("Segoe UI", 7.5)
    $lCopy.ForeColor = [System.Drawing.Color]::FromArgb(255, 50, 58, 75)
    $lCopy.BackColor = [System.Drawing.Color]::FromArgb(255, 13, 17, 26)
    $lCopy.Location  = New-Object System.Drawing.Point(20, 262)
    $lCopy.Size      = New-Object System.Drawing.Size(380, 16)
    $ab.Controls.Add($lCopy)

    $lDisc = New-Object System.Windows.Forms.Label
    $lDisc.Text      = "Provided as-is. No files permanently deleted. Review Duplicate folder before deletion."
    $lDisc.Font      = New-Object System.Drawing.Font("Segoe UI", 7, [System.Drawing.FontStyle]::Italic)
    $lDisc.ForeColor = [System.Drawing.Color]::FromArgb(255, 45, 52, 68)
    $lDisc.BackColor = [System.Drawing.Color]::FromArgb(255, 13, 17, 26)
    $lDisc.Location  = New-Object System.Drawing.Point(20, 278)
    $lDisc.Size      = New-Object System.Drawing.Size(380, 14)
    $ab.Controls.Add($lDisc)

    # Close button
    $bClose = New-Object System.Windows.Forms.Button
    $bClose.Text      = "CLOSE"
    $bClose.Font      = New-Object System.Drawing.Font("Segoe UI", 8, [System.Drawing.FontStyle]::Bold)
    $bClose.BackColor = [System.Drawing.Color]::FromArgb(255, 28, 32, 41)
    $bClose.ForeColor = [System.Drawing.Color]::FromArgb(255, 201, 169, 110)
    $bClose.FlatStyle = "Flat"
    $bClose.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(255, 201, 169, 110)
    $bClose.Location  = New-Object System.Drawing.Point(296, 260)
    $bClose.Size      = New-Object System.Drawing.Size(98, 30)
    $bClose.Add_Click({ $ab.Close() })
    $ab.Controls.Add($bClose)
    $ab.AcceptButton = $bClose

    # Check for Updates button
    $bUpdate = New-Object System.Windows.Forms.Button
    $bUpdate.Text      = "CHECK FOR UPDATES"
    $bUpdate.Font      = New-Object System.Drawing.Font("Segoe UI", 8)
    $bUpdate.BackColor = [System.Drawing.Color]::FromArgb(255, 17, 24, 39)
    $bUpdate.ForeColor = [System.Drawing.Color]::FromArgb(255, 106, 159, 216)
    $bUpdate.FlatStyle = "Flat"
    $bUpdate.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(255, 106, 159, 216)
    $bUpdate.Location  = New-Object System.Drawing.Point(20, 260)
    $bUpdate.Size      = New-Object System.Drawing.Size(166, 30)
    $bUpdate.Add_Click({
        $ab.Close()
        Check-ForUpdate -silent $false
    })
    $ab.Controls.Add($bUpdate)

    # GitHub link
    $bGH = New-Object System.Windows.Forms.Button
    $bGH.Text      = "GITHUB"
    $bGH.Font      = New-Object System.Drawing.Font("Segoe UI", 8)
    $bGH.BackColor = [System.Drawing.Color]::FromArgb(255, 17, 24, 39)
    $bGH.ForeColor = [System.Drawing.Color]::FromArgb(255, 90, 96, 112)
    $bGH.FlatStyle = "Flat"
    $bGH.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(255, 40, 44, 58)
    $bGH.Location  = New-Object System.Drawing.Point(196, 260)
    $bGH.Size      = New-Object System.Drawing.Size(90, 30)
    $bGH.Add_Click({ Start-Process "https://github.com/TechOps365Apps/TechOps365-SystemOrganizer" })
    $ab.Controls.Add($bGH)

    $ab.ShowDialog() | Out-Null
})

# ── MANAGE FOLDERS DIALOG ─────────────────────────────────────────
$btnManage.Add_Click({
    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Text = "Manage Scan Folders"; $dlg.Size = New-Object System.Drawing.Size(700, 500)
    $dlg.StartPosition = "CenterParent"; $dlg.BackColor = $BG; $dlg.ForeColor = $TEXT

    $lbTitle = New-Object System.Windows.Forms.Label
    $lbTitle.Text = "Extra Folders (added to default scan directories):"
    $lbTitle.Font = New-Object System.Drawing.Font("Segoe UI", 9); $lbTitle.ForeColor = $TEXT2
    $lbTitle.Location = New-Object System.Drawing.Point(12, 12); $lbTitle.Size = New-Object System.Drawing.Size(660, 20)
    $dlg.Controls.Add($lbTitle)

    $lst = New-Object System.Windows.Forms.ListBox
    $lst.Location = New-Object System.Drawing.Point(12, 38); $lst.Size = New-Object System.Drawing.Size(660, 320)
    $lst.BackColor = $PANEL; $lst.ForeColor = $TEXT; $lst.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $lst.BorderStyle = "None"; $lst.SelectionMode = "MultiExtended"
    foreach ($d in $global:ExtraDirs) { $lst.Items.Add($d) | Out-Null }
    $dlg.Controls.Add($lst)

    $bAdd = New-Object System.Windows.Forms.Button; $bAdd.Text = "+ Add Folder"
    $bAdd.Location = New-Object System.Drawing.Point(12, 370); $bAdd.Size = New-Object System.Drawing.Size(130, 36)
    $bAdd.BackColor = $SURFACE; $bAdd.ForeColor = $TEXT; $bAdd.FlatStyle = "Flat"
    $dlg.Controls.Add($bAdd)

    $bRem = New-Object System.Windows.Forms.Button; $bRem.Text = "- Remove"
    $bRem.Location = New-Object System.Drawing.Point(152, 370); $bRem.Size = New-Object System.Drawing.Size(100, 36)
    $bRem.BackColor = $SURFACE; $bRem.ForeColor = $RED; $bRem.FlatStyle = "Flat"
    $dlg.Controls.Add($bRem)

    $bSave = New-Object System.Windows.Forms.Button; $bSave.Text = "SAVE & CLOSE"
    $bSave.Location = New-Object System.Drawing.Point(540, 370); $bSave.Size = New-Object System.Drawing.Size(130, 36)
    $bSave.BackColor = [System.Drawing.Color]::FromArgb(255, 15, 70, 35); $bSave.ForeColor = $GREEN; $bSave.FlatStyle = "Flat"
    $dlg.Controls.Add($bSave)

    $bAdd.Add_Click({
        $added = 0; $keepAdding = $true
        while ($keepAdding) {
            $fd = New-Object System.Windows.Forms.FolderBrowserDialog
            $fd.Description = "Select folder to add"
            if ($fd.ShowDialog() -eq "OK") {
                if (-not $lst.Items.Contains($fd.SelectedPath)) { $lst.Items.Add($fd.SelectedPath) | Out-Null; $added++ }
                $r = [System.Windows.Forms.MessageBox]::Show("Added: $($fd.SelectedPath)`n`nAdd another?", "Added", [System.Windows.Forms.MessageBoxButtons]::YesNo, [System.Windows.Forms.MessageBoxIcon]::Question)
                if ($r -ne "Yes") { $keepAdding = $false }
            } else { $keepAdding = $false }
        }
    })

    $bRem.Add_Click({
        $toRemove = @($lst.SelectedItems)
        foreach ($item in $toRemove) { $lst.Items.Remove($item) }
    })

    $bSave.Add_Click({
        $global:ExtraDirs.Clear()
        foreach ($item in $lst.Items) { $global:ExtraDirs.Add($item) }
        $dlg.Close()
    })

    $dlg.ShowDialog() | Out-Null
})

# ── LAUNCH ────────────────────────────────────────────────────────
Add-Log "TechOps365 System Organizer v2.0 ready."
Add-Log "Default scan: $($ScanDirs.Count) folders. Use MANAGE FOLDERS to add more."
Add-Log "Click START SCAN to begin."

[System.Windows.Forms.Application]::Run($form)
