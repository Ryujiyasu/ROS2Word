# End-to-end check for the Word edition: a sender + ROS2Word.docm (ListenFor) -> dump tables.
# ASCII-only on purpose (PowerShell 5.1 + BOM-less file).
param(
    [double]$Seconds = 20,
    [string]$Sender = 'ros2_echo.sh',               # *.sh runs inside WSL (real ROS 2); *.py runs with $Python
    [string]$Python = 'python',
    [double]$SenderSeconds = 16,
    [string]$SenderArgs = '',
    [string]$Snapshot = '',                         # PNG path: picture of the grid (layout table)
    [double]$DropPct = 0
)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
# Open a copy outside OneDrive: right after a build OneDrive may still be syncing the file, and a hidden
# Word then fails (or waits on an invisible dialog). Plain [string]: Word COM hangs on PSObject-wrapped paths.
$docm = [string](Join-Path $env:TEMP 'ros2word_e2e.docm')
Copy-Item (Join-Path $root 'ROS2Word.docm') $docm -Force

function Find-Table($doc, $title) {
    foreach ($t in $doc.Tables) { if ($t.Title -eq $title) { return $t } }
    return $null
}
function Show-Table($tb) {
    if (-not $tb) { return }
    for ($r = 1; $r -le $tb.Rows.Count; $r++) {
        $cells = @()
        for ($c = 1; $c -le $tb.Columns.Count; $c++) {
            $s = $tb.Cell($r, $c).Range.Text; $cells += $s.Substring(0, $s.Length - 2)
        }
        Write-Host ($cells -join ' | ')
    }
}

$wd = New-Object -ComObject Word.Application
$wd.Visible = $false
$wd.DisplayAlerts = 0
$doc = $null
try {
    $doc = $wd.Documents.Open($docm)
    [void]$wd.Run('ClearAll')
    $a1 = 'cfg_drop'; $a2 = [string]$DropPct; [void]$wd.Run('SetConfig', [ref]$a1, [ref]$a2)   # Word's Run takes its arguments ByRef
    $py = $null
    if ($Sender) {
        if ($Sender -like '*.sh') {
            $p = "$PSScriptRoot\$Sender" -replace '\\', '/'
            $p = '/mnt/' + $p.Substring(0, 1).ToLower() + $p.Substring(2)
            $py = Start-Process 'wsl.exe' -ArgumentList (@('-d', 'Ubuntu', '--', 'bash', "`"$p`"", "$SenderSeconds") + ($SenderArgs -split ' ' | Where-Object { $_ })) -PassThru -NoNewWindow
        } else {
            $py = Start-Process $Python -ArgumentList (@("`"$PSScriptRoot\$Sender`"", '--seconds', "$SenderSeconds") + ($SenderArgs -split ' ' | Where-Object { $_ })) -PassThru -NoNewWindow
        }
    }
    $t0 = Get-Date
    $sec = [double]$Seconds; $n = $wd.Run('ListenForReport', [ref]$sec)
    if ($py) { $py.WaitForExit() }
    Write-Host ("packets received: $n  ({0:n1} s)" -f ((Get-Date) - $t0).TotalSeconds)
    Write-Host ("turtle: " + $wd.Run('PoseText'))
    Write-Host ("status: " + $wd.Run('StatusText'))

    if ($Snapshot) {
        # Range.EnhMetaFileBits = the range drawn as an EMF; render it to PNG with System.Drawing
        Add-Type -AssemblyName System.Drawing
        $bits = [byte[]](Find-Table $doc 'layout').Range.EnhMetaFileBits
        $ms = New-Object IO.MemoryStream(, $bits)
        $mf = New-Object Drawing.Imaging.Metafile($ms)
        $scale = 2.0
        $w = [int]($mf.Width * $scale * 96 / $mf.HorizontalResolution)
        $h = [int]($mf.Height * $scale * 96 / $mf.VerticalResolution)
        $bmp = New-Object Drawing.Bitmap($w, $h)
        $g = [Drawing.Graphics]::FromImage($bmp)
        $g.Clear([Drawing.Color]::White)
        $g.DrawImage($mf, 0, 0, $w, $h)
        $bmp.Save($Snapshot, [Drawing.Imaging.ImageFormat]::Png)
        $g.Dispose(); $bmp.Dispose(); $mf.Dispose()
        Write-Host "snapshot: $Snapshot"
    }

    Write-Host '=== participants ==='
    Show-Table (Find-Table $doc 'participants')
    Write-Host '=== endpoints ==='
    Show-Table (Find-Table $doc 'endpoints')
}
finally {
    if ($doc) { $doc.Close(0) }
    $wd.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($wd)
}
