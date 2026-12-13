# Make an animated GIF of the manuscript-paper turtle: open ROS2Word.docm visibly, run StartListen (the same
# timer path as the button), let real ROS 2 in WSL drive the turtle, capture the Word window, join with ffmpeg.
# Word edition of ROS2Excel/tools/make_gif.ps1. ASCII-only on purpose (PowerShell 5.1 + BOM-less file).
param(
    [string]$Out = 'docs\word_turtle.gif',
    [double]$Seconds = 50,            # how long to capture
    [double]$SenderSeconds = 46,      # long: visible Word needs ~20 s to write the discovery tables first
    [double]$AngularZ = 0.45,         # bigger circle than the default 0.9 (the grid is only 20 x 20)
    [string]$Sender = 'ros2_echo.sh',
    [double]$Fps = 8,
    [double]$Speed = 2,               # GIF plays this many times faster than real time
    [int]$Width = 480,
    [int]$WinW = 1100, [int]$WinH = 900   # Word window size in pixels
)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
if (-not [IO.Path]::IsPathRooted($Out)) { $Out = [string](Join-Path (Get-Location) $Out) }
$docm = [string](Join-Path $env:TEMP 'ros2word_gif.docm')       # a copy outside OneDrive
Copy-Item (Join-Path $root 'ROS2Word.docm') $docm -Force
$frames = Join-Path $env:TEMP 'ros2word_frames'
Remove-Item $frames -Recurse -Force -ErrorAction SilentlyContinue
New-Item -ItemType Directory $frames | Out-Null

Add-Type -AssemblyName System.Drawing
Add-Type @"
using System; using System.Runtime.InteropServices;
public class Cap {
  [StructLayout(LayoutKind.Sequential)] public struct R { public int L, T, Rt, B; }
  [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out R r);
  [DllImport("user32.dll")] public static extern bool PrintWindow(IntPtr h, IntPtr hdc, uint flags);
  [DllImport("user32.dll")] public static extern bool MoveWindow(IntPtr h, int x, int y, int w, int hh, bool repaint);
  [DllImport("user32.dll")] public static extern IntPtr FindWindow(string cls, string title);
}
"@

$wd = New-Object -ComObject Word.Application
$wd.DisplayAlerts = 0
$wd.Visible = $true
$doc = $null
try {
    $doc = $wd.Documents.Open($docm)
    [void]$wd.Run('ClearAll')
    $win = $wd.ActiveWindow
    $wd.WindowState = 0                                            # wdWindowStateNormal
    $win.View.Type = 3                                             # wdPrintView
    $win.DisplayRulers = $false
    $win.View.ShowAll = $false                                     # no paragraph / end-of-cell marks
    $win.View.ShowParagraphs = $false
    $win.DisplayVerticalScrollBar = $false
    $wd.ShowWindowsInTaskbar = $true
    try { $wd.CommandBars.ExecuteMso('HideRibbon') } catch {}
    $h = [IntPtr]$win.Hwnd
    if ($h -eq [IntPtr]::Zero) { $h = [Cap]::FindWindow('OpusApp', $null) }
    [void][Cap]::MoveWindow($h, 40, 40, $WinW, $WinH, $true)

    $tb = $null
    foreach ($t in $doc.Tables) { if ($t.Title -eq 'layout') { $tb = $t } }
    $tb.Range.Select(); $wd.Selection.Collapse(1)
    $win.ScrollIntoView($tb.Range, $true)
    $doc.Range(0, 0).Select()                                      # keep the cursor out of the grid
    Start-Sleep -Milliseconds 800

    # Where the layout table is, in pixels from the window's top-left
    $l = 0; $tp = 0; $w = 0; $hh = 0
    $win.GetPoint([ref]$l, [ref]$tp, [ref]$w, [ref]$hh, $tb.Range)
    $wr = New-Object Cap+R; [void][Cap]::GetWindowRect($h, [ref]$wr)
    $crop = @{ X = ($l - $wr.L - 4); Y = ($tp - $wr.T - 4); W = (($w + 8) -band -2); H = (($hh + 8) -band -2) }
    $gl = 0; $gt = 0; $gw = 0; $gh = 0
    $win.GetPoint([ref]$gl, [ref]$gt, [ref]$gw, [ref]$gh, $tb.Cell(1, 1).Range)
    $grid = @{ X = ($gl - $l + 4); Y = ($gt - $tp + 4); W = ($gw -band -2); H = ($gh -band -2) }
    Write-Host "crop: $($crop.X),$($crop.Y) $($crop.W)x$($crop.H)   grid in crop: $($grid.X),$($grid.Y) $($grid.W)x$($grid.H)"

    [void]$wd.Run('StartListen')
    $p = "$PSScriptRoot\$Sender" -replace '\\', '/'
    $p = '/mnt/' + $p.Substring(0, 1).ToLower() + $p.Substring(2)
    $py = Start-Process 'wsl.exe' -ArgumentList @('-d', 'Ubuntu', '--', 'bash', "`"$p`"", "$SenderSeconds", "$AngularZ") -PassThru -NoNewWindow `
        -RedirectStandardOutput (Join-Path $env:TEMP 'ros2word_sender.txt') -RedirectStandardError (Join-Path $env:TEMP 'ros2word_sender_err.txt')

    $n = 0; $period = 1000.0 / $Fps
    $sw = [Diagnostics.Stopwatch]::StartNew()
    while ($sw.ElapsedMilliseconds -lt $Seconds * 1000) {
        $r = New-Object Cap+R; [void][Cap]::GetWindowRect($h, [ref]$r)
        $bmp = New-Object Drawing.Bitmap(($r.Rt - $r.L), ($r.B - $r.T))
        $g = [Drawing.Graphics]::FromImage($bmp); $hdc = $g.GetHdc()
        [void][Cap]::PrintWindow($h, $hdc, 2)                      # PW_RENDERFULLCONTENT: works even if covered
        $g.ReleaseHdc($hdc); $g.Dispose()
        $bmp.Save((Join-Path $frames ('f{0:d5}.png' -f $n)), [Drawing.Imaging.ImageFormat]::Png); $bmp.Dispose()
        $n++
        $wait = [int](($n * $period) - $sw.ElapsedMilliseconds)
        if ($wait -gt 0) { Start-Sleep -Milliseconds $wait }
    }
    Write-Host "frames: $n"
    $py.WaitForExit()
    Get-Content (Join-Path $env:TEMP 'ros2word_sender.txt') | Select-Object -Last 2 | ForEach-Object { Write-Host "  sender> $_" }
    for ($k = 0; $k -lt 10; $k++) {                                # COM can be refused while the timer runs
        try { [void]$wd.Run('StopListen'); break } catch { Start-Sleep -Milliseconds 300 }
    }
    $doc.Close(0); $doc = $null
}
finally {
    if ($doc) { $doc.Close(0) }
    $wd.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($wd)
}

$ErrorActionPreference = 'Continue'          # ffmpeg writes its log to stderr
$rate = $Fps * $Speed
$pattern = Join-Path $frames 'f%05d.png'
$cropF = "crop=$($crop.W):$($crop.H):$($crop.X):$($crop.Y)"

# Skip the quiet start (ROS 2 in WSL takes a while to start and find Word): the first time the grid changes,
# minus one second.
$fd = & ffmpeg -hide_banner -framerate $Fps -i $pattern -vf "$cropF,crop=$($grid.W):$($grid.H):$($grid.X):$($grid.Y),freezedetect=n=0.0005:d=0.5" -f null - 2>&1 |
    Select-String 'freeze_end: ([\d.]+)' | Select-Object -First 1
$start = 0
if ($fd) { $start = [math]::Max(0, [int](([double]$fd.Matches[0].Groups[1].Value - 1) * $Fps)) }
Write-Host "first movement at frame $start"

# Only the manuscript paper (the right-hand cell shows Word's paragraph marks on some setups).
# Window.GetPoint can be off by ~20 px from what PrintWindow draws, so find the grid's gray border in the
# last frame instead: the first gray pixel going right / down from a point inside the paper.
$bmp = New-Object Drawing.Bitmap((Join-Path $frames ('f{0:d5}.png' -f ($n - 1))))
function Test-Gray($c) { [math]::Abs($c.R - $c.G) -lt 8 -and [math]::Abs($c.G - $c.B) -lt 8 -and $c.R -gt 120 -and $c.R -lt 200 }
$cx = $crop.X + $grid.X + [int]($grid.W * 0.2); $cy = $crop.Y + $grid.Y + [int]($grid.H * 0.9)   # bottom-left: no trail there
$x0 = $cx; while ($x0 -gt 0 -and -not (Test-Gray $bmp.GetPixel($x0, $cy))) { $x0-- }
$x1 = $cx; while ($x1 -lt $bmp.Width - 1 -and -not (Test-Gray $bmp.GetPixel($x1, $cy))) { $x1++ }
$y0 = $cy; while ($y0 -gt 0 -and -not (Test-Gray $bmp.GetPixel($cx, $y0))) { $y0-- }
$y1 = $cy; while ($y1 -lt $bmp.Height - 1 -and -not (Test-Gray $bmp.GetPixel($cx, $y1))) { $y1++ }
$bmp.Dispose()
$gridF = "crop=$($x1 - $x0 + 1):$($y1 - $y0 + 1):$($x0):$($y0)"
Write-Host "grid box in frame: $gridF"
$vf = "$gridF,scale=${Width}:-1:flags=lanczos,split[a][b];[a]palettegen=stats_mode=diff[p];[b][p]paletteuse=dither=bayer:bayer_scale=4"
& ffmpeg -y -loglevel error -framerate $rate -start_number $start -i $pattern -vf $vf -loop 0 $Out
Copy-Item (Join-Path $frames ('f{0:d5}.png' -f ($n - 1))) (Join-Path $env:TEMP 'ros2word_lastframe.png') -Force
Write-Host "gif: $Out  ($([math]::Round((Get-Item $Out).Length / 1KB)) KB)"
