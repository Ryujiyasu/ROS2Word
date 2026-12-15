# Build ROS2Word.docm from src/*.bas (UTF-8) via Word COM.
# Requires: Word > Trust Center > "Trust access to the VBA project object model".
# Note: keep this file ASCII-only (Windows PowerShell 5.1 reads BOM-less scripts as ANSI).
param([string]$Out = (Join-Path $PSScriptRoot 'ROS2Word.docm'), [switch]$Show)
$ErrorActionPreference = 'Stop'

$files = @(Get-ChildItem (Join-Path $PSScriptRoot 'src') -Filter *.bas | ForEach-Object { $_.FullName })

$tmp  = Join-Path $env:TEMP 'ros2word_build'
New-Item -ItemType Directory -Force $tmp | Out-Null
$sjis = [Text.Encoding]::GetEncoding(932)
$utf8 = New-Object Text.UTF8Encoding($false)

# The built file is published: blank Author / Last modified by, which Word fills in from the account.
function Clear-Author([string]$path) {
    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [IO.Compression.ZipFile]::Open($path, 'Update')
    try {
        $e = $zip.GetEntry('docProps/core.xml')
        $r = New-Object IO.StreamReader($e.Open()); $xml = $r.ReadToEnd(); $r.Close()
        $xml = $xml -replace '<dc:creator>[^<]*</dc:creator>', '<dc:creator></dc:creator>' `
                    -replace '<cp:lastModifiedBy>[^<]*</cp:lastModifiedBy>', '<cp:lastModifiedBy></cp:lastModifiedBy>'
        $e.Delete()
        $w = New-Object IO.StreamWriter($zip.CreateEntry('docProps/core.xml').Open(), $utf8); $w.Write($xml); $w.Close()
    } finally { $zip.Dispose() }
}

# VBE imports .bas as ANSI (cp932 on Japanese Windows): convert, and refuse lossy chars.
$modules = @()
foreach ($f in $files) {
    $text = [IO.File]::ReadAllText($f, $utf8) -replace "`r?`n", "`r`n"
    $bytes = $sjis.GetBytes($text)
    if ($sjis.GetString($bytes) -ne $text) { throw "$(Split-Path $f -Leaf): contains characters not representable in cp932" }
    $dst = Join-Path $tmp (Split-Path $f -Leaf)
    [IO.File]::WriteAllBytes($dst, $bytes)
    $modules += $dst
}

Write-Host 'starting Word'
$wd = New-Object -ComObject Word.Application
$wd.Visible = [bool]$Show      # -Show: watch it (a VBA compile error shows up as a dialog)
$wd.DisplayAlerts = 0          # wdAlertsNone
$doc = $null
try {
    $doc = $wd.Documents.Add()
    Write-Host 'importing modules'
    foreach ($m in $modules) { [void]$doc.VBProject.VBComponents.Import($m) }


    Write-Host 'running SetupDocument'
    [void]$wd.Run('SetupDocument')
    Write-Host 'saving'
    $staged = Join-Path $tmp 'ROS2Word.docm'
    if (Test-Path $staged) { Remove-Item $staged -Force }
    # [string]: Join-Path returns a PSObject-wrapped string; Word's SaveAs2 (VARIANT ByRef) hangs forever on it
    $doc.SaveAs2([string]$staged, 13)  # wdFormatXMLDocumentMacroEnabled
    $doc.Close(0)
    $doc = $null
    Clear-Author $staged
    Copy-Item $staged $Out -Force
    Write-Host "built: $Out"
}
finally {
    if ($doc) { $doc.Close(0) }
    $wd.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($wd)
}

