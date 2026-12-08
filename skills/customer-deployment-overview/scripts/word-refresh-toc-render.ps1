<#
.SYNOPSIS
  Updates the table of contents of a COPY of the guide with Word, saves the result and (optionally) renders every page to a JPEG for visual QA.

.DESCRIPTION
  Never pass the live guide as -InDoc: pass a copy in a temporary directory. The script uses a hidden Word automation instance
  (macros disabled, alerts off), updates all tables of contents, saves to a new -OutDoc, writes a new heading/page log and
  optionally renders pages. It never force-terminates Word processes and leaves an instance running if ownership is uncertain.
#>
param(
  [Parameter(Mandatory = $true)][string]$InDoc,
  [Parameter(Mandatory = $true)][string]$OutDoc,
  [string]$PageDir,
  [string]$Log = (Join-Path $env:TEMP ('word-refresh-' + [guid]::NewGuid().ToString('N') + '.log')),
  [int]$PageWidth = 1000
)
$ErrorActionPreference = 'Stop'
Import-Module -Name (Join-Path $PSHOME 'Modules\Microsoft.PowerShell.Utility\Microsoft.PowerShell.Utility.psd1') -ErrorAction Stop
$OutDoc = [IO.Path]::GetFullPath($OutDoc)
$Log = [IO.Path]::GetFullPath($Log)
if ((Resolve-Path -LiteralPath $InDoc).Path -eq $OutDoc) { throw 'InDoc and OutDoc must differ.' }
if ($Log -eq $OutDoc) { throw 'Log and OutDoc must differ.' }
if (Test-Path -LiteralPath $OutDoc) { throw 'OutDoc already exists; choose a new output file.' }
if (Test-Path -LiteralPath $Log) { throw 'Log already exists; choose a new log file.' }
if ($PageDir -and (Test-Path -LiteralPath $PageDir) -and @(Get-ChildItem -LiteralPath $PageDir -Force).Count -gt 0) {
  throw 'PageDir is not empty; choose a new or empty directory.'
}
$before = @([System.Diagnostics.Process]::GetProcessesByName('WINWORD') | ForEach-Object { $_.Id })
if ($before.Count -gt 0) { throw 'Word is already running. Save and close all Word sessions before using this helper; no processes were stopped.' }
$w = $null; $d = $null; $mine = @()
function Log([string]$m) { $m | Out-File -FilePath $Log -Append -Encoding utf8 }
$logStream = [IO.File]::Open($Log, [IO.FileMode]::CreateNew, [IO.FileAccess]::Write, [IO.FileShare]::Read)
$logStream.Dispose()
'start ' + (Get-Date -Format s) | Out-File -FilePath $Log -Append -Encoding utf8
try {
  $w = New-Object -ComObject Word.Application
  $w.Visible = $false
  $w.DisplayAlerts = 0
  try { $w.AutomationSecurity = 3 } catch {}
  $mine = @([System.Diagnostics.Process]::GetProcessesByName('WINWORD') | ForEach-Object { $_.Id } | Where-Object { $before -notcontains $_ })
  Log ('own WINWORD pid(s): ' + ($mine -join ','))
  $d = $w.Documents.Open((Resolve-Path -LiteralPath $InDoc).Path, $false, $false, $false)
  $d.Repaginate()
  foreach ($t in @($d.TablesOfContents)) { $t.Update() }
  $d.Repaginate()
  Log ('pages: ' + $d.ComputeStatistics(2) + '; tables: ' + $d.Tables.Count + '; TOCs: ' + $d.TablesOfContents.Count)
  $n = $d.Paragraphs.Count
  for ($i = 1; $i -le $n; $i++) {
    $p = $d.Paragraphs.Item($i)
    $sn = $p.Style.NameLocal
    if ($sn -like 'Heading*' -or $sn -like 'TOC*') {
      $t = $p.Range.Text; if ($t.Length -gt 80) { $t = $t.Substring(0, 80) }
      Log (('{0} | {1} | list=''{2}'' | page {3} | {4}' -f $i, $sn, $p.Range.ListFormat.ListString, $p.Range.Information(3), ($t -replace '[\r\n\a]', ' ')))
    }
  }
  $d.SaveAs2([IO.Path]::GetFullPath($OutDoc), 16)
  Log 'saved'
  if ($PageDir) {
    New-Item -ItemType Directory -Force -Path $PageDir | Out-Null
    Add-Type -AssemblyName System.Drawing
    $enc = [System.Drawing.Imaging.ImageCodecInfo]::GetImageEncoders() | Where-Object { $_.MimeType -eq 'image/jpeg' }
    $win = $d.ActiveWindow; $win.View.Type = 3
    $pages = $win.Panes.Item(1).Pages
    for ($k = 1; $k -le $pages.Count; $k++) {
      $emf = Join-Path $PageDir ('p{0:D2}.emf' -f $k)
      $emfStream = [IO.File]::Open($emf, [IO.FileMode]::CreateNew, [IO.FileAccess]::Write, [IO.FileShare]::None)
      try {
        $bytes = $pages.Item($k).EnhMetaFileBits
        $emfStream.Write($bytes, 0, $bytes.Length)
      } finally { $emfStream.Dispose() }
      try {
        $img = [System.Drawing.Image]::FromFile($emf)
        $h = [int]($img.Height * $PageWidth / $img.Width)
        $bmp = New-Object System.Drawing.Bitmap($PageWidth, $h)
        $g = [System.Drawing.Graphics]::FromImage($bmp)
        $g.Clear([System.Drawing.Color]::White)
        $g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
        $g.DrawImage($img, 0, 0, $PageWidth, $h)
        $ep = New-Object System.Drawing.Imaging.EncoderParameters(1)
        $ep.Param[0] = New-Object System.Drawing.Imaging.EncoderParameter([System.Drawing.Imaging.Encoder]::Quality, 85L)
        $imagePath = Join-Path $PageDir ('p{0:D2}.jpg' -f $k)
        $imageStream = [IO.File]::Open($imagePath, [IO.FileMode]::CreateNew, [IO.FileAccess]::Write, [IO.FileShare]::None)
        try { $bmp.Save($imageStream, $enc, $ep) } finally { $imageStream.Dispose() }
        $g.Dispose(); $bmp.Dispose(); $img.Dispose()
      } catch { Log ('render error page ' + $k + ': ' + $_.Exception.Message) }
      Remove-Item -LiteralPath $emf -Force -ErrorAction SilentlyContinue
    }
    Log ('rendered pages to ' + $PageDir)
  }
} catch {
  Log ('ERROR: ' + $_.Exception.Message)
  throw
} finally {
  if ($d) { try { $d.Close($false) } catch {} }
  if ($w) {
    try {
      $now = @([System.Diagnostics.Process]::GetProcessesByName('WINWORD') | ForEach-Object { $_.Id })
      if ($before.Count -eq 0 -and $mine.Count -eq 1 -and $now.Count -eq 1 -and $now[0] -eq $mine[0] -and $w.Documents.Count -eq 0) {
        $w.Quit($false)
      } else {
        Log 'Word isolation is uncertain or other documents are open; no application or process was closed.'
      }
    } catch { Log ('Word cleanup skipped: ' + $_.Exception.Message) }
    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($w) } catch {}
  }
  Log 'done'
}
