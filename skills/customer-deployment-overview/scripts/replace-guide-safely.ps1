<#
.SYNOPSIS
  Fail-closed replacement of the live guide by a validated new file, with a backup.

.DESCRIPTION
  Run ONLY after the user has explicitly confirmed that the guide is closed in Word and nobody else is editing or coauthoring it
  (pass -ConfirmedClosed to record that confirmation). The script aborts, without writing, when:
    - -ConfirmedClosed is missing;
    - the target's SHA-256 differs from -ExpectedHash (the hash of the snapshot that was reviewed and edited);
    - a Word owner/lock file exists for the target or the file cannot be opened exclusively.
  It copies the new file next to the target (same volume), verifies its hash, backs up the current target to -BackupPath
  (outside the guide folder), swaps with [IO.File]::Replace and verifies the final hash. Prints a JSON summary.
#>
param(
  [Parameter(Mandatory = $true)][string]$Target,
  [Parameter(Mandatory = $true)][string]$NewFile,
  [Parameter(Mandatory = $true)][string]$ExpectedHash,
  [Parameter(Mandatory = $true)][string]$BackupPath,
  [switch]$ConfirmedClosed
)
$ErrorActionPreference = 'Stop'
Import-Module -Name (Join-Path $PSHOME 'Modules\Microsoft.PowerShell.Utility\Microsoft.PowerShell.Utility.psd1') -ErrorAction Stop
if (-not $ConfirmedClosed) { throw 'Refusing to write: the user has not confirmed that the guide is closed and not coauthored (-ConfirmedClosed).' }
$Target = [IO.Path]::GetFullPath($Target); $NewFile = [IO.Path]::GetFullPath($NewFile); $BackupPath = [IO.Path]::GetFullPath($BackupPath)
if (-not (Test-Path -LiteralPath $Target)) { throw "Target not found: $Target" }
if (-not (Test-Path -LiteralPath $NewFile)) { throw "New file not found: $NewFile" }
if ($ExpectedHash.Length -ne 64) { throw 'ExpectedHash must be a 64-character SHA-256.' }
$dir = [IO.Path]::GetDirectoryName($Target).TrimEnd([IO.Path]::DirectorySeparatorChar, [IO.Path]::AltDirectorySeparatorChar)
$backupDir = [IO.Path]::GetDirectoryName($BackupPath).TrimEnd([IO.Path]::DirectorySeparatorChar, [IO.Path]::AltDirectorySeparatorChar)
$guidePrefix = $dir + [IO.Path]::DirectorySeparatorChar
if ([string]::Equals($backupDir, $dir, [StringComparison]::OrdinalIgnoreCase) -or
    $backupDir.StartsWith($guidePrefix, [StringComparison]::OrdinalIgnoreCase)) {
  throw 'BackupPath must be outside the guide directory.'
}
if (Test-Path -LiteralPath $BackupPath) { throw 'BackupPath already exists; choose a new path without overwriting existing files.' }
$cur = (Get-FileHash -LiteralPath $Target -Algorithm SHA256).Hash
if ($cur -ne $ExpectedHash.ToUpperInvariant()) { throw "Target changed since it was reviewed (current $cur, reviewed $ExpectedHash). Re-read and re-hash it." }
$name = Split-Path $Target -Leaf
$owner = Join-Path $dir ('~$' + $name.Substring([Math]::Min(2, $name.Length)))
if (Test-Path -LiteralPath $owner) { throw "Word owner file exists ($owner): the document is open. Do not delete it." }
try { $fs = [IO.File]::Open($Target, 'Open', 'ReadWrite', 'None'); $fs.Close() } catch { throw "Target is locked: $($_.Exception.Message)" }
$stage = Join-Path $dir ('.guide_stage_' + [guid]::NewGuid().ToString('N') + '.docx')
$newHash = (Get-FileHash -LiteralPath $NewFile -Algorithm SHA256).Hash
$createdStage = $false
try {
  [IO.File]::Copy($NewFile, $stage, $false)
  $createdStage = $true
  if ((Get-FileHash -LiteralPath $stage -Algorithm SHA256).Hash -ne $newHash) { throw 'Staged copy hash mismatch.' }
  New-Item -ItemType Directory -Force -Path (Split-Path $BackupPath) | Out-Null
  [IO.File]::Copy($Target, $BackupPath, $false)
  if ((Get-FileHash -LiteralPath $BackupPath -Algorithm SHA256).Hash -ne $cur) { throw 'Backup hash mismatch.' }
  if ((Get-FileHash -LiteralPath $Target -Algorithm SHA256).Hash -ne $cur) { throw 'Target changed before replacement; preserve the backup and review the document again.' }
  [IO.File]::Replace($stage, $Target, [NullString]::Value)
} finally {
  if ($createdStage -and (Test-Path -LiteralPath $stage)) { Remove-Item -LiteralPath $stage -Force -ErrorAction SilentlyContinue }
}
$final = (Get-FileHash -LiteralPath $Target -Algorithm SHA256).Hash
if ($final -ne $newHash) { throw "Final hash mismatch after replace (expected $newHash, got $final). Restore from $BackupPath." }
[pscustomobject]@{ target = $Target; replaced = $true; previousHash = $cur; newHash = $final; backup = $BackupPath } | ConvertTo-Json
