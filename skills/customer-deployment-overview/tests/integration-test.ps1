param([Parameter(Mandatory = $true)][string] $TempRoot)

$ErrorActionPreference = 'Stop'
if (-not [System.IO.Directory]::Exists($TempRoot)) { throw 'The temporary parent directory must exist.' }
$testDir = [System.IO.Path]::Combine($TempRoot, ('deployment-overview-test-' + [guid]::NewGuid().ToString('N')))
[void][System.IO.Directory]::CreateDirectory($testDir)
$script = [System.IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..\scripts\deployment-overview.ps1'))
$target = Join-Path $testDir 'test.docx'
$inputFile = Join-Path $testDir 'entry.json'

function Write-Entry($entry) {
    $json = $entry | ConvertTo-Json -Depth 10
    [System.IO.File]::WriteAllText($inputFile, $json, (New-Object System.Text.UTF8Encoding($false)))
}

function Make-Entry([string] $customer, [string] $key, [string] $id, [string] $text) {
    return @{
        customer = $customer; customer_key = $key; entry_id = $id; researched_on = '2026-11-19'
        sections = @(@{ heading = 'Verified test finding'; paragraphs = @($text) })
        sources = @('Test source, observed 2026-11-19.')
    }
}

function Get-Text {
    $word = New-Object -ComObject Word.Application
    $doc = $null
    try {
        $word.Visible = $false
        $doc = $word.Documents.Open($target, $false, $true)
        $word.ActiveWindow.View.ShowHiddenText = $true
        return [string]$doc.Content.Text
    }
    finally {
        if ($null -ne $doc) { $doc.Close(0) }
        $word.Quit()
    }
}

function Assert-Contains([string] $text, [string] $part) {
    if (-not $text.Contains($part)) { throw "Expected text missing: $part" }
}

try {
    & $script -Action Initialize -DocumentPath $target
    Write-Entry @{
        customer = 'Alpha'; customer_key = 'alpha'; entry_id = 'alpha-first'; researched_on = '2026-11-19'
        overview = @{ paragraphs = @('Alpha overview before subsections.') }
        sections = @(@{ heading = 'Verified test finding'; paragraphs = @('Alpha first finding.') })
        sources = @('Test source, observed 2026-11-19.')
    }
    & $script -Action Append -DocumentPath $target -InputPath $inputFile

    # Simulate user-authored content in the document and inside Alpha's section.
    $word = New-Object -ComObject Word.Application
    $doc = $null
    try {
        $word.Visible = $false
        $doc = $word.Documents.Open($target, $false, $false)
        $word.ActiveWindow.View.ShowHiddenText = $true
        $start = $doc.Range(0, 0)
        $start.InsertBefore("Manual cover note`r")
        $range = $doc.Content.Duplicate
        $find = $range.Find
        $find.Text = 'Alpha first finding.'
        $find.Wrap = 0
        if (-not $find.Execute()) { throw 'Test could not find the Alpha section.' }
        $range.InsertBefore("Manual Alpha note`r")
        $doc.Save()
    }
    finally {
        if ($null -ne $doc) { $doc.Close(0) }
        $word.Quit()
    }

    Write-Entry (Make-Entry 'Beta' 'beta' 'beta-first' 'Beta finding.')
    & $script -Action Append -DocumentPath $target -InputPath $inputFile
    Write-Entry @{
        customer = 'Beta'; customer_key = 'beta'; entry_id = 'beta-overview'; researched_on = '2026-11-19'
        overview = @{ paragraphs = @('Beta overview before subsections.') }
        sources = @('Test source, observed 2026-11-19.')
    }
    & $script -Action Append -DocumentPath $target -InputPath $inputFile
    Write-Entry (Make-Entry 'Alpha' 'alpha' 'alpha-second' 'Alpha newer finding.')
    & $script -Action Append -DocumentPath $target -InputPath $inputFile

    $text = Get-Text
    foreach ($expected in @('Manual cover note', 'Manual Alpha note', 'Alpha overview before subsections.', 'Alpha first finding.', 'Alpha newer finding.', 'Beta overview before subsections.', 'Beta finding.', '[[END-CUSTOMER:alpha]]', '[[END-CUSTOMER:beta]]')) {
        Assert-Contains $text $expected
    }
    if ($text.IndexOf('Alpha newer finding.') -gt $text.IndexOf("`rBeta`r")) {
        throw 'An update for Alpha was inserted after the next customer.'
    }
    $alphaStart = $text.IndexOf("`rAlpha`r")
    $betaStart = $text.IndexOf("`rBeta`r")
    if ($alphaStart -lt 0 -or $betaStart -le $alphaStart) { throw 'Customer headings are missing or out of order.' }
    $alpha = $text.Substring($alphaStart, $betaStart - $alphaStart)
    $beta = $text.Substring($betaStart)
    if ($alpha.IndexOf('Alpha overview before subsections.') -gt $alpha.IndexOf('Verified test finding') -or
        $beta.IndexOf('Beta overview before subsections.') -gt $beta.IndexOf('Verified test finding')) {
        throw 'A customer overview was inserted after a subsection.'
    }
    if ([regex]::Matches($alpha, [regex]::Escape('Verified test finding')).Count -ne 1) {
        throw 'An existing customer subsection was duplicated.'
    }
    if ($text.Contains('Research update -') -or $text.Contains('Test source, observed')) {
        throw 'Research-history text or an internal source was included in the operational guide.'
    }

    Write-Entry @{
        customer = 'Alpha'; customer_key = 'alpha'; entry_id = 'alpha-replace'; researched_on = '2026-11-19'
        overview = @{ replacements = @(@{ old = 'Alpha overview before subsections.'; new = 'Alpha corrected overview.' }) }
        sections = @(@{ heading = 'Verified test finding'; replacements = @(@{ old = 'Alpha first finding.'; new = 'Alpha corrected finding.' }) })
        sources = @('Internal test source.')
    }
    & $script -Action Append -DocumentPath $target -InputPath $inputFile
    $text = Get-Text
    foreach ($expected in @('Manual cover note', 'Manual Alpha note', 'Alpha corrected overview.', 'Alpha corrected finding.', 'Alpha newer finding.', 'Beta finding.')) {
        Assert-Contains $text $expected
    }
    if ($text.Contains('Alpha first finding.')) { throw 'The obsolete paragraph was not replaced.' }

    $before = (Get-FileHash -LiteralPath $target -Algorithm SHA256).Hash
    $failed = $false
    try { & $script -Action Append -DocumentPath $target -InputPath $inputFile } catch { $failed = $true }
    if (-not $failed -or (Get-FileHash -LiteralPath $target -Algorithm SHA256).Hash -ne $before) {
        throw 'Duplicate entry did not fail without changing the document.'
    }

    Write-Entry @{
        customer = 'Alpha'; customer_key = 'alpha'; entry_id = 'alpha-duplicate-overview'; researched_on = '2026-11-19'
        overview = @{ paragraphs = @('Must not add another overview.') }
        sources = @('Internal test source.')
    }
    $failed = $false
    try { & $script -Action Append -DocumentPath $target -InputPath $inputFile } catch { $failed = $true }
    if (-not $failed -or (Get-FileHash -LiteralPath $target -Algorithm SHA256).Hash -ne $before) {
        throw 'A duplicate overview did not fail without changing the document.'
    }

    Write-Entry @{
        customer = 'Alpha'; customer_key = 'alpha'; entry_id = 'alpha-stale-replace'; researched_on = '2026-11-19'
        sections = @(@{ heading = 'Verified test finding'; replacements = @(@{ old = 'Alpha first finding.'; new = 'Must not be inserted.' }) })
        sources = @('Internal test source.')
    }
    $failed = $false
    try { & $script -Action Append -DocumentPath $target -InputPath $inputFile } catch { $failed = $true }
    if (-not $failed -or (Get-FileHash -LiteralPath $target -Algorithm SHA256).Hash -ne $before) {
        throw 'A stale expected paragraph did not fail without changing the document.'
    }

    Write-Entry (Make-Entry 'Wrong Name' 'alpha' 'wrong-name-update' 'Must not be inserted.')
    $failed = $false
    try { & $script -Action Append -DocumentPath $target -InputPath $inputFile } catch { $failed = $true }
    if (-not $failed -or (Get-FileHash -LiteralPath $target -Algorithm SHA256).Hash -ne $before) {
        throw 'A customer name/key mismatch did not fail without changing the document.'
    }

    $failed = $false
    try { & $script -Action Initialize -DocumentPath $target } catch { $failed = $true }
    if (-not $failed -or (Get-FileHash -LiteralPath $target -Algorithm SHA256).Hash -ne $before) {
        throw 'Initialize did not refuse to overwrite the existing document.'
    }

    Write-Entry (Make-Entry 'Alpha' 'alpha' 'alpha-lock-test' 'Must not be inserted.')
    $ownerFile = Join-Path $testDir '~$st.docx'
    [System.IO.File]::WriteAllText($ownerFile, 'Word owner file')
    try {
        $failed = $false
        try { & $script -Action Append -DocumentPath $target -InputPath $inputFile } catch {
            if ($_.Exception.Message -notmatch 'owner file') { throw }
            $failed = $true
        }
        if (-not $failed -or (Get-FileHash -LiteralPath $target -Algorithm SHA256).Hash -ne $before) {
            throw 'A Word owner file did not prevent the update without changing the document.'
        }
    }
    finally {
        [System.IO.File]::Delete($ownerFile)
    }

    $lock = [System.IO.File]::Open($target, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::Read)
    try {
        $failed = $false
        try { & $script -Action Append -DocumentPath $target -InputPath $inputFile } catch {
            if ($_.Exception.Message -notmatch 'locked or unavailable') { throw }
            $failed = $true
        }
        if (-not $failed -or (Get-FileHash -LiteralPath $target -Algorithm SHA256).Hash -ne $before) {
            throw 'A locked document did not prevent the update without changing the document.'
        }
    }
    finally {
        $lock.Dispose()
    }

    # A deleted customer anchor must not silently create a duplicate customer section.
    $badTarget = Join-Path $testDir 'missing-marker.docx'
    [System.IO.File]::Copy($target, $badTarget)
    $word = New-Object -ComObject Word.Application
    $doc = $null
    try {
        $word.Visible = $false
        $doc = $word.Documents.Open($badTarget, $false, $false)
        $word.ActiveWindow.View.ShowHiddenText = $true
        $range = $doc.Content.Duplicate
        $find = $range.Find
        $find.Text = '[[END-CUSTOMER:alpha]]'
        $find.Wrap = 0
        if (-not $find.Execute()) { throw 'Test could not find the Alpha marker.' }
        $range.Text = ''
        $doc.Save()
    }
    finally {
        if ($null -ne $doc) { $doc.Close(0) }
        $word.Quit()
    }
    Write-Entry (Make-Entry 'Alpha' 'alpha' 'alpha-third' 'Must not be inserted.')
    $badHash = (Get-FileHash -LiteralPath $badTarget -Algorithm SHA256).Hash
    $failed = $false
    try { & $script -Action Append -DocumentPath $badTarget -InputPath $inputFile } catch { $failed = $true }
    if (-not $failed -or (Get-FileHash -LiteralPath $badTarget -Algorithm SHA256).Hash -ne $badHash) {
        throw 'A missing customer marker did not fail without changing the document.'
    }

    'PASS: customer overviews and subsection placement; overview and section replacements; duplicate and stale-input protection; preservation of manual edits; hidden sources; missing marker and name/key rejection; overwrite and lock protection.'
}
finally {
    if ([System.IO.Directory]::Exists($testDir)) { [System.IO.Directory]::Delete($testDir, $true) }
}
