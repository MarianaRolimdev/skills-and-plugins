param(
    [Parameter(Mandatory = $true)][string] $TempRoot,
    [string] $SampleDocument,
    [switch] $SmokeOnly
)

$ErrorActionPreference = 'Stop'
if (-not [System.IO.Directory]::Exists($TempRoot)) { throw 'The temporary parent directory must exist.' }
if (-not [string]::IsNullOrWhiteSpace($SampleDocument) -and -not [System.IO.File]::Exists($SampleDocument)) { throw 'The sample document must exist.' }
$root = [System.IO.Path]::Combine($TempRoot, ('deployment-merge-test-' + [guid]::NewGuid().ToString('N')))
[void][System.IO.Directory]::CreateDirectory($root)
$target = Join-Path $root 'guide.docx'
$inputFile = Join-Path $root 'input.json'
$script = [System.IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..\scripts\merge-customer-guide.ps1'))
$originalHash = $null
if (-not [string]::IsNullOrWhiteSpace($SampleDocument)) {
    $originalHash = (Get-FileHash -LiteralPath $SampleDocument -Algorithm SHA256).Hash
    [System.IO.File]::Copy($SampleDocument, $target)
}
else {
    $initializer = [System.IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..\scripts\deployment-overview.ps1'))
    & $initializer -Action Initialize -DocumentPath $target
    $existing = @{
        customer = 'Existing Customer'; customer_key = 'existing-customer'; entry_id = 'existing-first'; researched_on = '2026-11-20'
        overview = @{ paragraphs = @('Existing customer content must be preserved.') }
        sections = @(@{ heading = 'Existing section'; paragraphs = @('Existing manual deployment information.') })
        sources = @('Internal test source.')
    }
    [System.IO.File]::WriteAllText($inputFile, ($existing | ConvertTo-Json -Depth 15), (New-Object System.Text.UTF8Encoding($false)))
    & $initializer -Action Append -DocumentPath $target -InputPath $inputFile
    $seedWord = New-Object -ComObject Word.Application
    $seedDoc = $null
    try {
        $seedWord.Visible = $false
        $seedWord.DisplayAlerts = 0
        $seedDoc = $seedWord.Documents.Open($target, $false, $false)
        [void]$seedDoc.TablesOfContents.Add($seedDoc.Range(0, 0))
        $seedDoc.Save()
    }
    finally { if ($null -ne $seedDoc) { $seedDoc.Close(0) }; $seedWord.Quit() }
}

function Write-Input($data) {
    $data.document_sha256 = (Get-FileHash -LiteralPath $target -Algorithm SHA256).Hash
    $json = $data | ConvertTo-Json -Depth 20
    [System.IO.File]::WriteAllText($inputFile, $json, (New-Object System.Text.UTF8Encoding($false)))
}

function Read-Snapshot {
    $word = New-Object -ComObject Word.Application
    $doc = $null
    try {
        $word.Visible = $false
        $word.DisplayAlerts = 0
        $word.AutomationSecurity = 3
        $doc = $word.Documents.Open($target, $false, $true)
        return @{ Text = [string]$doc.Content.Text; Tables = [int]$doc.Tables.Count; Toc = [int]$doc.TablesOfContents.Count }
    }
    finally { if ($null -ne $doc) { $doc.Close(0) }; $word.Quit() }
}

function Expect-Failure([string] $pattern) {
    $before = (Get-FileHash -LiteralPath $target -Algorithm SHA256).Hash
    $failed = $false
    try { & $script -DocumentPath $target -InputPath $inputFile }
    catch {
        if ($_.Exception.Message -notmatch $pattern) { throw }
        $failed = $true
    }
    if (-not $failed -or (Get-FileHash -LiteralPath $target -Algorithm SHA256).Hash -ne $before) {
        throw 'Expected failure changed the target or did not occur.'
    }
}

try {
    $snapshot = Read-Snapshot
    if ([string]::IsNullOrWhiteSpace($snapshot.Text)) { throw 'The sample document is empty.' }
    if ($snapshot.Text -match '(?i)Automation Fixture Customer') { throw 'The sample already contains the test customer.' }
    $entry = @{
        customer = 'Automation Fixture Customer'; customer_heading_level = 1; researched_on = '2026-11-20'
        overview = @{ paragraphs = @('Example overview for the customer.', 'Example deployment overview.') }
        sections = @(
            @{ heading = 'Deployment Approach'; paragraphs = @('Example deployment approach.') },
            @{ heading = 'Solutions Overview in UAT'; paragraphs = @('Example solutions overview.'); tables = @(@{
                headers = @('Solution Name', 'Version and Type', 'Current environment', 'Deployed on', 'Publisher', 'Reference')
                rows = @(@{ cells = @('Example Solution', "1.0`nManaged", 'UAT', '[Confirm]', 'Publisher', 'PBI: 123') })
            }) },
            @{ heading = 'Recent Pull Requests'; tables = @(@{
                headers = @('PR', 'Title', 'Merged on', 'Author', 'Work item', 'Solution(s) affected')
                rows = @(@{ cells = @('#1', 'Example PR title', '20/11/2026', 'Author', '#123', 'Example Solution') })
            }) },
            @{ heading = 'Repository and Environments'; paragraphs = @('Repository: https://example.com/repo') }
        )
        sources = @('Internal source: must not appear in the document.')
    }
    Write-Input $entry
    & $script -DocumentPath $target -InputPath $inputFile
    $after = Read-Snapshot
    foreach ($text in @('Example overview for the customer.', 'Example deployment overview.', 'Example deployment approach.', 'Example Solution', 'Example PR title', 'Repository: https://example.com/repo')) {
        if ($after.Text.IndexOf($text, [System.StringComparison]::OrdinalIgnoreCase) -lt 0) { throw "Expected content missing: $text" }
    }
    if ($null -eq $originalHash -and -not $after.Text.Contains('Existing customer content must be preserved.')) { throw 'Existing customer content was changed.' }
    if ($after.Text.Contains('Internal source: must not appear')) { throw 'Internal sources leaked into the document.' }
    if ($after.Tables -ne ($snapshot.Tables + 2) -or $after.Toc -ne $snapshot.Toc) { throw 'Tables or table of contents were not preserved as expected.' }
    $customerText = $after.Text.Substring($after.Text.LastIndexOf('Automation Fixture Customer', [System.StringComparison]::OrdinalIgnoreCase))
    if ($customerText.IndexOf('Example overview for the customer.', [System.StringComparison]::OrdinalIgnoreCase) -gt $customerText.IndexOf('Deployment Approach', [System.StringComparison]::OrdinalIgnoreCase) -or
        $customerText.IndexOf('Solutions Overview in UAT', [System.StringComparison]::OrdinalIgnoreCase) -gt $customerText.IndexOf('Recent Pull Requests', [System.StringComparison]::OrdinalIgnoreCase)) {
        throw 'Overview or subsection order is wrong.'
    }

    $before = (Get-FileHash -LiteralPath $target -Algorithm SHA256).Hash
    Write-Input $entry
    & $script -DocumentPath $target -InputPath $inputFile
    if ((Get-FileHash -LiteralPath $target -Algorithm SHA256).Hash -ne $before) { throw 'An identical update should be a no-op.' }
    if ($SmokeOnly) {
        if ($null -ne $originalHash -and (Get-FileHash -LiteralPath $SampleDocument -Algorithm SHA256).Hash -ne $originalHash) { throw 'The original sample document changed.' }
        'PASS: sample copy update, existing tables and table of contents, customer insertion, idempotence and original preservation.'
        return
    }

    $conflict = @{
        customer = 'Automation Fixture Customer'; customer_heading_level = 1; researched_on = '2026-11-20'; sources = @('Internal test source')
        sections = @(@{ heading = 'Solutions Overview in UAT'; tables = @(@{
            headers = @('Solution Name', 'Version and Type', 'Current environment', 'Deployed on', 'Publisher', 'Reference')
            rows = @(@{ cells = @('Example Solution', "2.0`nManaged", 'UAT', '[Confirm]', 'Publisher', 'PBI: 123') })
        }) })
    }
    Write-Input $conflict
    Expect-Failure 'expected_old'
    $conflict.sections[0].tables[0].rows[0].expected_old = @('Example Solution', "1.0`nManaged", 'UAT', '[Confirm]', 'Publisher', 'PBI: 123')
    Write-Input $conflict
    & $script -DocumentPath $target -InputPath $inputFile
    $after = Read-Snapshot
    if (-not $after.Text.Contains('2.0')) { throw 'Exact table replacement failed.' }

    $replacement = @{
        customer = 'Automation Fixture Customer'; customer_heading_level = 1; researched_on = '2026-11-20'; sources = @('Internal test source')
        sections = @(@{ heading = 'Deployment Approach'; replacements = @(@{ old = 'Example deployment approach.'; new = 'Updated deployment approach.' }) })
    }
    Write-Input $replacement
    & $script -DocumentPath $target -InputPath $inputFile
    $after = Read-Snapshot
    if (-not $after.Text.Contains('Updated deployment approach.') -or $after.Text.Contains('Example deployment approach.')) { throw 'Exact paragraph replacement failed.' }

    Write-Input $replacement
    Expect-Failure 'Expected exactly one matching paragraph'
    $badHashEntry = @{
        customer = 'Automation Fixture Customer'; customer_heading_level = 1; researched_on = '2026-11-20'; sources = @('Internal test source')
        sections = @(@{ heading = 'Deployment Approach'; paragraphs = @('Must not be inserted.') })
        document_sha256 = ('0' * 64)
    }
    [System.IO.File]::WriteAllText($inputFile, ($badHashEntry | ConvertTo-Json -Depth 20), (New-Object System.Text.UTF8Encoding($false)))
    Expect-Failure 'researched hash'

    Write-Input @{
        customer = 'Automation Fixture Customer'; customer_heading_level = 1; researched_on = '2026-11-20'; sources = @('Internal test source')
        sections = @(@{ heading = 'Deployment Approach'; paragraphs = @('Must not be inserted.') })
    }
    $owner = Join-Path $root '~$ide.docx'
    [System.IO.File]::WriteAllText($owner, 'test owner')
    try { Expect-Failure 'owner file' } finally { [System.IO.File]::Delete($owner) }
    $lock = [System.IO.File]::Open($target, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::Read)
    try { Expect-Failure 'locked or unavailable' } finally { $lock.Dispose() }

    Write-Input @{
        customer = 'New Customer'; customer_heading_level = 1; researched_on = '2026-11-20'; sources = @('Internal test source')
        overview = @{ paragraphs = @('New customer overview.') }
        sections = @(@{ heading = 'Deployment Approach'; paragraphs = @('New customer deployment.') })
    }
    & $script -DocumentPath $target -InputPath $inputFile
    $after = Read-Snapshot
    if (-not $after.Text.Contains('New customer overview.') -or -not $after.Text.Contains('Example PR title')) { throw 'Adding a new customer lost existing content.' }
    if ($snapshot.Text.IndexOf('Azure DevOps Deployment Template', [System.StringComparison]::OrdinalIgnoreCase) -ge 0 -and
        $after.Text.LastIndexOf('New Customer', [System.StringComparison]::OrdinalIgnoreCase) -gt $after.Text.LastIndexOf('Azure DevOps Deployment Template', [System.StringComparison]::OrdinalIgnoreCase)) {
        throw 'The new customer was inserted after the deployment-template appendix.'
    }

    if ($null -ne $originalHash -and (Get-FileHash -LiteralPath $SampleDocument -Algorithm SHA256).Hash -ne $originalHash) { throw 'The original sample document changed.' }
    'PASS: customer insertion; tables; TOC and existing customer preservation; idempotence; exact replacements; conflict, stale-hash, owner-file and lock protection; sample document unchanged.'
}
finally {
    if ([System.IO.Directory]::Exists($root)) { [System.IO.Directory]::Delete($root, $true) }
}
