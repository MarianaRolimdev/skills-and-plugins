param([Parameter(Mandatory = $true)][string] $TempRoot)

$ErrorActionPreference = 'Stop'
if (-not [System.IO.Directory]::Exists($TempRoot)) { throw 'The temporary parent directory must exist.' }
$root = [System.IO.Path]::Combine($TempRoot, ('deployment-lookup-test-' + [guid]::NewGuid().ToString('N')))
[void][System.IO.Directory]::CreateDirectory($root)
$skill = [System.IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))
$guide = Join-Path $root 'Customer-Deployment-Guide.docx'
$input1 = Join-Path $root 'input1.json'
$input2 = Join-Path $root 'input2.json'
$example = Join-Path $skill 'examples\pipeline-customer.json'
$initializer = Join-Path $skill 'scripts\deployment-overview.ps1'
$merge = Join-Path $skill 'scripts\merge-customer-guide.ps1'
$builder = Join-Path $skill 'scripts\build_artifacts.py'

function Inspect-Guide {
    $word = New-Object -ComObject Word.Application
    $doc = $null
    try {
        $word.Visible = $false
        $word.DisplayAlerts = 0
        $word.AutomationSecurity = 3
        $doc = $word.Documents.Open($guide, $false, $true)
        $word.ActiveWindow.View.ShowHiddenText = $true
        $prNumberLinks = @($doc.Tables.Item(2).Cell(2, 1).Range.Hyperlinks | Where-Object { $_.TextToDisplay -eq '#8' -and $_.Address -eq 'https://github.com/example/pipeline-customer/pull/8' }).Count
        return @{ Text = [string]$doc.Content.Text; Tables = [int]$doc.Tables.Count; Hyperlinks = [int]$doc.Hyperlinks.Count; PRNumberLinks = $prNumberLinks }
    }
    finally { if ($null -ne $doc) { $doc.Close(0) }; $word.Quit() }
}

try {
    & $initializer -Action Initialize -DocumentPath $guide
    $hash = (Get-FileHash -LiteralPath $guide -Algorithm SHA256).Hash
    & python $builder word-input --input $example --document-hash $hash --output $input1
    if ($LASTEXITCODE -ne 0) { throw 'Word input generation failed.' }
    & $merge -DocumentPath $guide -InputPath $input1
    $result = Inspect-Guide
    foreach ($expected in @('Purpose', 'How to use this guide', 'Customer chapters', 'Example Pipeline Customer', 'Solutions overview', 'Recent PRs', 'Work items in validation', 'Example release pipeline', 'Example Core', 'Example Extra', 'PBI', 'PBI: 123', 'Feedback', 'Feedback: 456', 'Add event form validation', 'Example Author', 'Azure DevOps Deployment Template', '[[END-CUSTOMERS:DO-NOT-DELETE]]')) {
        if ($result.Text.IndexOf($expected, [System.StringComparison]::OrdinalIgnoreCase) -lt 0) { throw "Expected guide content missing: $expected" }
    }
    if ($result.Tables -ne 4 -or $result.Hyperlinks -lt 3 -or $result.PRNumberLinks -ne 1) { throw 'The guide did not contain the separate tables and clickable PR number, PBI and Feedback links.' }
    if ($result.Text.Contains('run 194') -or $result.Text.Contains('CRM/Solutions/Core/Solution.xml')) { throw 'Deployment history or internal evidence leaked into the guide.' }
    $customerPos = $result.Text.IndexOf('Example Pipeline Customer', [System.StringComparison]::OrdinalIgnoreCase)
    $markerPos = $result.Text.IndexOf('[[END-CUSTOMERS:DO-NOT-DELETE]]', [System.StringComparison]::OrdinalIgnoreCase)
    $templatePos = $result.Text.IndexOf('Azure DevOps Deployment Template', [System.StringComparison]::OrdinalIgnoreCase)
    if ($customerPos -gt $markerPos -or $result.Text.IndexOf('Example Core') -gt $markerPos -or $markerPos -gt $templatePos) { throw 'Customer or template placement is incorrect.' }

    $hash = (Get-FileHash -LiteralPath $guide -Algorithm SHA256).Hash
    & python $builder word-input --input $example --document-hash $hash --output $input2
    if ($LASTEXITCODE -ne 0) { throw 'Repeated Word input generation failed.' }
    & $merge -DocumentPath $guide -InputPath $input2
    if ((Get-FileHash -LiteralPath $guide -Algorithm SHA256).Hash -ne $hash) { throw 'Repeated identical lookup should be a no-op.' }

    # A targeted update must preserve formatting and hyperlinks in unchanged cells.
    $formatWord = New-Object -ComObject Word.Application
    $formatDoc = $null
    try {
        $formatWord.Visible = $false
        $formatWord.DisplayAlerts = 0
        $formatWord.AutomationSecurity = 3
        $formatDoc = $formatWord.Documents.Open($guide, $false, $false)
        $formatDoc.Tables.Item(2).Cell(2, 2).Range.Font.Italic = 1
        $formatDoc.Save()
        $originalItalic = $formatDoc.Tables.Item(2).Cell(2, 2).Range.Characters.Item(1).Font.Italic
        $originalLinks = $formatDoc.Hyperlinks.Count
    }
    finally { if ($null -ne $formatDoc) { $formatDoc.Close(0) }; $formatWord.Quit() }
    $rowUpdate = [System.IO.File]::ReadAllText($input2, [System.Text.Encoding]::UTF8) | ConvertFrom-Json
    $rowUpdate.document_sha256 = (Get-FileHash -LiteralPath $guide -Algorithm SHA256).Hash
    $rowUpdate.overview = $null
    $row = $rowUpdate.sections[2].tables[0].rows[0]
    $oldCells = @($row.cells | ForEach-Object { [string]$_ })
    $row | Add-Member -NotePropertyName expected_old -NotePropertyValue $oldCells
    $row.cells[4] = 'Validation pending (work item)'
    $rowUpdate.sections[2].tables[0].rows = @($row)
    $rowInput = Join-Path $root 'row-update.json'
    [System.IO.File]::WriteAllText($rowInput, ($rowUpdate | ConvertTo-Json -Depth 20), (New-Object System.Text.UTF8Encoding($false)))
    & $merge -DocumentPath $guide -InputPath $rowInput
    $checkWord = New-Object -ComObject Word.Application
    $checkDoc = $null
    try {
        $checkWord.Visible = $false
        $checkWord.DisplayAlerts = 0
        $checkWord.AutomationSecurity = 3
        $checkDoc = $checkWord.Documents.Open($guide, $false, $true)
        if ($checkDoc.Tables.Item(2).Cell(2, 2).Range.Characters.Item(1).Font.Italic -ne $originalItalic -or $checkDoc.Hyperlinks.Count -lt $originalLinks) {
            throw 'An unchanged PR cell lost its manual formatting or hyperlink.'
        }
    }
    finally { if ($null -ne $checkDoc) { $checkDoc.Close(0) }; $checkWord.Quit() }
    $hash = (Get-FileHash -LiteralPath $guide -Algorithm SHA256).Hash

    $secret = Join-Path $root 'secret.json'
    $bad = @{ customer = 'Example'; password = ('synthetic-' + 'secret'); document_sha256 = $hash }
    [System.IO.File]::WriteAllText($secret, ($bad | ConvertTo-Json), (New-Object System.Text.UTF8Encoding($false)))
    $failed = $false
    try { & $merge -DocumentPath $guide -InputPath $secret } catch { $failed = $true }
    if (-not $failed -or (Get-FileHash -LiteralPath $guide -Algorithm SHA256).Hash -ne $hash) { throw 'Secret input did not fail closed.' }
    $legacyFailed = $false
    try { & $initializer -Action Append -DocumentPath $guide -InputPath $secret } catch { $legacyFailed = $true }
    if (-not $legacyFailed -or (Get-FileHash -LiteralPath $guide -Algorithm SHA256).Hash -ne $hash) { throw 'Legacy helper did not reject sensitive input.' }

    $legacyInput = Join-Path $root 'legacy.json'
    $legacy = @{
        customer = 'Legacy Customer'; customer_heading_level = 2; customer_parent_heading = 'Customer chapters'
        researched_on = '2026-11-20'; document_sha256 = $hash; sources = @('Synthetic test evidence')
        sections = @(@{ heading = 'Recent Pull Requests'; paragraphs = @('User-authored historical details.') })
    }
    [System.IO.File]::WriteAllText($legacyInput, ($legacy | ConvertTo-Json -Depth 20), (New-Object System.Text.UTF8Encoding($false)))
    & $merge -DocumentPath $guide -InputPath $legacyInput
    $legacyHash = (Get-FileHash -LiteralPath $guide -Algorithm SHA256).Hash
    $canonical = [System.IO.File]::ReadAllText((Join-Path $skill 'examples\manual-customer.json'), [System.Text.Encoding]::UTF8) | ConvertFrom-Json
    $canonical.customer = 'Legacy Customer'
    $canonical.customer_heading_level = 2
    $canonical | Add-Member -NotePropertyName customer_parent_heading -NotePropertyValue 'Customer chapters'
    $canonicalPath = Join-Path $root 'legacy-canonical.json'
    $compactPath = Join-Path $root 'legacy-compact.json'
    [System.IO.File]::WriteAllText($canonicalPath, ($canonical | ConvertTo-Json -Depth 20), (New-Object System.Text.UTF8Encoding($false)))
    & python $builder word-input --input $canonicalPath --document-hash $legacyHash --output $compactPath
    if ($LASTEXITCODE -ne 0) { throw 'Legacy compact input generation failed.' }
    $legacyRejected = $false
    try { & $merge -DocumentPath $guide -InputPath $compactPath } catch {
        if ($_.Exception.Message -notmatch 'legacy deployment sections') { throw }
        $legacyRejected = $true
    }
    if (-not $legacyRejected -or (Get-FileHash -LiteralPath $guide -Algorithm SHA256).Hash -ne $legacyHash) { throw 'The compact merge did not preserve the existing legacy chapter.' }
    if (-not (Inspect-Guide).Text.Contains('User-authored historical details.')) { throw 'Legacy user content was not preserved.' }

    $stepsInput = Join-Path $root 'steps-canonical.json'
    $stepsMerge = Join-Path $root 'steps-merge.json'
    $canonical.customer = 'Steps Customer'
    $canonical | Add-Member -NotePropertyName steps -NotePropertyValue @('manual', 'uat_path')
    [System.IO.File]::WriteAllText($stepsInput, ($canonical | ConvertTo-Json -Depth 20), (New-Object System.Text.UTF8Encoding($false)))
    & python $builder word-input --input $stepsInput --document-hash $legacyHash --output $stepsMerge
    if ($LASTEXITCODE -ne 0) { throw 'Steps input generation failed.' }
    & $merge -DocumentPath $guide -InputPath $stepsMerge
    $stepsHash = (Get-FileHash -LiteralPath $guide -Algorithm SHA256).Hash
    $stepsText = (Inspect-Guide).Text
    $examplePos = $stepsText.IndexOf('Example Pipeline Customer')
    $exampleContentPos = $stepsText.IndexOf('Example Core')
    $legacyPos = $stepsText.IndexOf('Legacy Customer')
    $legacyContentPos = $stepsText.IndexOf('User-authored historical details.')
    $stepsPos = $stepsText.IndexOf('Steps Customer')
    $stepsContentPos = $stepsText.IndexOf('1. Manual Dataverse solution export and import')
    $markerPos = $stepsText.IndexOf('[[END-CUSTOMERS:DO-NOT-DELETE]]')
    if ($examplePos -lt 0 -or $exampleContentPos -le $examplePos -or $legacyPos -le $exampleContentPos -or
        $legacyContentPos -le $legacyPos -or $stepsPos -le $legacyContentPos -or
        $stepsContentPos -le $stepsPos -or $markerPos -le $stepsContentPos) {
        throw 'Customer content or numbered steps are outside their chapter.'
    }
    $repeatSteps = [System.IO.File]::ReadAllText($stepsMerge, [System.Text.Encoding]::UTF8) | ConvertFrom-Json
    $repeatSteps.document_sha256 = $stepsHash
    $repeatStepsPath = Join-Path $root 'repeat-steps.json'
    [System.IO.File]::WriteAllText($repeatStepsPath, ($repeatSteps | ConvertTo-Json -Depth 20), (New-Object System.Text.UTF8Encoding($false)))
    & $merge -DocumentPath $guide -InputPath $repeatStepsPath
    if ((Get-FileHash -LiteralPath $guide -Algorithm SHA256).Hash -ne $stepsHash) { throw 'Repeated numbered steps should be a no-op.' }
    $changedSteps = [System.IO.File]::ReadAllText($stepsMerge, [System.Text.Encoding]::UTF8) | ConvertFrom-Json
    $changedSteps.document_sha256 = $stepsHash
    $changedSteps.sections[0].paragraphs[0] = '1. Changed manual instruction.'
    $changedStepsPath = Join-Path $root 'changed-steps.json'
    [System.IO.File]::WriteAllText($changedStepsPath, ($changedSteps | ConvertTo-Json -Depth 20), (New-Object System.Text.UTF8Encoding($false)))
    $stepsRejected = $false
    try { & $merge -DocumentPath $guide -InputPath $changedStepsPath } catch {
        if ($_.Exception.Message -notmatch 'Existing deployment steps differ') { throw }
        $stepsRejected = $true
    }
    if (-not $stepsRejected -or (Get-FileHash -LiteralPath $guide -Algorithm SHA256).Hash -ne $stepsHash) { throw 'Changed deployment steps did not fail closed.' }

    $ambiguousWord = New-Object -ComObject Word.Application
    $ambiguousDoc = $null
    try {
        $ambiguousWord.Visible = $false
        $ambiguousWord.DisplayAlerts = 0
        $ambiguousWord.AutomationSecurity = 3
        $ambiguousDoc = $ambiguousWord.Documents.Open($guide, $false, $false)
        $marker = @($ambiguousDoc.Paragraphs | Where-Object { $_.Range.Text.Trim() -ceq '[[END-CUSTOMERS:DO-NOT-DELETE]]' })
        if ($marker.Count -ne 1) { throw 'Expected one customer end marker.' }
        $range = $ambiguousDoc.Range($marker[0].Range.End, $marker[0].Range.End)
        $table = $ambiguousDoc.Tables.Add($range, 1, 1)
        $table.Cell(1, 1).Range.Text = 'Ambiguous table content'
        $ambiguousDoc.Save()
    }
    finally { if ($null -ne $ambiguousDoc) { $ambiguousDoc.Close(0) }; $ambiguousWord.Quit() }
    $ambiguousHash = (Get-FileHash -LiteralPath $guide -Algorithm SHA256).Hash
    $repeatSteps.document_sha256 = $ambiguousHash
    [System.IO.File]::WriteAllText($repeatStepsPath, ($repeatSteps | ConvertTo-Json -Depth 20), (New-Object System.Text.UTF8Encoding($false)))
    $ambiguousRejected = $false
    try { & $merge -DocumentPath $guide -InputPath $repeatStepsPath } catch {
        if ($_.Exception.Message -notmatch 'Content after the customer end marker is ambiguous') { throw }
        $ambiguousRejected = $true
    }
    if (-not $ambiguousRejected -or (Get-FileHash -LiteralPath $guide -Algorithm SHA256).Hash -ne $ambiguousHash) { throw 'Ambiguous content after the marker did not fail closed.' }

    'PASS: customer boundaries, numbered steps, idempotence, formatting preservation and fail-closed reconciliation.'
}
finally {
    if ([System.IO.Directory]::Exists($root)) { [System.IO.Directory]::Delete($root, $true) }
}
