param(
    [Parameter(Mandatory = $true)]
    [ValidateSet('Initialize', 'Append')]
    [string] $Action,

    [Parameter(Mandatory = $true)]
    [string] $DocumentPath,

    [string] $InputPath
)

$ErrorActionPreference = 'Stop'
Import-Module -Name (Join-Path $PSHOME 'Modules\Microsoft.PowerShell.Utility\Microsoft.PowerShell.Utility.psd1') -ErrorAction Stop
$documentPath = [System.IO.Path]::GetFullPath($DocumentPath)
$parent = [System.IO.Path]::GetDirectoryName($documentPath)
$endDocumentMarker = '[[END-CUSTOMERS:DO-NOT-DELETE]]'

if (-not [System.IO.Directory]::Exists($parent)) {
    throw "Document directory does not exist: $parent"
}
if ([System.IO.Path]::GetExtension($documentPath).ToLowerInvariant() -ne '.docx') {
    throw 'DocumentPath must identify a .docx file.'
}

function Add-Paragraph($document, $selection, [int] $style, [string] $text) {
    $selection.Style = $document.Styles.Item($style)
    $selection.Font.Hidden = 0
    $selection.TypeText($text)
    $selection.TypeParagraph()
}

function Add-Marker($document, $selection, [string] $text) {
    $selection.Style = $document.Styles.Item(-1)
    $selection.Font.Hidden = 1
    $selection.TypeText($text)
    $selection.TypeParagraph()
    $selection.Font.Hidden = 0
}

function Find-UniqueMarker($document, [string] $marker, [bool] $required) {
    $range = $document.Content.Duplicate
    $find = $range.Find
    $find.ClearFormatting()
    $find.Text = $marker
    $find.Forward = $true
    $find.Wrap = 0
    $find.MatchCase = $true
    $find.MatchWildcards = $false
    if (-not $find.Execute()) {
        if ($required) { throw "Missing document marker: $marker" }
        return $null
    }
    $start = $range.Start
    $next = $document.Range($range.End, $document.Content.End)
    $nextFind = $next.Find
    $nextFind.ClearFormatting()
    $nextFind.Text = $marker
    $nextFind.Forward = $true
    $nextFind.Wrap = 0
    $nextFind.MatchCase = $true
    $nextFind.MatchWildcards = $false
    if ($nextFind.Execute()) { throw "Duplicate document marker: $marker" }
    return $start
}

function Set-InsertAt($document, $selection, [int] $start) {
    # Give the insertion its own paragraph so the hidden marker retains its formatting.
    $insertion = $document.Range($start, $start)
    $insertion.InsertBefore("`r")
    $selection.SetRange($start, $start)
}

function Set-InsertPosition($document, $selection, [string] $marker) {
    Set-InsertAt $document $selection (Find-UniqueMarker $document $marker $true)
}

function Assert-Text([string] $value, [string] $field) {
    if ([string]::IsNullOrWhiteSpace($value)) { throw "$field is required." }
    if ($value -match '[\r\n]') { throw "$field must be a single paragraph." }
    if ($value.Contains('[[END-') -or $value.Contains('[[RECORD:')) {
        throw "$field contains a reserved document marker."
    }
}

function Find-CustomerHeading($document, [int] $markerStart, [string] $customer, [bool] $required) {
    $headingStyle = $document.Styles.Item(-3).NameLocal
    $found = $null
    foreach ($paragraph in $document.Paragraphs) {
        if ($paragraph.Range.Start -ge $markerStart) { break }
        $text = $paragraph.Range.Text.Trim([char[]]@("`r", "`n", [char]7, ' '))
        if ($paragraph.Range.Style.NameLocal -eq $headingStyle -and
            ($text -ieq $customer -or $text -ieq ("Customer: " + $customer))) {
            if ($null -ne $found) { throw "More than one customer heading matches: $customer" }
            $found = $paragraph.Range.Start
        }
        elseif ($null -ne $found -and $text -match '^\[\[END-CUSTOMER:[a-z0-9-]+\]\]$') {
            throw "The customer heading does not belong to the specified customer key: $customer"
        }
    }
    if ($null -eq $found -and $required) {
        throw "Customer heading not found for the specified customer key: $customer"
    }
    return $found
}

function Find-CustomerSection($document, [int] $customerStart, [int] $customerEnd, [string] $heading) {
    $heading3 = $document.Styles.Item(-4).NameLocal
    $heading4 = $document.Styles.Item(-5).NameLocal
    $observed3 = $false
    $observed4 = $false
    $found = $false
    $headingStart = -1
    $insertAt = $customerEnd
    foreach ($paragraph in $document.Paragraphs) {
        $start = $paragraph.Range.Start
        if ($start -le $customerStart) { continue }
        if ($start -ge $customerEnd) { break }
        $text = $paragraph.Range.Text.Trim([char[]]@("`r", "`n", [char]7, ' '))
        $style = $paragraph.Range.Style.NameLocal
        if ($style -eq $heading3) { $observed3 = $true }
        if ($style -eq $heading4) { $observed4 = $true }
        if ($text -ieq $heading -and $style -ne $heading3 -and $style -ne $heading4) {
            throw "The customer section text exists but is not a supported heading: $heading"
        }
        if ($style -ne $heading3 -and $style -ne $heading4) { continue }
        if ($text -ieq $heading) {
            if ($found) { throw "Duplicate customer section heading: $heading" }
            $found = $true
            $headingStart = $start
        }
        elseif ($found -and $insertAt -eq $customerEnd) {
            $insertAt = $start
        }
    }
    if (-not $observed3 -and -not $observed4) {
        foreach ($paragraph in $document.Paragraphs) {
            if ($paragraph.Range.Style.NameLocal -eq $heading3) { $observed3 = $true; break }
            if ($paragraph.Range.Style.NameLocal -eq $heading4) { $observed4 = $true }
        }
    }
    $sectionStyle = if ($observed4 -and -not $observed3) { -5 } else { -4 }
    return @{ Found = $found; HeadingStart = $headingStart; InsertAt = $insertAt; SectionStyle = $sectionStyle }
}

function Find-CustomerOverview($document, [int] $customerStart, [int] $customerEnd) {
    $heading3 = $document.Styles.Item(-4).NameLocal
    $heading4 = $document.Styles.Item(-5).NameLocal
    $insertAt = $customerEnd
    $hasText = $false
    foreach ($paragraph in $document.Paragraphs) {
        $start = $paragraph.Range.Start
        if ($start -le $customerStart) { continue }
        if ($start -ge $customerEnd) { break }
        $style = $paragraph.Range.Style.NameLocal
        if ($style -eq $heading3 -or $style -eq $heading4) {
            $insertAt = $start
            break
        }
        $text = $paragraph.Range.Text.Trim([char[]]@("`r", "`n", [char]7, ' '))
        if (-not [string]::IsNullOrWhiteSpace($text) -and $text -notmatch '^\[\[(RECORD|END-CUSTOMER):[^\]]+\]\]$') {
            $hasText = $true
        }
    }
    return @{ Found = $true; HeadingStart = $customerStart; InsertAt = $insertAt; HasText = $hasText }
}

function Replace-SectionParagraph($document, $placement, [string] $old, [string] $new) {
    if (-not $placement.Found) { throw 'Cannot replace content in a missing customer section.' }
    $matchStart = $null
    $matchEnd = $null
    foreach ($paragraph in $document.Paragraphs) {
        $range = $paragraph.Range
        if ($range.Start -le $placement.HeadingStart) { continue }
        if ($range.Start -ge $placement.InsertAt) { break }
        $text = $range.Text.Trim([char[]]@("`r", "`n", [char]7, ' '))
        if ($text -ceq $old) {
            if ($null -ne $matchStart) { throw "More than one paragraph matches: $old" }
            $matchStart = $range.Start
            $matchEnd = $range.End - 1
        }
    }
    if ($null -eq $matchStart) { throw "The expected paragraph was not found: $old" }
    $target = $document.Range($matchStart, $matchEnd)
    $target.Text = $new
}

function Read-Entry([string] $path) {
    if ([string]::IsNullOrWhiteSpace($path) -or -not [System.IO.File]::Exists($path)) {
        throw 'Append requires an existing UTF-8 JSON InputPath.'
    }
    & (Join-Path $PSScriptRoot 'assert-safe-input.ps1') -InputPath $path
    $entry = [System.IO.File]::ReadAllText($path, [System.Text.Encoding]::UTF8) | ConvertFrom-Json
    Assert-Text $entry.customer 'customer'
    Assert-Text $entry.customer_key 'customer_key'
    Assert-Text $entry.entry_id 'entry_id'
    if ($entry.customer_key -cnotmatch '^[a-z0-9]+(-[a-z0-9]+)*$') {
        throw 'customer_key must be lowercase ASCII words separated by hyphens.'
    }
    if ($entry.entry_id -cnotmatch '^[a-z0-9]+(-[a-z0-9]+)*$') {
        throw 'entry_id must be lowercase ASCII words separated by hyphens.'
    }
    $parsedDate = [datetime]::MinValue
    if (-not [datetime]::TryParseExact([string]$entry.researched_on, 'yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::None, [ref]$parsedDate)) {
        throw 'researched_on must be a valid date in YYYY-MM-DD format.'
    }
    $sections = @($entry.sections | Where-Object { $null -ne $_ })
    if (($sections.Count -lt 1 -and $null -eq $entry.overview) -or @($entry.sources | Where-Object { $null -ne $_ }).Count -lt 1) {
        throw 'At least one section or overview, and one source, are required.'
    }
    if ($null -ne $entry.overview) {
        $overviewLines = @($entry.overview.paragraphs | Where-Object { $null -ne $_ })
        $overviewReplacements = @($entry.overview.replacements | Where-Object { $null -ne $_ })
        if ($overviewLines.Count -lt 1 -and $overviewReplacements.Count -lt 1) {
            throw 'The overview needs at least one paragraph or exact paragraph replacement.'
        }
        foreach ($line in $overviewLines) { Assert-Text ([string]$line) 'overview paragraph' }
        foreach ($replacement in $overviewReplacements) {
            Assert-Text ([string]$replacement.old) 'overview replacement old'
            Assert-Text ([string]$replacement.new) 'overview replacement new'
            if ($replacement.old -ceq $replacement.new) { throw 'An overview replacement must change the paragraph.' }
        }
    }
    foreach ($section in $sections) {
        Assert-Text $section.heading 'section heading'
        $lines = @($section.paragraphs | Where-Object { $null -ne $_ })
        $replacements = @($section.replacements | Where-Object { $null -ne $_ })
        if ($lines.Count -lt 1 -and $replacements.Count -lt 1) {
            throw 'Every section needs at least one paragraph or exact paragraph replacement.'
        }
        foreach ($line in $lines) { Assert-Text ([string]$line) 'paragraph' }
        foreach ($replacement in $replacements) {
            Assert-Text ([string]$replacement.old) 'replacement old'
            Assert-Text ([string]$replacement.new) 'replacement new'
            if ($replacement.old -ceq $replacement.new) { throw 'A replacement must change the paragraph.' }
        }
    }
    foreach ($source in @($entry.sources)) { Assert-Text ([string]$source) 'source' }
    return $entry
}

function Assert-DocumentAvailable([string] $path) {
    $name = [System.IO.Path]::GetFileName($path)
    if ($name.Length -gt 2) {
        $ownerFile = [System.IO.Path]::Combine([System.IO.Path]::GetDirectoryName($path), ('~$' + $name.Substring(2)))
        if ([System.IO.File]::Exists($ownerFile)) {
            throw "A Word owner file exists for the document. Confirm it is closed by everyone and have the user resolve any stale owner file: $ownerFile"
        }
    }
    $handle = $null
    try {
        $handle = [System.IO.File]::Open($path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::ReadWrite, [System.IO.FileShare]::None)
    }
    catch [System.IO.IOException] {
        throw "The document is locked or unavailable for exclusive access. Confirm it is closed by everyone: $path"
    }
    finally {
        if ($null -ne $handle) { $handle.Dispose() }
    }
}

$word = $null
$document = $null
$tempPath = [System.IO.Path]::Combine($parent, ('.deployment-overview-' + [guid]::NewGuid().ToString('N') + '.docx'))
try {
    if ($Action -eq 'Initialize' -and [System.IO.File]::Exists($documentPath)) {
        throw 'The document already exists. Initialize never overwrites an existing file.'
    }
    if ($Action -eq 'Append' -and -not [System.IO.File]::Exists($documentPath)) {
        throw 'The document does not exist. Initialize a new document first.'
    }
    if (@([System.Diagnostics.Process]::GetProcessesByName('WINWORD')).Count -gt 0) {
        throw 'Word is already running. Save and close all Word sessions before using this helper; no processes were stopped.'
    }
    if ($Action -eq 'Append') {
        $entry = Read-Entry $InputPath
        Assert-DocumentAvailable $documentPath
        $beforeHash = (Get-FileHash -LiteralPath $documentPath -Algorithm SHA256).Hash
        [System.IO.File]::Copy($documentPath, $tempPath, $false)
    }

    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $word.AutomationSecurity = 3

    if ($Action -eq 'Initialize') {
        $document = $word.Documents.Add()
        $document.PageSetup.TopMargin = 42
        $document.PageSetup.BottomMargin = 42
        $document.PageSetup.LeftMargin = 54
        $document.PageSetup.RightMargin = 54
        $document.Styles.Item(-1).Font.Name = 'Calibri'
        $document.Styles.Item(-1).Font.Size = 10
        $document.Styles.Item(-1).ParagraphFormat.SpaceAfter = 1
        $selection = $word.Selection
        Add-Paragraph $document $selection -63 'Customer Deployment Overview'
        Add-Paragraph $document $selection -75 'Deployment guide for active customers'
        Add-Paragraph $document $selection -2 'Purpose'
        Add-Paragraph $document $selection -1 'Find the deployment approach and relevant solutions for each active customer.'
        Add-Paragraph $document $selection -2 'How to use this guide'
        Add-Paragraph $document $selection -1 'Use the customer chapter for the general deployment process. Record each deployment in its Azure DevOps work item or the agreed alternative.'
        Add-Paragraph $document $selection -2 'Customer chapters'
        Add-Marker $document $selection $endDocumentMarker
        Add-Paragraph $document $selection -2 'Azure DevOps Deployment Template'
        Add-Paragraph $document $selection -1 'Use the separate Azure-DevOps-Deployment-Template.md for each deployment record.'
        $document.SaveAs2($tempPath, 16)
        $document.Close(0)
        $document = $null
        [System.IO.File]::Move($tempPath, $documentPath)
        "Created: $documentPath"
    }
    else {
        $document = $word.Documents.Open($tempPath, $false, $false)
        # Word's Find skips hidden marker text unless it is shown in the active view.
        $word.ActiveWindow.View.ShowHiddenText = $true
        $selection = $word.Selection
        $customerMarker = '[[END-CUSTOMER:' + $entry.customer_key + ']]'
        $recordMarker = '[[RECORD:' + $entry.entry_id + ']]'
        $endDocumentStart = Find-UniqueMarker $document $endDocumentMarker $true
        if ($null -ne (Find-UniqueMarker $document $recordMarker $false)) {
            throw "Entry already exists: $($entry.entry_id). Use a new entry_id for a new update."
        }
        if ($null -eq (Find-UniqueMarker $document $customerMarker $false)) {
            if ($null -ne (Find-CustomerHeading $document $endDocumentStart ([string]$entry.customer) $false)) {
                throw "The customer section already exists but its marker is missing: $customerMarker"
            }
            Set-InsertPosition $document $selection $endDocumentMarker
            Add-Paragraph $document $selection -3 ([string]$entry.customer)
            Add-Marker $document $selection $customerMarker
        }
        $customerMarkerStart = Find-UniqueMarker $document $customerMarker $true
        [void](Find-CustomerHeading $document $customerMarkerStart ([string]$entry.customer) $true)
        Set-InsertPosition $document $selection $customerMarker
        Add-Marker $document $selection $recordMarker
        if ($null -ne $entry.overview) {
            foreach ($replacement in @($entry.overview.replacements | Where-Object { $null -ne $_ })) {
                $customerEnd = Find-UniqueMarker $document $customerMarker $true
                $customerStart = Find-CustomerHeading $document $customerEnd ([string]$entry.customer) $true
                $placement = Find-CustomerOverview $document $customerStart $customerEnd
                Replace-SectionParagraph $document $placement ([string]$replacement.old) ([string]$replacement.new)
            }
            $overviewLines = @($entry.overview.paragraphs | Where-Object { $null -ne $_ })
            if ($overviewLines.Count -gt 0) {
                $customerEnd = Find-UniqueMarker $document $customerMarker $true
                $customerStart = Find-CustomerHeading $document $customerEnd ([string]$entry.customer) $true
                $placement = Find-CustomerOverview $document $customerStart $customerEnd
                if ($placement.HasText) { throw 'The customer already has an overview. Use an exact replacement instead of appending another overview.' }
                Set-InsertAt $document $selection $placement.InsertAt
                foreach ($line in $overviewLines) { Add-Paragraph $document $selection -1 ([string]$line) }
            }
        }
        foreach ($section in @($entry.sections | Where-Object { $null -ne $_ })) {
            foreach ($replacement in @($section.replacements | Where-Object { $null -ne $_ })) {
                $customerEnd = Find-UniqueMarker $document $customerMarker $true
                $customerStart = Find-CustomerHeading $document $customerEnd ([string]$entry.customer) $true
                $placement = Find-CustomerSection $document $customerStart $customerEnd ([string]$section.heading)
                Replace-SectionParagraph $document $placement ([string]$replacement.old) ([string]$replacement.new)
            }
            $lines = @($section.paragraphs | Where-Object { $null -ne $_ })
            if ($lines.Count -gt 0) {
                $customerEnd = Find-UniqueMarker $document $customerMarker $true
                $customerStart = Find-CustomerHeading $document $customerEnd ([string]$entry.customer) $true
                $placement = Find-CustomerSection $document $customerStart $customerEnd ([string]$section.heading)
                Set-InsertAt $document $selection $placement.InsertAt
                if (-not $placement.Found) {
                    Add-Paragraph $document $selection $placement.SectionStyle ([string]$section.heading)
                }
                foreach ($line in $lines) {
                    Add-Paragraph $document $selection -1 ([string]$line)
                }
            }
        }
        # Check that all anchors survived before committing the temporary file.
        [void](Find-UniqueMarker $document $endDocumentMarker $true)
        [void](Find-UniqueMarker $document $customerMarker $true)
        [void](Find-UniqueMarker $document $recordMarker $true)
        $word.ActiveWindow.View.ShowHiddenText = $false
        if ($document.TablesOfContents.Count -gt 0) {
            $document.Repaginate()
            foreach ($toc in $document.TablesOfContents) { $toc.Update() }
            $document.Repaginate()
            foreach ($toc in $document.TablesOfContents) { $toc.UpdatePageNumbers() }
        }
        $document.Save()
        $document.Close(0)
        $document = $null
        Assert-DocumentAvailable $documentPath
        if ((Get-FileHash -LiteralPath $documentPath -Algorithm SHA256).Hash -ne $beforeHash) {
            throw 'The original document changed during the update. Close Word and retry after reviewing the new content.'
        }
        # Windows PowerShell marshals a null backup path as an empty string.
        $backupPath = $tempPath + '.backup'
        [System.IO.File]::Replace($tempPath, $documentPath, $backupPath)
        [System.IO.File]::Delete($backupPath)
        "Updated: $documentPath | Customer: $($entry.customer) | Entry: $($entry.entry_id)"
    }
}
finally {
    if ($null -ne $document) { $document.Close(0) }
    if ($null -ne $word) {
        if ($word.Documents.Count -eq 0) { $word.Quit() }
        else { Write-Warning 'Other Word documents are open; the application was left running.' }
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word)
    }
    if ([System.IO.File]::Exists($tempPath)) { [System.IO.File]::Delete($tempPath) }
}
