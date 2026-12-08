param(
    [Parameter(Mandatory = $true)][string] $DocumentPath,
    [Parameter(Mandatory = $true)][string] $InputPath
)

$ErrorActionPreference = 'Stop'
Import-Module -Name (Join-Path $PSHOME 'Modules\Microsoft.PowerShell.Utility\Microsoft.PowerShell.Utility.psd1') -ErrorAction Stop
$documentPath = [System.IO.Path]::GetFullPath($DocumentPath)
$inputPath = [System.IO.Path]::GetFullPath($InputPath)
$parent = [System.IO.Path]::GetDirectoryName($documentPath)
if (-not [System.IO.File]::Exists($documentPath) -or [System.IO.Path]::GetExtension($documentPath) -ine '.docx') {
    throw 'DocumentPath must be an existing .docx file.'
}
if (-not [System.IO.File]::Exists($inputPath)) { throw 'InputPath must be an existing UTF-8 JSON file.' }
& (Join-Path $PSScriptRoot 'assert-safe-input.ps1') -InputPath $inputPath

function Assert-Text([string] $value, [string] $name, [bool] $allowLineBreaks = $false) {
    if ([string]::IsNullOrWhiteSpace($value)) { throw "$name must not be empty." }
    if ($value.IndexOf([char]7) -ge 0 -or $value.IndexOf([char]11) -ge 0 -or
        $value.IndexOf([char]13) -ge 0 -or (!$allowLineBreaks -and $value.IndexOf([char]10) -ge 0)) {
        throw "$name contains unsupported control characters."
    }
    if ($value.Contains('[[END-') -or $value.Contains('[[RECORD:')) { throw "$name contains a reserved marker." }
}

function Assert-Available([string] $path) {
    $name = [System.IO.Path]::GetFileName($path)
    $owner = [System.IO.Path]::Combine([System.IO.Path]::GetDirectoryName($path), ('~$' + $name.Substring(2)))
    if ([System.IO.File]::Exists($owner)) { throw "A Word owner file exists. Have the user resolve it: $owner" }
    $handle = $null
    try { $handle = [System.IO.File]::Open($path, 'Open', 'ReadWrite', 'None') }
    catch [System.IO.IOException] { throw "The document is locked or unavailable: $path" }
    finally { if ($null -ne $handle) { $handle.Dispose() } }
}

function Heading-Level($document, $range) {
    $styleName = $range.Style.NameLocal
    for ($level = 1; $level -le 9; $level++) {
        if ($styleName -eq $script:headingNames[$level]) { return $level }
    }
    return 0
}

function Paragraph-Index($document) {
    if ($null -ne $script:paragraphIndex) { return $script:paragraphIndex }
    $items = New-Object 'System.Collections.Generic.List[object]'
    foreach ($paragraph in $document.Paragraphs) {
        $range = $paragraph.Range
        if ($range.Information(12)) { continue }
        $items.Add(@{
            Start = [int]$range.Start
            End = [int]$range.End
            Level = Heading-Level $document $range
            Text = ([string]$range.Text).Trim([char[]]@([char]13, [char]10, [char]7, ' '))
        })
    }
    $script:paragraphIndex = $items.ToArray()
    return $script:paragraphIndex
}

function Customer-Range($document, [string] $name, [bool] $required) {
    $found = $null
    $end = $document.Content.End - 1
    foreach ($paragraph in (Paragraph-Index $document)) {
        $level = $paragraph.Level
        $text = $paragraph.Text
        if ($null -ne $found -and $found.Level -eq 2 -and $text -ceq '[[END-CUSTOMERS:DO-NOT-DELETE]]' -and
            $paragraph.Start -gt $found.Start -and $found.End -eq $end) {
            $found.End = $paragraph.Start
        }
        if ($level -eq 0) {
            if ($text -ieq $name -or $text -ieq ('Customer: ' + $name)) {
                throw "A customer name exists without a supported heading style: $name"
            }
            continue
        }
        if ($level -gt 2 -and ($text -ieq $name -or $text -ieq ('Customer: ' + $name))) {
            throw "A customer name exists at an unsupported heading level: $name"
        }
        if (($text -ieq $name -or $text -ieq ('Customer: ' + $name)) -and $level -le 2) {
            if ($null -ne $found) { throw "Duplicate customer heading: $name" }
            $found = @{ Start = $paragraph.Start; Level = $level; End = $end }
            continue
        }
        if ($null -ne $found -and $paragraph.Start -gt $found.Start -and
            $level -le $found.Level -and $found.End -eq $end) {
            $found.End = $paragraph.Start
        }
    }
    if ($required -and $null -eq $found) { throw "Customer heading not found: $name" }
    return $found
}

function Section-Range($document, $customer, [string] $heading) {
    $found = $null
    foreach ($paragraph in (Paragraph-Index $document)) {
        $start = $paragraph.Start
        if ($start -le $customer.Start -or $start -ge $customer.End) { continue }
        $level = $paragraph.Level
        $text = $paragraph.Text
        if ($text -ieq $heading -and ($level -eq 0 -or $level -le $customer.Level)) {
            throw "The section name exists outside a supported heading: $heading"
        }
        if ($level -le $customer.Level) { continue }
        if ($text -ieq $heading) {
            if ($null -ne $found) { throw "Duplicate section heading: $heading" }
            $found = @{ Start = $start; Level = $level; End = $customer.End }
        }
        elseif ($null -ne $found -and $level -le $found.Level -and $found.End -eq $customer.End) {
            $found.End = $start
        }
    }
    return $found
}

function Overview-Range($document, $customer) {
    $end = $customer.End
    foreach ($paragraph in (Paragraph-Index $document)) {
        $start = $paragraph.Start
        if ($start -le $customer.Start -or $start -ge $end) { continue }
        if ($paragraph.Level -gt $customer.Level) { $end = $start; break }
    }
    return @{ Start = $customer.Start; End = $end }
}

function Region-Paragraphs($document, $region) {
    $values = @()
    foreach ($paragraph in (Paragraph-Index $document)) {
        $start = $paragraph.Start
        if ($start -le $region.Start -or $start -ge $region.End) { continue }
        $text = $paragraph.Text
        if ($text -match '^\[\[(END-CUSTOMERS|END-CUSTOMER|RECORD):[^\]]+\]\]$') { continue }
        if (-not [string]::IsNullOrWhiteSpace($text)) { $values += $text }
    }
    return ,$values
}

function Insert-Paragraph($document, $selection, [int] $position, [int] $style, [string] $text) {
    $range = $document.Range($position, $position)
    $range.InsertBefore("`r")
    $selection.SetRange($position, $position)
    $selection.Style = $document.Styles.Item($style)
    $selection.Font.Hidden = 0
    $selection.TypeText($text)
    $selection.TypeParagraph()
    $script:paragraphIndex = $null
}

function Replace-Paragraph($document, $region, [string] $old, [string] $new) {
    $matches = @()
    foreach ($paragraph in (Paragraph-Index $document)) {
        $start = $paragraph.Start
        if ($start -le $region.Start -or $start -ge $region.End) { continue }
        if ($paragraph.Text -ceq $old) { $matches += ,@($start, ($paragraph.End - 1)) }
    }
    if ($matches.Count -ne 1) { throw "Expected exactly one matching paragraph for replacement: $old" }
    $document.Range($matches[0][0], $matches[0][1]).Text = $new
    $script:paragraphIndex = $null
}

function Cell-Text($cell) {
    $value = [string]$cell.Range.Text
    return $value.TrimEnd([char[]]@([char]13, [char]7)).Replace([string][char]11, "`n")
}

function Set-CellText($cell, [string] $value) {
    $cell.Range.Text = $value.Replace("`n", [string][char]11)
    $script:paragraphIndex = $null
    $range = $cell.Range
    $document = $range.Document
    $urlMatches = [regex]::Matches([string]$range.Text, 'https?://[^\s<>"\x07]+')
    for ($i = $urlMatches.Count - 1; $i -ge 0; $i--) {
        $match = $urlMatches[$i]
        $url = $match.Value.TrimEnd([char[]]@('.', ',', ';', ')'))
        if ([string]::IsNullOrWhiteSpace($url)) { continue }
        $anchor = $document.Range($range.Start + $match.Index, $range.Start + $match.Index + $url.Length)
        [void]$document.Hyperlinks.Add($anchor, $url)
    }
    if ($value -match '^#(\d+)(?:\s|$)') {
        $number = $Matches[1]
        foreach ($match in $urlMatches) {
            $url = $match.Value.TrimEnd([char[]]@('.', ',', ';', ')'))
            if ($url -match ('^https://github\.com/[^/]+/[^/]+/pull/' + [regex]::Escape($number) + '$')) {
                $anchor = $document.Range($range.Start, $range.Start + $number.Length + 1)
                [void]$document.Hyperlinks.Add($anchor, $url)
                break
            }
        }
    }
}

function Equal-Cells($left, $right) {
    if (@($left).Count -ne @($right).Count) { return $false }
    for ($i = 0; $i -lt @($left).Count; $i++) {
        if ([string]$left[$i] -cne [string]$right[$i]) { return $false }
    }
    return $true
}

function Row-Values($table, [int] $row) {
    $cells = @()
    for ($column = 1; $column -le $table.Columns.Count; $column++) { $cells += (Cell-Text ($table.Cell($row, $column))) }
    return ,$cells
}

function Region-Table($document, $region, $headers) {
    $found = $null
    foreach ($table in $document.Tables) {
        if ($table.Range.Start -le $region.Start -or $table.Range.Start -ge $region.End) { continue }
        if ($table.Columns.Count -ne @($headers).Count -or -not (Equal-Cells (Row-Values $table 1) $headers)) {
            throw 'An existing table in the target subsection has unexpected columns; preserve and reconcile it manually.'
        }
        if ($null -ne $found) { throw 'Multiple tables in the same subsection are ambiguous.' }
        $found = $table
    }
    return $found
}

$entry = [System.IO.File]::ReadAllText($inputPath, [System.Text.Encoding]::UTF8) | ConvertFrom-Json
Assert-Text ([string]$entry.customer) 'customer'
if ([string]$entry.document_sha256 -cnotmatch '^[0-9A-Fa-f]{64}$') { throw 'document_sha256 is required.' }
if ([int]$entry.customer_heading_level -notin @(1, 2)) { throw 'customer_heading_level must be 1 or 2.' }
if ($null -ne $entry.enforce_compact_lookup -and $entry.enforce_compact_lookup -isnot [bool]) {
    throw 'enforce_compact_lookup must be a Boolean.'
}
$date = [datetime]::MinValue
if (-not [datetime]::TryParseExact([string]$entry.researched_on, 'yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::None, [ref]$date)) {
    throw 'researched_on must be a valid YYYY-MM-DD date.'
}
if (@($entry.sources | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) }).Count -eq 0) { throw 'At least one internal source is required.' }
$sections = @($entry.sections | Where-Object { $null -ne $_ })
if ($sections.Count -eq 0 -and $null -eq $entry.overview) { throw 'At least one section or overview is required.' }
$headingSet = @{}
foreach ($group in @($entry.overview) + $sections) {
    if ($null -eq $group) { continue }
    if ($null -ne $group.heading) {
        Assert-Text ([string]$group.heading) 'section heading'
        $key = ([string]$group.heading).ToLowerInvariant()
        if ($headingSet.ContainsKey($key)) { throw "Duplicate input section: $key" }
        $headingSet[$key] = $true
    }
    foreach ($paragraph in @($group.paragraphs | Where-Object { $null -ne $_ })) { Assert-Text ([string]$paragraph) 'paragraph' }
    foreach ($replacement in @($group.replacements | Where-Object { $null -ne $_ })) {
        Assert-Text ([string]$replacement.old) 'replacement old'
        Assert-Text ([string]$replacement.new) 'replacement new'
        if ($replacement.old -ceq $replacement.new) { throw 'A paragraph replacement must change the value.' }
    }
    if (@($group.tables | Where-Object { $null -ne $_ }).Count -gt 1) { throw 'At most one table per subsection is supported.' }
    foreach ($table in @($group.tables | Where-Object { $null -ne $_ })) {
        $headers = @($table.headers)
        if ($headers.Count -lt 2) { throw 'A table needs at least two columns.' }
        foreach ($header in $headers) { Assert-Text ([string]$header) 'table header' }
        $rowKeys = @{}
        foreach ($row in @($table.rows | Where-Object { $null -ne $_ })) {
            $cells = @($row.cells)
            if ($cells.Count -ne $headers.Count) { throw 'Table row length must match the headers.' }
            foreach ($cell in $cells) { Assert-Text ([string]$cell) 'table cell' $true }
            $key = ([string]$cells[0]).ToLowerInvariant()
            if ($rowKeys.ContainsKey($key)) { throw "Duplicate input table key: $key" }
            $rowKeys[$key] = $true
            if ($null -ne $row.expected_old) {
                if (@($row.expected_old).Count -ne $headers.Count) { throw 'Expected old row length must match the headers.' }
                foreach ($cell in @($row.expected_old)) { Assert-Text ([string]$cell) 'expected old table cell' $true }
                if ([string]$row.expected_old[0] -cne [string]$cells[0]) { throw 'A row replacement must retain its first-cell key.' }
            }
        }
    }
}

$word = $null
$document = $null
$temp = [System.IO.Path]::Combine($parent, ('.deployment-guide-' + [guid]::NewGuid().ToString('N') + '.docx'))
$backup = $temp + '.backup'
$changed = $false
try {
    Assert-Available $documentPath
    $before = (Get-FileHash -LiteralPath $documentPath -Algorithm SHA256).Hash
    if ($before -ine [string]$entry.document_sha256) { throw 'The document no longer matches the researched hash; inspect it again before editing.' }
    [System.IO.File]::Copy($documentPath, $temp, $false)
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $word.AutomationSecurity = 3
    $document = $word.Documents.Open($temp, $false, $false)
    $script:paragraphIndex = $null
    $showHiddenBefore = $word.ActiveWindow.View.ShowHiddenText
    $word.ActiveWindow.View.ShowHiddenText = $true
    $script:headingNames = @('')
    for ($level = 1; $level -le 9; $level++) { $script:headingNames += $document.Styles.Item(-1 - $level).NameLocal }
    $selection = $word.Selection
    $afterCustomerMarker = $false
    $customerMarkerEnd = $null
    $afterMarkerEnd = $document.Content.End
    foreach ($paragraph in (Paragraph-Index $document)) {
        if ($paragraph.Text -ceq '[[END-CUSTOMERS:DO-NOT-DELETE]]') {
            if ($null -ne $customerMarkerEnd) { throw 'Duplicate customer-chapters end marker.' }
            $customerMarkerEnd = $paragraph.End
            $afterCustomerMarker = $true
            continue
        }
        if ($afterCustomerMarker -and $paragraph.Level -eq 1) {
            $afterMarkerEnd = $paragraph.Start
            $afterCustomerMarker = $false
            continue
        }
        if ($afterCustomerMarker -and -not [string]::IsNullOrWhiteSpace($paragraph.Text)) {
            throw 'Content after the customer end marker is ambiguous; preserve and reconcile it manually.'
        }
    }
    if ($null -ne $customerMarkerEnd) {
        foreach ($table in $document.Tables) {
            if ($table.Range.Start -ge $customerMarkerEnd -and $table.Range.Start -lt $afterMarkerEnd) {
                throw 'Content after the customer end marker is ambiguous; preserve and reconcile it manually.'
            }
        }
    }
    $customer = Customer-Range $document ([string]$entry.customer) $false
    if ($null -eq $customer) {
        $position = $document.Content.End - 1
        if ([int]$entry.customer_heading_level -eq 1 -and [string]$entry.customer -ine 'Azure DevOps Deployment Template') {
            $appendix = Customer-Range $document 'Azure DevOps Deployment Template' $false
            if ($null -ne $appendix) {
                if ($appendix.Level -ne 1) { throw 'The deployment-template appendix must be a level-1 heading.' }
                $position = $appendix.Start
            }
        }
        if ([int]$entry.customer_heading_level -eq 2) {
            Assert-Text ([string]$entry.customer_parent_heading) 'customer_parent_heading'
            $parentSection = Customer-Range $document ([string]$entry.customer_parent_heading) $true
            if ($parentSection.Level -ne 1) { throw 'The parent customer-chapters heading must be level 1.' }
            $position = $parentSection.End
            $markerCount = 0
            foreach ($paragraph in (Paragraph-Index $document)) {
                if ($paragraph.Start -le $parentSection.Start -or $paragraph.Start -ge $parentSection.End) { continue }
                if ($paragraph.Text -ceq '[[END-CUSTOMERS:DO-NOT-DELETE]]') {
                    $markerCount++
                    $position = $paragraph.Start
                }
            }
            if ($markerCount -gt 1) { throw 'Duplicate customer-chapters end marker.' }
        }
        Insert-Paragraph $document $selection $position (-1 - [int]$entry.customer_heading_level) ([string]$entry.customer)
        $changed = $true
        $customer = Customer-Range $document ([string]$entry.customer) $true
    }
    if ($customer.Level -ne [int]$entry.customer_heading_level) { throw 'The existing customer heading level does not match the input.' }
    if ($entry.enforce_compact_lookup -eq $true) {
        # These headings belong to the legacy long-form layout. The portable renderer's
        # current headings, such as "Deployment approach" and "Recent PRs", must remain
        # idempotent and must not be mistaken for an unreviewed legacy chapter.
        $legacyHeadings = @('Solutions Overview in UAT', 'Recent Pull Requests', 'Repository and Environments', 'Deployment Lookup', 'Solutions', 'Recent changes and UAT')
        foreach ($paragraph in (Paragraph-Index $document)) {
            if ($paragraph.Start -le $customer.Start -or $paragraph.Start -ge $customer.End) { continue }
            if ($paragraph.Level -gt $customer.Level -and $legacyHeadings -icontains $paragraph.Text) {
                throw 'Existing legacy deployment sections require a reviewed, approved migration before a compact lookup can be added.'
            }
        }
    }

    if ($null -ne $entry.overview) {
        foreach ($replacement in @($entry.overview.replacements | Where-Object { $null -ne $_ })) {
            $customer = Customer-Range $document ([string]$entry.customer) $true
            Replace-Paragraph $document (Overview-Range $document $customer) ([string]$replacement.old) ([string]$replacement.new)
            $changed = $true
        }
        $customer = Customer-Range $document ([string]$entry.customer) $true
        $region = Overview-Range $document $customer
        $existing = Region-Paragraphs $document $region
        $lines = @($entry.overview.paragraphs | Where-Object { $null -ne $_ })
        foreach ($line in $lines) {
            if ($existing -ccontains [string]$line) { continue }
            if ($existing.Count -gt 0) { throw 'The customer overview already has content. Use exact replacements instead of adding another overview.' }
            Insert-Paragraph $document $selection $region.End -1 ([string]$line)
            $changed = $true
            $customer = Customer-Range $document ([string]$entry.customer) $true
            $region = Overview-Range $document $customer
        }
    }

    for ($index = 0; $index -lt $sections.Count; $index++) {
        $section = $sections[$index]
        $customer = Customer-Range $document ([string]$entry.customer) $true
        $region = Section-Range $document $customer ([string]$section.heading)
        if ($null -eq $region) {
            $position = $customer.End
            for ($next = $index + 1; $next -lt $sections.Count; $next++) {
                $later = Section-Range $document $customer ([string]$sections[$next].heading)
                if ($null -ne $later -and $later.Start -lt $position) { $position = $later.Start }
            }
            Insert-Paragraph $document $selection $position (-2 - $customer.Level) ([string]$section.heading)
            $changed = $true
        }
        foreach ($replacement in @($section.replacements | Where-Object { $null -ne $_ })) {
            $customer = Customer-Range $document ([string]$entry.customer) $true
            $region = Section-Range $document $customer ([string]$section.heading)
            Replace-Paragraph $document $region ([string]$replacement.old) ([string]$replacement.new)
            $changed = $true
        }
        if ($entry.enforce_compact_lookup -eq $true -and $section.heading -ieq 'Deployment steps') {
            $customer = Customer-Range $document ([string]$entry.customer) $true
            $region = Section-Range $document $customer ([string]$section.heading)
            $existingSteps = Region-Paragraphs $document $region
            $requestedSteps = @($section.paragraphs | Where-Object { $null -ne $_ } | ForEach-Object { [string]$_ })
            if ($existingSteps.Count -gt 0 -and
                (($existingSteps -join "`n") -cne ($requestedSteps -join "`n"))) {
                throw 'Existing deployment steps differ; review and use exact replacements instead of appending duplicate steps.'
            }
        }
        foreach ($paragraph in @($section.paragraphs | Where-Object { $null -ne $_ })) {
            $customer = Customer-Range $document ([string]$entry.customer) $true
            $region = Section-Range $document $customer ([string]$section.heading)
            if ((Region-Paragraphs $document $region) -ccontains [string]$paragraph) { continue }
            Insert-Paragraph $document $selection $region.End -1 ([string]$paragraph)
            $changed = $true
        }
        foreach ($tableSpec in @($section.tables | Where-Object { $null -ne $_ })) {
            $customer = Customer-Range $document ([string]$entry.customer) $true
            $region = Section-Range $document $customer ([string]$section.heading)
            $table = Region-Table $document $region @($tableSpec.headers)
            if ($null -eq $table) {
                $range = $document.Range($region.End, $region.End)
                $table = $document.Tables.Add($range, 1, @($tableSpec.headers).Count)
                $script:paragraphIndex = $null
                for ($col = 1; $col -le @($tableSpec.headers).Count; $col++) { Set-CellText ($table.Cell(1, $col)) ([string]$tableSpec.headers[$col - 1]) }
                $table.Rows.Item(1).Range.Bold = 1
                $table.Borders.Enable = 1
                $changed = $true
            }
            foreach ($row in @($tableSpec.rows | Where-Object { $null -ne $_ })) {
                $target = 0
                $current = $null
                for ($r = 2; $r -le $table.Rows.Count; $r++) {
                    if ((Cell-Text ($table.Cell($r, 1))) -ieq [string]$row.cells[0]) {
                        if ($target -ne 0) { throw "Duplicate existing table key: $($row.cells[0])" }
                        $target = $r
                    }
                }
                if ($target -eq 0) {
                    if ($null -ne $row.expected_old) { throw "Expected table row was not found: $($row.cells[0])" }
                    [void]$table.Rows.Add()
                    $script:paragraphIndex = $null
                    $target = $table.Rows.Count
                }
                else {
                    $current = Row-Values $table $target
                    if (Equal-Cells $current @($row.cells)) { continue }
                    if ($null -eq $row.expected_old -or -not (Equal-Cells $current @($row.expected_old))) {
                        throw "Existing table row differs; provide its exact expected_old values: $($row.cells[0])"
                    }
                }
                for ($col = 1; $col -le @($row.cells).Count; $col++) {
                    if ($null -eq $current -or [string]$current[$col - 1] -cne [string]$row.cells[$col - 1]) {
                        Set-CellText ($table.Cell($target, $col)) ([string]$row.cells[$col - 1])
                    }
                }
                $changed = $true
            }
        }
    }
    if ($changed) {
        $word.ActiveWindow.View.ShowHiddenText = $showHiddenBefore
        if ($document.TablesOfContents.Count -gt 0) {
            $document.Repaginate()
            foreach ($toc in $document.TablesOfContents) { $toc.Update() }
            $document.Repaginate()
            foreach ($toc in $document.TablesOfContents) { $toc.UpdatePageNumbers() }
        }
        $document.Save()
    }
    $document.Close(0)
    $document = $null
    Assert-Available $documentPath
    if ((Get-FileHash -LiteralPath $documentPath -Algorithm SHA256).Hash -ne $before) { throw 'The original document changed during the update.' }
    if ($changed) {
        [System.IO.File]::Replace($temp, $documentPath, $backup)
        [System.IO.File]::Delete($backup)
        "Updated: $documentPath | Customer: $($entry.customer)"
    }
    else { "No changes: $documentPath | Customer: $($entry.customer)" }
}
finally {
    if ($null -ne $document) { $document.Close(0) }
    if ($null -ne $word) {
        if ($word.Documents.Count -eq 0) { $word.Quit() }
        else { Write-Warning 'Other Word documents are open; the application was left running.' }
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word)
    }
    if ([System.IO.File]::Exists($temp)) { [System.IO.File]::Delete($temp) }
}
