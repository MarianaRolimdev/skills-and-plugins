param([Parameter(Mandatory = $true)][string] $TempRoot)

$ErrorActionPreference = 'Stop'
if (-not [System.IO.Directory]::Exists($TempRoot)) { throw 'The temporary parent directory must exist.' }
$root = [System.IO.Path]::Combine($TempRoot, ('deployment-excel-test-' + [guid]::NewGuid().ToString('N')))
[void][System.IO.Directory]::CreateDirectory($root)
$skill = [System.IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))
$manualPath = Join-Path $root 'manual.json'
$excelPath = Join-Path $root 'inventory.xlsx'
$templatePath = Join-Path $root 'template.md'
$excel = $null
$book = $null
try {
    $sample = [System.IO.File]::ReadAllText((Join-Path $skill 'examples\manual-customer.json'), [System.Text.Encoding]::UTF8) | ConvertFrom-Json
    $sample.facts[0].statement = '=1+1'
    [System.IO.File]::WriteAllText($manualPath, ($sample | ConvertTo-Json -Depth 20), (New-Object System.Text.UTF8Encoding($false)))
    & python (Join-Path $skill 'scripts\build_artifacts.py') support --input $manualPath --input (Join-Path $skill 'examples\pipeline-customer.json') --excel $excelPath --template $templatePath
    if ($LASTEXITCODE -ne 0) { throw 'Artifact generation failed.' }
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = 3
    $book = $excel.Workbooks.Open($excelPath, 0, $true)
    if ($book.Worksheets.Count -ne 6) { throw 'Expected six evidence worksheets.' }
    if ($book.Worksheets.Item('Summary').Cells.Item(2, 1).Value2 -ne 'Example Manual Customer' -or
        $book.Worksheets.Item('Summary').Cells.Item(3, 1).Value2 -ne 'Example Pipeline Customer') { throw 'The inventory does not contain both customers.' }
    $cell = $book.Worksheets.Item('Facts and Evidence').Cells.Item(2, 5)
    if ($cell.HasFormula -or $cell.Value2 -ne '=1+1') { throw 'Excel interpreted input text as a formula.' }
    if ($book.Worksheets.Item('UAT Checklist').UsedRange.Rows.Count -ne 31) { throw 'Per-solution UAT checklist categories are missing.' }
    if ($book.Worksheets.Item('UAT Checklist').Cells.Item(2, 2).Value2 -ne 'Example Main' -or
        $book.Worksheets.Item('UAT Checklist').Cells.Item(12, 2).Value2 -ne 'Example Core' -or
        $book.Worksheets.Item('UAT Checklist').Cells.Item(22, 2).Value2 -ne 'Example Extra') { throw 'UAT solution scopes are missing.' }
    $references = $book.Worksheets.Item('Recent changes')
    if ($references.Cells.Item(1, 3).Value2 -ne 'PBI' -or $references.Cells.Item(1, 4).Value2 -ne 'Feedback' -or
        $references.Cells.Item(1, 7).Value2 -ne 'PR author' -or
        $references.Cells.Item(2, 3).Value2 -notmatch 'PBI: 123' -or
        $references.Cells.Item(2, 4).Value2 -notmatch 'Feedback: 456' -or
        $references.Cells.Item(2, 7).Value2 -ne 'Example Author') { throw 'PBI, Feedback or PR author is missing from the inventory.' }
    if ($book.Worksheets.Item('Legend').Cells.Item(2, 1).Value2 -ne 'A') { throw 'The classification legend is missing.' }
    if (-not [System.IO.File]::Exists($templatePath)) { throw 'Deployment template not generated.' }
    'PASS: Excel opens the workbook, retains two customers and UAT checks, and treats formula-like input as text.'
}
finally {
    if ($null -ne $book) { $book.Close($false) }
    if ($null -ne $excel) { $excel.Quit(); [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) }
    if ([System.IO.Directory]::Exists($root)) { [System.IO.Directory]::Delete($root, $true) }
}
