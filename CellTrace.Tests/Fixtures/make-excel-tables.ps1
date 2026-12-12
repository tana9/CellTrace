param([string]$Out)
$ErrorActionPreference = 'Stop'
# Builds, with Excel itself, one small table in each of Excel's 60 built-in table styles, and writes beside the
# workbook the colours Excel draws for each table's header, first and second data rows and totals row
# (ExcelTables.expected.json). Run it again only to refresh the fixture; the tests read both files.
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
function Hex($v) { '#{0:X2}{1:X2}{2:X2}' -f ([int]$v -band 255), (([int]$v -shr 8) -band 255), (([int]$v -shr 16) -band 255) }
$expected = [ordered]@{}
try {
    $book = $excel.Workbooks.Add()
    $ws = $book.Worksheets.Item(1)
    $ws.Name = 'Tables'
    $names = @(1..21 | % { "TableStyleLight$_" }) + @(1..28 | % { "TableStyleMedium$_" }) + @(1..11 | % { "TableStyleDark$_" })
    $top = 1
    foreach ($name in $names) {
        $ws.Range("A${top}:C${top}").Value2 = @('h1', 'h2', 'h3')
        $ws.Range("A$($top + 1):C$($top + 2)").Value2 = 1
        $list = $ws.ListObjects.Add(1, $ws.Range("A${top}:C$($top + 2)"), $null, 1)
        $list.Name = $name.Replace('TableStyle', 'T')
        $list.TableStyle = $name
        $list.ShowTotals = $true
        $ws.Range("B$($top + 3)").Value2 = 'total'
        foreach ($row in $top..($top + 3)) {
            $format = $ws.Range("B$row").DisplayFormat
            $expected["B$row"] = [ordered]@{
                style = $name
                fill = Hex $format.Interior.Color
                font = Hex $format.Font.Color
                bold = [bool]$format.Font.Bold
            }
        }
        $top += 5
    }
    # A cell's own fill and font colour come before the table style's.
    $own = $ws.Range('C2')
    $own.Interior.Color = 0x00FFFF
    $own.Font.Color = 0x0000C0
    $format = $own.DisplayFormat
    $expected['C2'] = [ordered]@{ style = 'own'; fill = Hex $format.Interior.Color; font = Hex $format.Font.Color; bold = [bool]$format.Font.Bold }
    $book.SaveAs($Out, 51)
    $book.Close($false)
}
finally {
    $excel.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
    # Let go of every COM reference so Excel exits rather than lingering without a window.
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
& (Join-Path $PSScriptRoot 'Remove-FixtureAuthor.ps1') -Path $Out
# Keep LF, as the repository does.
[IO.File]::WriteAllText([IO.Path]::ChangeExtension($Out, '.expected.json'), (($expected | ConvertTo-Json) -replace "`r`n", "`n") + "`n")
