param([string]$Out)
$ErrorActionPreference = 'Stop'
# Builds, with Excel itself, conditional formats of the kinds the viewer shows: comparisons with constants, rules
# that overlap or stop the rest, and two- and three-colour scales. Writes beside the workbook the fill, font colour
# and bold Excel draws for every cell (ExcelConditional.expected.json). Column H holds a rule the viewer does not
# evaluate, a formula, and is left out of the expected colours.
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
function Rgb($r, $g, $b) { $r + 256 * $g + 65536 * $b }
function Hex($v) { '#{0:X2}{1:X2}{2:X2}' -f ([int]$v -band 255), (([int]$v -shr 8) -band 255), (([int]$v -shr 16) -band 255) }
$expected = [ordered]@{}
try {
    $book = $excel.Workbooks.Add()
    $ws = $book.Worksheets.Item(1)
    $ws.Name = 'Conditional'
    foreach ($row in 1..10) {
        # Formula takes text: PowerShell passes a number set through Value2 earlier as the type of later values.
        foreach ($column in 'A', 'B', 'D', 'E', 'G', 'H') { $ws.Range("$column$row").Formula = "$row" }
        $ws.Range("C$row").Formula = @('x', 'y', 'X')[$row % 3]
        $ws.Range("F$row").Formula = "$($row - 6)"
    }
    # Greater than 5: Excel's light red fill with dark red text.
    $rule = $ws.Range('A1:A10').FormatConditions.Add(1, 5, '=5')
    $rule.Interior.Color = (Rgb 255 199 206)
    $rule.Font.Color = (Rgb 156 0 6)
    # Between 3 and 6: bold on yellow.
    $rule = $ws.Range('B1:B10').FormatConditions.Add(1, 1, '=3', '=6')
    $rule.Interior.Color = (Rgb 255 235 156)
    $rule.Font.Bold = $true
    # Equal to the text x, which Excel compares ignoring case: blue text.
    $rule = $ws.Range('C1:C10').FormatConditions.Add(1, 3, '="x"')
    $rule.Font.Color = (Rgb 0 112 192)
    # A two-colour scale, white at the lowest value to green at the highest.
    $scale = $ws.Range('D1:D10').FormatConditions.AddColorScale(2)
    $scale.ColorScaleCriteria.Item(1).FormatColor.Color = (Rgb 255 255 255)
    $scale.ColorScaleCriteria.Item(2).FormatColor.Color = (Rgb 99 190 123)
    # A three-colour scale, red to yellow at the 50th percentile to green.
    $scale = $ws.Range('E1:E10').FormatConditions.AddColorScale(3)
    $scale.ColorScaleCriteria.Item(1).FormatColor.Color = (Rgb 248 105 107)
    $scale.ColorScaleCriteria.Item(2).FormatColor.Color = (Rgb 255 235 132)
    $scale.ColorScaleCriteria.Item(3).FormatColor.Color = (Rgb 99 190 123)
    # Negative numbers red by their number format, and blue by a rule: which colour wins.
    # The file keeps [Red] in every language. Japanese Excel refuses colour names through NumberFormat and wants
    # its own name, [赤], through NumberFormatLocal.
    try { $ws.Range('F1:F10').NumberFormat = '0;[Red]-0' }
    catch { $ws.Range('F1:F10').NumberFormatLocal = '0;[赤]-0' }
    $rule = $ws.Range('F1:F10').FormatConditions.Add(1, 6, '=0')
    $rule.Font.Color = (Rgb 0 112 192)
    # Two rules on one range: below 3 stops the rest; below 6 fills green and makes the text bold.
    $low = $ws.Range('G1:G10').FormatConditions.Add(1, 6, '=3')
    $low.Interior.Color = (Rgb 255 199 206)
    $low.StopIfTrue = $true
    $mid = $ws.Range('G1:G10').FormatConditions.Add(1, 6, '=6')
    $mid.Interior.Color = (Rgb 198 239 206)
    $mid.Font.Bold = $true
    # The rule added last comes first in Excel; put the stopping rule first.
    $low.SetFirstPriority()
    # A formula rule, which the viewer does not evaluate.
    $rule = $ws.Range('H1:H10').FormatConditions.Add(2, 0, '=MOD(H1,2)=0')
    $rule.Interior.Color = (Rgb 221 235 247)
    foreach ($column in 'A', 'B', 'C', 'D', 'E', 'F', 'G') {
        foreach ($row in 1..10) {
            $format = $ws.Range("$column$row").DisplayFormat
            $expected["$column$row"] = [ordered]@{
                fill = Hex $format.Interior.Color
                font = Hex $format.Font.Color
                bold = [bool]$format.Font.Bold
            }
        }
    }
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
