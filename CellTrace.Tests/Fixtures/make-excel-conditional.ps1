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
    $missing = [Type]::Missing
    $fruits = @('banana', 'Apple', 'mango', 'kiwi', 'orange', 'PLAN', 'grape', 'cherry', 'lemon', 'ant')
    foreach ($row in 1..10) {
        foreach ($column in 'I', 'J', 'K', 'L', 'M', 'N') { $ws.Range("$column$row").Formula = "$row" }
        $ws.Range("T$row").Formula = "$(($row % 3) * 3)"
        $ws.Range("O$row").Formula = "$(@(1, 2, 2, 3, 3, 3, 4, 5, 6, 6)[$row - 1])"
        $ws.Range("P$row").Formula = "$(@(1, 2, 2, 3, 3, 3, 4, 5, 6, 6)[$row - 1])"
        foreach ($column in 'Q', 'R', 'U') { $ws.Range("$column$row").Formula = $fruits[$row - 1] }
        $ws.Range("V$row").Formula = if ($row % 3 -eq 0) { '=1/0' } else { "$row" }
        $ws.Range("X$row").Formula = "$row"
    }
    $ws.Range('S1').Formula = '6'
    # Greater than one cell, $S$1, and than the cell beside each, T1 moving down with the row.
    $rule = $ws.Range('I1:I10').FormatConditions.Add(1, 5, '=$S$1')
    $rule.Interior.Color = (Rgb 255 199 206)
    $rule = $ws.Range('J1:J10').FormatConditions.Add(1, 5, '=T1')
    $rule.Interior.Color = (Rgb 198 239 206)
    # The top 3, and the bottom 20 percent.
    $rule = $ws.Range('K1:K10').FormatConditions.AddTop10()
    $rule.TopBottom = 1
    $rule.Rank = 3
    $rule.Interior.Color = (Rgb 255 235 156)
    $rule = $ws.Range('L1:L10').FormatConditions.AddTop10()
    $rule.TopBottom = 0
    $rule.Rank = 20
    $rule.Percent = $true
    $rule.Font.Color = (Rgb 156 0 6)
    # Above and below the average.
    $rule = $ws.Range('M1:M10').FormatConditions.AddAboveAverage()
    $rule.AboveBelow = 0
    $rule.Interior.Color = (Rgb 221 235 247)
    $rule = $ws.Range('N1:N10').FormatConditions.AddAboveAverage()
    $rule.AboveBelow = 1
    $rule.Font.Bold = $true
    # Duplicates, and values that appear once.
    $rule = $ws.Range('O1:O10').FormatConditions.AddUniqueValues()
    $rule.DupeUnique = 1
    $rule.Interior.Color = (Rgb 255 199 206)
    $rule = $ws.Range('P1:P10').FormatConditions.AddUniqueValues()
    $rule.DupeUnique = 0
    $rule.Interior.Color = (Rgb 198 239 206)
    # Texts that contain "an", begin with "a" or end with "e", ignoring case.
    $rule = $ws.Range('Q1:Q10').FormatConditions.Add(9, $missing, $missing, $missing, 'an', 0)
    $rule.Interior.Color = (Rgb 255 235 156)
    $rule = $ws.Range('R1:R10').FormatConditions.Add(9, $missing, $missing, $missing, 'a', 2)
    $rule.Font.Color = (Rgb 0 112 192)
    $rule = $ws.Range('U1:U10').FormatConditions.Add(9, $missing, $missing, $missing, 'e', 3)
    $rule.Font.Bold = $true
    # Error values.
    $rule = $ws.Range('V1:V10').FormatConditions.Add(16)
    $rule.Interior.Color = (Rgb 255 199 206)
    # A data bar: Excel does not report it through DisplayFormat, so it is checked on its own.
    $ws.Range('X1:X10').FormatConditions.AddDatabar() | Out-Null
    foreach ($column in 'A', 'B', 'C', 'D', 'E', 'F', 'G', 'I', 'J', 'K', 'L', 'M', 'N', 'O', 'P', 'Q', 'R', 'U', 'V') {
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
