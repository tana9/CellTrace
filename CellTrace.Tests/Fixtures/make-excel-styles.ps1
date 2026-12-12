param([string]$Out)
$ErrorActionPreference = 'Stop'
# Excel's ThemeColor 1 is Background 1 (lt1), 2 Text 1 (dk1), 3 Background 2, 4 Text 2, 5 Accent 1.
# Builds a small workbook with Excel itself, and prints the colours Excel reports for each cell. Column A holds
# fills, colours, font styles and borders; C13 is an empty box and C15:D16 a merged area with a thick box around it.
# Row 25 and column F are formatted as a whole.
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
try {
    $book = $excel.Workbooks.Add()
    $ws = $book.Worksheets.Item(1)
    $ws.Name = 'Styles'
    function Rgb($r, $g, $b) { $r + 256 * $g + 65536 * $b }
    $rows = @(
        @{ Label = 'solid'; Set = { param($c) $c.Interior.Color = (Rgb 255 192 0) } },
        @{ Label = 'theme accent1 +60%'; Set = { param($c) $c.Interior.ThemeColor = 5; $c.Interior.TintAndShade = 0.6 } },
        @{ Label = 'theme text2 -25%'; Set = { param($c) $c.Interior.ThemeColor = 4; $c.Interior.TintAndShade = -0.25 } },
        @{ Label = 'pattern gray50'; Set = { param($c) $c.Interior.Pattern = -4125; $c.Interior.Color = (Rgb 255 255 0); $c.Interior.PatternColor = (Rgb 255 0 0) } },
        @{ Label = 'gradient'; Set = { param($c) $c.Interior.Pattern = 4000; $c.Interior.Gradient.ColorStops.Clear(); $null = $c.Interior.Gradient.ColorStops.Add(0); $c.Interior.Gradient.ColorStops.Item(1).Color = (Rgb 0 176 80); $null = $c.Interior.Gradient.ColorStops.Add(1); $c.Interior.Gradient.ColorStops.Item(2).Color = (Rgb 255 255 255) } },
        @{ Label = 'font background1'; Set = { param($c) $c.Font.ThemeColor = 1 } },
        @{ Label = 'font text1 on accent1 -50%'; Set = { param($c) $c.Interior.ThemeColor = 5; $c.Interior.TintAndShade = -0.5; $c.Font.ThemeColor = 2 } },
        @{ Label = 'font automatic on dark fill'; Set = { param($c) $c.Interior.Color = (Rgb 0 32 96); $c.Font.ColorIndex = -4105 } },
        @{ Label = 'font red bold'; Set = { param($c) $c.Font.Color = (Rgb 255 0 0); $c.Font.Bold = $true } },
        @{ Label = 'font accent2 no fill'; Set = { param($c) $c.Font.ThemeColor = 6 } },
        @{ Label = 'indexed fill 6'; Set = { param($c) $c.Interior.ColorIndex = 6 } },
        @{ Label = 'plain'; Set = { param($c) } },
        @{ Label = 'italic'; Set = { param($c) $c.Font.Italic = $true } },
        @{ Label = 'double underline'; Set = { param($c) $c.Font.Underline = -4119 } },
        @{ Label = 'strikethrough'; Set = { param($c) $c.Font.Strikethrough = $true } },
        @{ Label = 'size 16.5'; Set = { param($c) $c.Font.Size = 16.5 } },
        @{ Label = 'thin red box'; Set = { param($c) $c.BorderAround(1, 2) | Out-Null; foreach ($edge in 7..10) { $c.Borders.Item($edge).Color = (Rgb 255 0 0) } } },
        @{ Label = 'medium bottom'; Set = { param($c) $b = $c.Borders.Item(9); $b.LineStyle = 1; $b.Weight = -4138 } },
        @{ Label = 'double bottom'; Set = { param($c) $c.Borders.Item(9).LineStyle = -4119 } },
        # Setting an edge sets the neighbour's facing edge too, so this row keeps off the double line above it.
        @{ Label = 'dashed left, dotted right'; Set = { param($c) $c.Borders.Item(7).LineStyle = -4115; $c.Borders.Item(10).LineStyle = -4118 } }
    )
    for ($i = 0; $i -lt $rows.Count; $i++) {
        $cell = $ws.Cells.Item($i + 1, 1)
        $cell.Value2 = $rows[$i].Label
        & $rows[$i].Set $cell
        $fill = $cell.Interior.Color; $font = $cell.Font.Color
        $hex = { param($v) '#{0:X2}{1:X2}{2:X2}' -f ([int]$v -band 255), (([int]$v -shr 8) -band 255), (([int]$v -shr 16) -band 255) }
        '{0}|pattern={1}|fill={2}|font={3}|bold={4}' -f $rows[$i].Label, $cell.Interior.Pattern, (& $hex $fill), (& $hex $font), $cell.Font.Bold
    }
    # An empty input box with borders, and a merged area with a thick box around it.
    $ws.Range('C13').BorderAround(1, 2) | Out-Null
    $merged = $ws.Range('C15:D16')
    $merged.Merge()
    $merged.Value2 = 'merged box'
    $merged.BorderAround(1, 4) | Out-Null
    # A whole row and a whole column filled, as Excel saves them: on the row and column, not on their cells.
    $ws.Rows(25).Interior.Color = (Rgb 226 239 218)
    $column = $ws.Columns('F')
    $column.Interior.Color = (Rgb 252 228 214)
    $column.Borders.Item(7).LineStyle = 1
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
