param([string]$Out)
# Excel's ThemeColor 1 is Background 1 (lt1), 2 Text 1 (dk1), 3 Background 2, 4 Text 2, 5 Accent 1.
# Builds a small workbook with Excel itself, and prints the colours Excel reports for each cell.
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
        @{ Label = 'plain'; Set = { param($c) } }
    )
    for ($i = 0; $i -lt $rows.Count; $i++) {
        $cell = $ws.Cells.Item($i + 1, 1)
        $cell.Value2 = $rows[$i].Label
        & $rows[$i].Set $cell
        $fill = $cell.Interior.Color; $font = $cell.Font.Color
        $hex = { param($v) '#{0:X2}{1:X2}{2:X2}' -f ([int]$v -band 255), (([int]$v -shr 8) -band 255), (([int]$v -shr 16) -band 255) }
        '{0}|pattern={1}|fill={2}|font={3}|bold={4}' -f $rows[$i].Label, $cell.Interior.Pattern, (& $hex $fill), (& $hex $font), $cell.Font.Bold
    }
    $book.SaveAs($Out, 51)
    $book.Close($false)
}
finally {
    $excel.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
}

# Excel writes the Office user's name as the author and the folder it saved to; remove both so the fixture
# names no one.
Add-Type -AssemblyName System.IO.Compression
$zip = [IO.Compression.ZipFile]::Open($Out, [IO.Compression.ZipArchiveMode]::Update)
function Edit-Part($name, [scriptblock]$change) {
    $entry = $zip.GetEntry($name)
    $reader = New-Object IO.StreamReader($entry.Open())
    $text = $reader.ReadToEnd()
    $reader.Close()
    $entry.Delete()
    $writer = New-Object IO.StreamWriter($zip.CreateEntry($name).Open(), (New-Object Text.UTF8Encoding($false)))
    $writer.Write((& $change $text))
    $writer.Close()
}
try {
    Edit-Part 'docProps/core.xml' {
        param($xml)
        $xml -replace '<dc:creator>[^<]*</dc:creator>', '<dc:creator>CellTrace</dc:creator>' `
            -replace '<cp:lastModifiedBy>[^<]*</cp:lastModifiedBy>', '<cp:lastModifiedBy>CellTrace</cp:lastModifiedBy>'
    }
    Edit-Part 'xl/workbook.xml' { param($xml) $xml -replace '<mc:AlternateContent[^>]*><mc:Choice Requires="x15"><x15ac:absPath[^>]*/></mc:Choice></mc:AlternateContent>', '' }
}
finally {
    $zip.Dispose()
}
