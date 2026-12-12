param([string]$Out)
$ErrorActionPreference = 'Stop'
# Builds, with Excel itself, a small workbook of the references CellTrace follows: cells and ranges on the same and
# other sheets, names, a named constant, a table, conditional and dynamic references. Writes beside the workbook,
# for every formula, the precedents Excel's trace finds, the text Excel shows, and for INDIRECT the address its
# argument gives (ExcelReferences.expected.json). The tests read both files.
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$expected = [ordered]@{}
try {
    # The text Excel shows is compared with CellTrace's, which shows numbers and dates as Japanese Windows does.
    if ($excel.International(3) -ne '.' -or $excel.International(4) -ne ',' -or $excel.International(17) -ne '/') {
        throw 'Excel の小数点・桁区切り・日付区切りが「.」「,」「/」のときだけ作れます（表示値を CellTrace の日本語表示と比べるため）。'
    }
    $book = $excel.Workbooks.Add()
    $in = $book.Worksheets.Item(1)
    $in.Name = '入力'
    $calc = $book.Worksheets.Add([Type]::Missing, $in)
    $calc.Name = '計算'
    # Formula takes text: PowerShell passes a number set through Value2 earlier as the type of later values.
    foreach ($row in 1..5) {
        $in.Range("A$row").Formula = "$($row * 100)"
        $in.Range("B$row").Formula = @('ノート', 'ペン', 'ファイル', '付箋', 'のり')[$row - 1]
    }
    $in.Range('C1').Formula = 'A3'
    $book.Names.Add('単価', '=入力!$A$1:$A$5') | Out-Null
    $book.Names.Add('税率', '=0.1') | Out-Null
    $in.Range('E1:G1').Value2 = @('商品', '数量', '金額')
    foreach ($row in 2..4) {
        $in.Range("E$row").Formula = @('ノート', 'ペン', 'ファイル')[$row - 2]
        $in.Range("F$row").Formula = "$($row * 3)"
    }
    $table = $in.ListObjects.Add(1, $in.Range('E1:G4'), $null, 1)
    $table.Name = '売上'
    $in.Range('G2').Formula = '=[@数量]*10'
    $table.ShowTotals = $true
    $table.ListColumns.Item(3).TotalsCalculation = 1

    $formulas = [ordered]@{
        'A1' = @{ Formula = '=入力!A1+入力!A2' }
        'A2' = @{ Formula = '=SUM(入力!A1:A5)' }
        'A3' = @{ Formula = '=SUM(単価)*税率'; Format = '#,##0.0' }
        'A4' = @{ Formula = '=SUM(売上[金額])' }
        'A5' = @{ Formula = '=売上[[#Totals],[金額]]' }
        'A6' = @{ Formula = '=A1*2' }
        'A7' = @{ Formula = '=IF(入力!A1>150,入力!A2,入力!A3)' }
        'A8' = @{ Formula = '=VLOOKUP("ペン",入力!B1:A5,1,FALSE)' }
        'A9' = @{ Formula = '=INDEX(入力!A1:A5,3)' }
        'A10' = @{ Formula = '=INDIRECT("入力!A4")'; Indirect = '"入力!A4"' }
        'A11' = @{ Formula = '=INDIRECT("入力!"&入力!C1)'; Indirect = '"入力!"&入力!C1' }
        'A12' = @{ Formula = '=OFFSET(入力!A1,2,0)' }
        'A13' = @{ Formula = '=SUMPRODUCT(入力!A1:A3,入力!A3:A5)' }
        'A14' = @{ Formula = '=入力!A1/7'; Format = '0.00%' }
        'A15' = @{ Formula = '=DATE(2026,4,1)+入力!A1'; Format = 'yyyy/m/d' }
        'A16' = @{ Formula = '=入力!B2&"・"&入力!B3' }
        'A17' = @{ Formula = '=1/0' }
        'A18' = @{ Formula = '=COUNTIF(入力!A1:A5,">"&A6)' }
    }
    foreach ($address in $formulas.Keys) {
        $cell = $calc.Range($address)
        $cell.Formula = $formulas[$address].Formula
        # NumberFormat takes the format as the file keeps it, whatever Excel's language.
        if ($formulas[$address].Format) { $cell.NumberFormat = $formulas[$address].Format }
    }
    $calc.Columns('A').ColumnWidth = 20
    $in.Columns('A:G').AutoFit() | Out-Null
    $excel.CalculateFull()

    function Get-Precedents($sheet, $address) {
        $cell = $sheet.Range($address)
        $cell.ShowPrecedents() | Out-Null
        $found = @()
        for ($arrow = 1; $arrow -le 20; $arrow++) {
            $before = $found.Count
            for ($link = 1; $link -le 50; $link++) {
                try { $target = $cell.NavigateArrow($true, $arrow, $link) } catch { break }
                $where = "$($target.Worksheet.Name)!$($target.Address($false, $false))"
                if ($where -eq "$($sheet.Name)!$address" -or $found -contains $where) { break }
                $found += $where
            }
            if ($found.Count -eq $before) { break }
        }
        $sheet.ClearArrows()
        return , $found
    }
    foreach ($address in $formulas.Keys) {
        $entry = [ordered]@{
            formula = $formulas[$address].Formula
            precedents = Get-Precedents $calc $address
            text = $calc.Range($address).Text
        }
        if ($formulas[$address].Indirect) { $entry.indirect = [string]$calc.Evaluate($formulas[$address].Indirect) }
        $expected["計算!$address"] = $entry
    }
    foreach ($address in 'G2', 'G3', 'G4', 'G5') {
        $expected["入力!$address"] = [ordered]@{
            formula = $in.Range($address).Formula
            precedents = Get-Precedents $in $address
            text = $in.Range($address).Text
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
[IO.File]::WriteAllText([IO.Path]::ChangeExtension($Out, '.expected.json'), (($expected | ConvertTo-Json -Depth 4) -replace "`r`n", "`n") + "`n")
