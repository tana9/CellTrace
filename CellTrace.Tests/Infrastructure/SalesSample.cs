using ClosedXML.Excel;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace CellTrace.Tests.Infrastructure;

/// <summary>Builds CellTrace/samples/SalesSample.xlsx, the sample bundled with the app (see <see cref="SalesSampleTests"/>).</summary>
internal static class SalesSample
{
    public static void Create(string path)
    {
        using var book = new XLWorkbook();
        var summary = book.AddWorksheet("集計");
        var sales = book.AddWorksheet("売上明細");
        var settings = book.AddWorksheet("設定");
        // A sheet hidden in Excel, shown with its own mark in the tabs and the sheet list.
        var work = book.AddWorksheet("作業用");
        work.Visibility = XLWorksheetVisibility.Hidden;
        Title(summary, "架空の売上集計", "A1:D1");
        Title(sales, "売上明細（すべて架空）", "A1:E1");
        Title(settings, "集計の設定", "A1:B1");
        Title(work, "作業用（Excelでは非表示のシート）", "A1:C1");
        work.Cell("A3").Value = "目標売上";
        work.Cell("B3").Value = 12000;
        foreach (var (col, label) in new[] { (1, "日付"), (2, "商品"), (3, "数量"), (4, "単価（円）"), (5, "小計（円）") })
            sales.Cell(3, col).Value = label;
        // The title and the column headings stay in view, as Excel's Freeze Panes keeps them.
        sales.SheetView.Freeze(3, 1);
        var items = new[] { ("ノート", 12, 450), ("ペン", 20, 180), ("ファイル", 7, 320), ("付箋", 5, 120) };
        for (int i = 0; i < items.Length; i++)
        {
            var r = i + 4;
            sales.Cell(r, 1).Value = new DateTime(2026, 4, r - 3);
            sales.Cell(r, 2).Value = items[i].Item1;
            sales.Cell(r, 3).Value = items[i].Item2;
            sales.Cell(r, 4).Value = items[i].Item3;
            sales.Cell(r, 5).FormulaA1 = $"C{r}*D{r}";
        }
        sales.Cell("D4").CreateComment().SetAuthor("CellTrace").AddText("この単価は架空のサンプルです。");
        sales.Range("A4:A7").Style.DateFormat.Format = "yyyy-mm-dd";
        sales.Range("D4:E7").Style.NumberFormat.Format = "#,##0";
        var table = sales.Range("A3:E7").CreateTable("SalesDetails");
        table.ShowTotalsRow = true;
        table.Field("商品").TotalsRowLabel = "合計";
        table.Field("小計（円）").TotalsRowFormulaA1 = "SUM(E4:E7)";
        // Intentionally omit row 7 so the sample also demonstrates a missed SUM reference.
        sales.Range("E4:E6").AddToNamed("SalesAmounts");
        sales.Cell("G3").Value = "数式のずれの例（集計には含めない）";
        sales.Cell("G4").Value = 2; sales.Cell("H4").Value = 100; sales.Cell("I4").FormulaA1 = "G4*H4";
        sales.Cell("G5").Value = 3; sales.Cell("H5").Value = 100; sales.Cell("I5").FormulaA1 = "G4*H5";
        sales.Cell("G6").Value = 4; sales.Cell("H6").Value = 100; sales.Cell("I6").FormulaA1 = "G6*H6";
        settings.Cell("A3").Value = "サンプル加算率";
        settings.Cell("B3").Value = 0.10;
        settings.Cell("B3").Style.NumberFormat.Format = "0%";
        settings.Range("B3").AddToNamed("SampleRate");
        settings.Cell("A4").Value = "締め状況";
        settings.Cell("B4").Value = "締め済";
        settings.Cell("A5").Value = "税込で表示";
        settings.Cell("B5").Value = true;
        settings.Cell("A7").Value = "参照先のシート";
        settings.Cell("B7").Value = "売上明細";
        settings.Cell("A8").Value = "特別ルートを使用";
        settings.Cell("B8").Value = false;
        summary.Cell("A3").Value = "売上合計";
        summary.Cell("B3").FormulaA1 = "SUM(SalesAmounts)";
        summary.Cell("A4").Value = "加算額";
        summary.Cell("B4").FormulaA1 = "ROUND(B3*SampleRate,0)";
        summary.Cell("A5").Value = "合計";
        summary.Cell("B5").FormulaA1 = "B3+B4";
        summary.Cell("A7").Value = "別シート参照の例";
        summary.Cell("B7").FormulaA1 = "'売上明細'!E4";
        summary.Cell("A9").Value = "複数範囲のSUM（E6の漏れ）";
        summary.Cell("B9").FormulaA1 = "SUM('売上明細'!E4:E5,'売上明細'!E7)";
        summary.Cell("A10").Value = "テーブル列参照の例";
        summary.Cell("B10").FormulaA1 = "SUM(SalesDetails[小計（円）])";
        summary.Cell("A11").Value = "テーブルの集計行";
        summary.Cell("B11").FormulaA1 = "SalesDetails[[#Totals],[小計（円）]]";
        summary.Cell("A12").Value = "テーブルの見出し行";
        summary.Cell("B12").FormulaA1 = "SalesDetails[[#Headers],[小計（円）]]";
        summary.Cell("A13").Value = "テーブル列の全行";
        summary.Cell("B13").FormulaA1 = "SUM(SalesDetails[[#All],[小計（円）]])";
        summary.Cell("A15").Value = "保存済み数式エラーの例";
        summary.Cell("B15").FormulaA1 = "1/0";
        summary.Cell("A16").Value = "参照先が動的に決まる例";
        summary.Cell("B16").FormulaA1 = "INDIRECT(\"B3\")";
        summary.Cell("A17").Value = "参照先は固定の条件分岐";
        summary.Cell("B17").FormulaA1 = "IF(B3>0,B3,B4)";
        // The formula preview shows text and TRUE/FALSE where they are compared or chosen by IF.
        summary.Cell("A18").Value = "文字で分岐する例";
        summary.Cell("B18").FormulaA1 = "IF(設定!B4=\"締め済\",B5,\"集計中\")";
        summary.Cell("A19").Value = "TRUE/FALSEで分岐する例";
        summary.Cell("B19").FormulaA1 = "IF(設定!B5,\"税込\",\"税抜\")";
        // A formula that uses an error value: the preview shows #DIV/0! and links back to B15.
        summary.Cell("A20").Value = "エラーを参照する例";
        summary.Cell("B20").FormulaA1 = "IFERROR(B15*2,0)";
        // INDIRECT whose address is joined from a cell's text: the preview follows the saved values.
        summary.Cell("A21").Value = "セルの文字で参照先を決める例";
        summary.Cell("B21").FormulaA1 = "INDIRECT(\"'\"&設定!B7&\"'!E5\")";
        summary.Cell("A22").Value = "非表示シートを参照する例";
        summary.Cell("B22").FormulaA1 = "B3-作業用!B3";
        summary.Cell("A24").Value = "IFの入れ子と真偽の参照";
        summary.Cell("B24").FormulaA1 = "IF(設定!B5,IF(設定!B8,'売上明細'!E4,'売上明細'!E5),'売上明細'!E6)";
        summary.Cell("A25").Value = "IFの条件が未取得";
        summary.Cell("B25").FormulaA1 = "IF(設定!B6,'売上明細'!E4,'売上明細'!E6)";
        // A row hidden in Excel: the viewer hides it too, and the arrows pass over it.
        settings.Cell("A9").Value = "Excelで非表示の行";
        settings.Cell("B9").Value = "非表示";
        settings.Row(9).Hide();
        settings.Cell("A10").Value = "（上の9行目はExcelで非表示）";
        settings.Cell("A6").Value = "保存結果がない数式の例";
        settings.Cell("B6").FormulaA1 = "B3+1";
        summary.Range("B3:B13").Style.NumberFormat.Format = "#,##0";
        summary.Cell("B18").Style.NumberFormat.Format = "#,##0";
        Widths(book);
        Colours(summary, sales, settings, work);
        Fonts(summary, settings, work);
        Conditionals(sales);
        book.SaveAs(path, new SaveOptions { EvaluateFormulasBeforeSaving = true });
        ApplyReadOnlyExamples(path);
    }

    private static void ApplyReadOnlyExamples(string path)
    {
        // The sample's formula engine does not calculate the @ shorthand. Preserve the equivalent C7*D7 cache.
        using var document = SpreadsheetDocument.Open(path, true);
        var workbookPart = document.WorkbookPart!;
        var sales = FindWorksheet(workbookPart, "売上明細");
        var example = sales.Descendants<Cell>().Single(cell => cell.CellReference?.Value == "E7");
        example.CellFormula = new CellFormula("[@数量]*[@[単価（円）]]");
        sales.Save();

        // The sample's formula engine cannot evaluate INDIRECT either. Save what Excel would: B3 and 売上明細!E5.
        var summary = FindWorksheet(workbookPart, "集計");
        foreach (var (address, value) in new[] { ("B16", "11240"), ("B21", "3600") })
        {
            var cell = summary.Descendants<Cell>().Single(cell => cell.CellReference?.Value == address);
            cell.DataType = null;
            cell.CellValue = new CellValue(value);
        }
        summary.Descendants<Cell>().Single(cell => cell.CellReference?.Value == "B25").CellValue = null;
        summary.Save();

        // Keep this saved formula but deliberately omit its cached value for the demo.
        var settings = FindWorksheet(workbookPart, "設定");
        settings.Descendants<Cell>().Single(cell => cell.CellReference?.Value == "B6").CellValue = null;
        settings.Save();
    }

    private static Worksheet FindWorksheet(WorkbookPart workbook, string name)
    {
        var sheets = workbook.Workbook?.Sheets ?? throw new InvalidOperationException("サンプルのシート一覧がありません。");
        var sheet = sheets.Elements<Sheet>().Single(item => item.Name?.Value == name);
        return ((WorksheetPart)workbook.GetPartById(sheet.Id!.Value!)).Worksheet
            ?? throw new InvalidOperationException("サンプルのシートがありません: " + name);
    }

    /// <summary>
    /// Column widths that differ from column to column, so the viewer shows it restores them: wide label columns,
    /// narrow number columns, a hidden column and a sheet with its own default width.
    /// </summary>
    private static void Widths(XLWorkbook book)
    {
        var summary = book.Worksheet("集計");
        summary.Column("A").Width = 30;
        summary.Column("B").Width = 14;
        var sales = book.Worksheet("売上明細");
        sales.Column("A").Width = 12;
        sales.Column("B").Width = 10;
        sales.Column("C").Width = 7;
        sales.Columns("D:E").Width = 12;
        // An empty column hidden in Excel: the viewer leaves it out too.
        sales.Column("F").Hide();
        sales.Columns("G:I").Width = 9;
        var settings = book.Worksheet("設定");
        settings.Column("A").Width = 26;
        settings.Column("B").Width = 12;
        // No column of its own: the sheet's default width sets them all.
        book.Worksheet("作業用").ColumnWidth = 16;
        // Titles a little taller than the other rows.
        foreach (var sheet in book.Worksheets)
            sheet.Row(1).Height = 24;
    }

    /// <summary>
    /// Fills, font colours and bold as a workbook commonly uses them: headings, input cells in a theme colour,
    /// the total, an error and a muted note.
    /// </summary>
    private static void Colours(IXLWorksheet summary, IXLWorksheet sales, IXLWorksheet settings, IXLWorksheet work)
    {
        var header = sales.Range("A3:E3").Style;
        header.Font.Bold = true;
        header.Fill.BackgroundColor = XLColor.FromHtml("#1F4E78");
        header.Font.FontColor = XLColor.White;
        sales.Range("C4:D7").Style.Fill.BackgroundColor = XLColor.FromTheme(XLThemeColor.Accent1, 0.8);
        sales.Cell("G3").Style.Font.Bold = true;
        sales.Range("I4:I6").Style.Fill.BackgroundColor = XLColor.FromHtml("#FCE4D6");
        settings.Range("B3:B8").Style.Fill.BackgroundColor = XLColor.FromTheme(XLThemeColor.Accent1, 0.8);
        // An input box left empty: its fill shows though the cell has no value.
        settings.Cell("A11").Value = "空欄の入力欄";
        settings.Cell("B11").Style.Fill.BackgroundColor = XLColor.FromTheme(XLThemeColor.Accent1, 0.8);
        var total = summary.Range("A5:B5").Style;
        total.Font.Bold = true;
        total.Fill.BackgroundColor = XLColor.FromHtml("#FFF2CC");
        summary.Range("A15:B15").Style.Font.FontColor = XLColor.FromHtml("#C00000");
        // Negative numbers in red through the number format, as accounts often show them.
        summary.Range("B20:B22").Style.NumberFormat.Format = "#,##0;[Red]-#,##0";
        work.Range("A3:B3").Style.Font.FontColor = XLColor.FromTheme(XLThemeColor.Text1, 0.5);
    }

    /// <summary>
    /// Fonts and borders: larger titles, the totals boxed with a double line under the total, an input box drawn
    /// as a box, a note in italics, and a whole row filled as a band.
    /// </summary>
    private static void Fonts(IXLWorksheet summary, IXLWorksheet settings, IXLWorksheet work)
    {
        foreach (var sheet in new[] { summary, settings, work })
            sheet.Cell("A1").Style.Font.FontSize = 14;
        var totals = summary.Range("A3:B5").Style.Border;
        totals.OutsideBorder = XLBorderStyleValues.Thin;
        totals.InsideBorder = XLBorderStyleValues.Hair;
        summary.Range("A5:B5").Style.Border.BottomBorder = XLBorderStyleValues.Double;
        settings.Cell("B11").Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
        work.Range("A3:B3").Style.Font.Italic = true;
        // A band under the title, formatted on the whole row as Excel saves it, not on the row's cells.
        work.Row(2).Style.Fill.BackgroundColor = XLColor.FromHtml("#F2F2F2");
    }

    /// <summary>
    /// Conditional formats: large quantities in bold on green, and the subtotals in a colour scale from white to
    /// green.
    /// </summary>
    private static void Conditionals(IXLWorksheet sales)
    {
        sales.Range("C4:C7").AddConditionalFormat().WhenGreaterThan(10)
            .Fill.SetBackgroundColor(XLColor.FromHtml("#C6EFCE")).Font.SetBold(true);
        sales.Range("E4:E7").AddConditionalFormat().ColorScale()
            .LowestValue(XLColor.White).HighestValue(XLColor.FromHtml("#63BE7B"));
    }

    private static void Title(IXLWorksheet sheet, string value, string address)
    {
        var range = sheet.Range(address).Merge();
        range.FirstCell().Value = value;
        range.Style.Font.Bold = true;
        range.Style.Fill.BackgroundColor = XLColor.FromHtml("#E2F0D9");
    }
}
