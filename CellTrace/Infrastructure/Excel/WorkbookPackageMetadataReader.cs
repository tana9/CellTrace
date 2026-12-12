using System.IO;
using CellTrace.Domain.Workbooks;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace CellTrace.Infrastructure.Excel;

/// <summary>
/// What ClosedXML does not read, read from the package itself: each sheet's notes and comments, layout, gradient
/// fills and conditional formats, and the workbook's usual font, own table styles, calculation mode and links to
/// other workbooks.
/// </summary>
internal static class WorkbookPackageMetadataReader
{
    public static WorkbookPackageMetadata Read(Stream input, CancellationToken cancellationToken)
    {
        using var document = SpreadsheetDocument.Open(input, false);
        if (document.WorkbookPart is not { } workbook || workbook.Workbook?.Sheets is not { } sheets)
            return WorkbookPackageMetadata.Empty;
        var (fontName, fontSize) = ReadDefaultFont(workbook);
        var annotations = new ExcelAnnotations(workbook);
        var gradientStyles = ExcelGradientFills.StyleStops(workbook);
        var bySheet = new Dictionary<string, SheetMetadata>(SheetNameComparison.Comparer);
        foreach (var sheet in sheets.Elements<Sheet>())
        {
            if (sheet.Name?.Value is not { } name || sheet.Id?.Value is not { } relationship
                || !workbook.TryGetPartById(relationship, out var part) || part is not WorksheetPart worksheet)
                continue;
            bySheet[name] = worksheet.Worksheet is { } xml
                ? new(annotations.Read(worksheet), ExcelSheetLayouts.Read(xml, cancellationToken),
                    ExcelGradientFills.Cells(xml, gradientStyles, cancellationToken), ExcelConditionalFormats.Read(xml, workbook))
                : SheetMetadata.Empty with { Annotations = annotations.Read(worksheet) };
        }
        return new(bySheet, fontName, fontSize, ExcelCustomTableStyles.Read(workbook), SavedInManualCalculation(workbook),
            ExcelExternalLinks.Read(workbook));
    }

    /// <summary>Whether Excel was set to calculate only on request when the workbook was saved.</summary>
    private static bool SavedInManualCalculation(WorkbookPart workbook) =>
        workbook.Workbook?.CalculationProperties?.CalculationMode?.Value == CalculateModeValues.Manual;

    private static (string Name, double Size) ReadDefaultFont(WorkbookPart workbook)
    {
        var stylesheet = workbook.WorkbookStylesPart?.Stylesheet;
        var fontId = stylesheet?.CellStyleFormats?.Elements<CellFormat>().FirstOrDefault()?.FontId?.Value ?? 0;
        var font = stylesheet?.Fonts?.Elements<Font>().ElementAtOrDefault((int)fontId);
        return (font?.FontName?.Val?.Value ?? "Calibri", font?.FontSize?.Val?.Value ?? 11);
    }
}

internal sealed record WorkbookPackageMetadata(
    IReadOnlyDictionary<string, SheetMetadata> Sheets,
    string DefaultFontName,
    double DefaultFontSize,
    IReadOnlyDictionary<string, CustomTableStyle> TableStyles,
    bool ManualCalculation = false,
    IReadOnlyDictionary<int, ExternalWorkbookLink>? ExternalBooks = null)
{
    public static readonly WorkbookPackageMetadata Empty = new(
        new Dictionary<string, SheetMetadata>(), "Calibri", 11, new Dictionary<string, CustomTableStyle>());

    /// <summary>What was read for the sheet; nothing for a sheet the package does not describe.</summary>
    public SheetMetadata For(string sheet) => Sheets.GetValueOrDefault(sheet) ?? SheetMetadata.Empty;
}

/// <summary>What one sheet's part of the package says that ClosedXML does not read.</summary>
/// <param name="Gradients">The cells filled with a gradient, by address.</param>
internal sealed record SheetMetadata(
    SheetAnnotation[] Annotations, SheetLayout Layout, IReadOnlyDictionary<string, GradientStopColor[]>? Gradients,
    ConditionalRule[] Conditionals)
{
    public static readonly SheetMetadata Empty = new([], SheetLayout.Default, null, []);
}
