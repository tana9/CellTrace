using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace CellTrace.Infrastructure.Excel;

/// <summary>The workbook's own table styles, read from the file: each part of a table and the format it gives.</summary>
internal static class ExcelCustomTableStyles
{
    public static IReadOnlyDictionary<string, CustomTableStyle> Read(WorkbookPart workbook)
    {
        var stylesheet = workbook.WorkbookStylesPart?.Stylesheet;
        var formats = stylesheet?.DifferentialFormats?.Elements<DifferentialFormat>()
            .Select(ExcelConditionalFormats.Format).ToArray() ?? [];
        var styles = new Dictionary<string, CustomTableStyle>(StringComparer.OrdinalIgnoreCase);
        foreach (var style in stylesheet?.TableStyles?.Elements<TableStyle>() ?? [])
        {
            if (style.Name?.Value is not { } name)
                continue;
            var parts = new Dictionary<TableStyleValues, TablePart>();
            foreach (var element in style.Elements<TableStyleElement>())
                if (element.Type?.Value is { } type && element.FormatId?.Value is { } id && id < formats.Length)
                    parts[type] = new(formats[id], (int)Math.Max(1, element.Size?.Value ?? 1));
            styles[name] = new(parts);
        }
        return styles;
    }
}

/// <summary>A part of a custom table style: its format and, for a stripe, how many rows or columns it spans.</summary>
internal sealed record TablePart(ConditionalFormat Format, int Size);

/// <summary>A custom table style: the format of each part it sets.</summary>
internal sealed record CustomTableStyle(IReadOnlyDictionary<TableStyleValues, TablePart> Parts);
