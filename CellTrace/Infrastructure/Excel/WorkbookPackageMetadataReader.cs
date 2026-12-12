using System.IO;
using CellTrace.Domain.Workbooks;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using Threads = DocumentFormat.OpenXml.Office2019.Excel.ThreadedComments;

namespace CellTrace.Infrastructure.Excel;

internal static class WorkbookPackageMetadataReader
{
    public static WorkbookPackageMetadata Read(Stream input, CancellationToken cancellationToken)
    {
        using var document = SpreadsheetDocument.Open(input, false);
        if (document.WorkbookPart is not { } workbook || workbook.Workbook?.Sheets is not { } sheets)
            return new(Array.Empty<SheetAnnotation>().ToLookup(a => a.Sheet),
                new Dictionary<string, SheetLayout>(SheetNameComparison.Comparer), "Calibri", 11,
                new Dictionary<string, IReadOnlyDictionary<string, GradientStopColor[]>>(SheetNameComparison.Comparer),
                new Dictionary<string, ConditionalRule[]>(SheetNameComparison.Comparer), new Dictionary<string, CustomTableStyle>());
        var (fontName, fontSize) = ReadDefaultFont(workbook);
        var people = workbook.WorkbookPersonParts
            .SelectMany(part => part.PersonList?.Elements<Threads.Person>() ?? [])
            .Where(person => person.Id?.Value is not null)
            .ToLookup(person => person.Id!.Value!, StringComparer.OrdinalIgnoreCase);
        var layouts = new Dictionary<string, SheetLayout>(SheetNameComparison.Comparer);
        var gradientStyles = ExcelGradientFills.StyleStops(workbook);
        var gradients = new Dictionary<string, IReadOnlyDictionary<string, GradientStopColor[]>>(SheetNameComparison.Comparer);
        var conditionals = new Dictionary<string, ConditionalRule[]>(SheetNameComparison.Comparer);

        var annotations = sheets.Elements<Sheet>().SelectMany(sheet =>
        {
            if (sheet.Name?.Value is not { } name || sheet.Id?.Value is not { } relationship
                || !workbook.TryGetPartById(relationship, out var part) || part is not WorksheetPart worksheet)
                return [];
            layouts[name] = worksheet.Worksheet is { } worksheetXml
                ? new(ReadColumnLayout(worksheetXml, cancellationToken), ReadRowLayout(worksheetXml, cancellationToken),
                    ReadLineFormats(worksheetXml, cancellationToken))
                : SheetLayout.Default;
            if (worksheet.Worksheet is { } gradientXml)
            {
                gradients[name] = ExcelGradientFills.Cells(gradientXml, gradientStyles, cancellationToken);
                conditionals[name] = ExcelConditionalFormats.Read(gradientXml, workbook);
            }
            return ReadSheet(name, worksheet, people);
        }).ToLookup(a => a.Sheet, SheetNameComparison.Comparer);
        return new(annotations, layouts, fontName, fontSize, gradients, conditionals, ExcelCustomTableStyles.Read(workbook));
    }

    private static (string Name, double Size) ReadDefaultFont(WorkbookPart workbook)
    {
        var stylesheet = workbook.WorkbookStylesPart?.Stylesheet;
        var fontId = stylesheet?.CellStyleFormats?.Elements<CellFormat>().FirstOrDefault()?.FontId?.Value ?? 0;
        var font = stylesheet?.Fonts?.Elements<Font>().ElementAtOrDefault((int)fontId);
        return (font?.FontName?.Val?.Value ?? "Calibri", font?.FontSize?.Val?.Value ?? 11);
    }

    private static SheetColumnLayout ReadColumnLayout(Worksheet worksheet, CancellationToken cancellationToken)
    {
        var sourceDefaultWidth = worksheet.SheetFormatProperties?.DefaultColumnWidth?.Value;
        var defaultWidth = sourceDefaultWidth ?? 8.43;
        var ranges = new List<ColumnWidthSnapshot>();
        var index = 0;
        foreach (var column in worksheet.Elements<Columns>().SelectMany(columns => columns.Elements<Column>())
                     .OrderBy(column => column.Min?.Value))
        {
            if ((index++ & 255) == 0)
                cancellationToken.ThrowIfCancellationRequested();

            var minimum = column.Min?.Value ?? 0;
            var maximum = column.Max?.Value ?? 0;
            if (minimum is 0 or > 16_384 || maximum < minimum)
                continue;

            var isHidden = column.Hidden?.Value ?? false;
            if (!isHidden && column.Width is null)
                continue;
            var firstColumn = (int)minimum;
            var lastColumn = (int)Math.Min(maximum, 16_384u);
            var width = column.Width?.Value ?? defaultWidth;
            if (!isHidden && width == defaultWidth)
                continue;

            if (ranges.Count > 0
                && ranges[^1].LastColumn + 1 == firstColumn
                && ranges[^1].Width == width
                && ranges[^1].IsHidden == isHidden)
            {
                ranges[^1] = ranges[^1] with { LastColumn = lastColumn };
            }
            else
            {
                ranges.Add(new(firstColumn, lastColumn, width, isHidden));
            }
        }

        return new(defaultWidth, sourceDefaultWidth is not null, [.. ranges]);
    }

    /// <summary>
    /// The rows Excel saved with a height of their own or hidden, in runs. A row Excel sizes to its text has no
    /// custom height and keeps the default, as the viewer does not size rows to their text.
    /// </summary>
    private static SheetRowLayout ReadRowLayout(Worksheet worksheet, CancellationToken cancellationToken)
    {
        var format = worksheet.SheetFormatProperties;
        var defaultHeight = format?.DefaultRowHeight?.Value is > 0 and var saved ? saved : 15;
        var ranges = new List<RowHeightSnapshot>();
        var index = 0;
        foreach (var row in worksheet.GetFirstChild<SheetData>()?.Elements<Row>() ?? [])
        {
            if ((index++ & 1023) == 0)
                cancellationToken.ThrowIfCancellationRequested();

            var rowIndex = row.RowIndex?.Value ?? 0;
            if (rowIndex is 0 or > 1_048_576)
                continue;
            var isHidden = row.Hidden?.Value ?? false;
            var height = row.CustomHeight?.Value == true && row.Height?.Value is > 0 and var custom ? custom : defaultHeight;
            if (!isHidden && height == defaultHeight)
                continue;

            var number = (int)rowIndex;
            if (ranges.Count > 0
                && ranges[^1].LastRow + 1 == number
                && ranges[^1].Height == height
                && ranges[^1].IsHidden == isHidden)
            {
                ranges[^1] = ranges[^1] with { LastRow = number };
            }
            else
            {
                ranges.Add(new(number, number, height, isHidden));
            }
        }

        return new(defaultHeight, [.. ranges]);
    }

    /// <summary>
    /// The rows and columns formatted as a whole, in runs that share one cell format. Excel saves such a format on
    /// the row or column rather than on each of its cells, so empty cells there have no format of their own.
    /// </summary>
    private static SheetLineFormats ReadLineFormats(Worksheet worksheet, CancellationToken cancellationToken)
    {
        var rows = new List<LineFormat>();
        var index = 0;
        foreach (var row in worksheet.GetFirstChild<SheetData>()?.Elements<Row>() ?? [])
        {
            if ((index++ & 1023) == 0)
                cancellationToken.ThrowIfCancellationRequested();
            var rowIndex = row.RowIndex?.Value ?? 0;
            if (row.CustomFormat?.Value != true || row.StyleIndex?.Value is not { } style || style == 0
                || rowIndex is 0 or > 1_048_576)
                continue;
            Extend(rows, (int)rowIndex, (int)rowIndex, style);
        }
        var columns = new List<LineFormat>();
        foreach (var column in worksheet.Elements<Columns>().SelectMany(c => c.Elements<Column>()).OrderBy(c => c.Min?.Value))
        {
            var minimum = column.Min?.Value ?? 0;
            var maximum = column.Max?.Value ?? 0;
            if (column.Style?.Value is not { } style || style == 0 || minimum is 0 or > 16_384 || maximum < minimum)
                continue;
            Extend(columns, (int)minimum, (int)Math.Min(maximum, 16_384u), style);
        }
        return new([.. rows], [.. columns]);
    }

    private static void Extend(List<LineFormat> runs, int first, int last, uint style)
    {
        if (runs.Count > 0 && runs[^1].Last + 1 == first && runs[^1].StyleIndex == style)
            runs[^1] = runs[^1] with { Last = last };
        else
            runs.Add(new(first, last, style));
    }

    private static IEnumerable<SheetAnnotation> ReadSheet(
        string sheet, WorksheetPart part, ILookup<string, Threads.Person> people)
    {
        var threaded = ReadThreadedComments(sheet, part, people);
        // Modern Excel can store a compatibility note for a threaded comment at the same address.
        var threadedAddresses = threaded.Select(c => c.Address).ToHashSet(StringComparer.OrdinalIgnoreCase);
        return [.. threaded, .. ReadNotes(sheet, part).Where(note => !threadedAddresses.Contains(note.Address))];
    }

    /// <summary>The sheet's threaded comments, each thread's first comment before its replies.</summary>
    private static SheetAnnotation[] ReadThreadedComments(
        string sheet, WorksheetPart part, ILookup<string, Threads.Person> people) =>
        [.. part.WorksheetThreadedCommentsParts
            .SelectMany(p => p.ThreadedComments?.Elements<Threads.ThreadedComment>() ?? [])
            .Select(comment => new
            {
                Address = NormalizeAddress(comment.Ref?.Value),
                Body = comment.ThreadedCommentText?.InnerText,
                Author = comment.PersonId?.Value is { } id ? people[id].FirstOrDefault()?.DisplayName?.Value : null,
                IsReply = !string.IsNullOrEmpty(comment.ParentId?.Value)
            })
            .Where(c => c.Address is not null && c.Body is not null)
            .OrderBy(c => c.IsReply)
            .Select(c => new SheetAnnotation(sheet, c.Address!, new(AnnotationKind.Comment, c.Author, c.Body!, c.IsReply)))];

    /// <summary>The sheet's notes (Excel's older comments).</summary>
    private static IEnumerable<SheetAnnotation> ReadNotes(string sheet, WorksheetPart part)
    {
        if (part.WorksheetCommentsPart?.Comments is not { } legacy) yield break;
        var authors = legacy.Authors?.Elements<Author>().Select(a => a.InnerText).ToArray() ?? [];
        foreach (var note in legacy.CommentList?.Elements<Comment>() ?? [])
        {
            var address = NormalizeAddress(note.Reference?.Value);
            if (address is null || note.CommentText?.InnerText is not { } body)
                continue;
            var author = note.AuthorId?.Value is { } index && index < authors.Length ? authors[index] : null;
            yield return new(sheet, address, new(AnnotationKind.Note, author, body));
        }
    }

    private static string? NormalizeAddress(string? address) =>
        CellPoint.TryParse(address.AsSpan().Trim(), out var cell) ? cell.ToA1() : null;
}

internal sealed record WorkbookPackageMetadata(
    ILookup<string, SheetAnnotation> Annotations,
    IReadOnlyDictionary<string, SheetLayout> Layouts,
    string DefaultFontName,
    double DefaultFontSize,
    IReadOnlyDictionary<string, IReadOnlyDictionary<string, GradientStopColor[]>> Gradients,
    IReadOnlyDictionary<string, ConditionalRule[]> Conditionals,
    IReadOnlyDictionary<string, CustomTableStyle> TableStyles);

internal sealed record SheetLayout(SheetColumnLayout Columns, SheetRowLayout Rows, SheetLineFormats Formats)
{
    public static readonly SheetLayout Default = new(new(8.43, false, []), new(15, []), new([], []));
}

internal sealed record SheetLineFormats(LineFormat[] Rows, LineFormat[] Columns);

/// <summary>Rows or columns from First to Last that share the cell format numbered StyleIndex in the file.</summary>
internal sealed record LineFormat(int First, int Last, uint StyleIndex);

internal sealed record SheetColumnLayout(double DefaultWidth, bool DefaultWidthIsOpenXml, ColumnWidthSnapshot[] Widths);

internal sealed record SheetRowLayout(double DefaultHeight, RowHeightSnapshot[] Heights);

internal sealed record SheetAnnotation(string Sheet, string Address, CellAnnotation Content);
