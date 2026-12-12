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
                new Dictionary<string, SheetColumnLayout>(SheetNameComparison.Comparer), "Calibri", 11);
        var (fontName, fontSize) = ReadDefaultFont(workbook);
        var people = workbook.WorkbookPersonParts
            .SelectMany(part => part.PersonList?.Elements<Threads.Person>() ?? [])
            .Where(person => person.Id?.Value is not null)
            .ToLookup(person => person.Id!.Value!, StringComparer.OrdinalIgnoreCase);
        var columnLayouts = new Dictionary<string, SheetColumnLayout>(SheetNameComparison.Comparer);

        var annotations = sheets.Elements<Sheet>().SelectMany(sheet =>
        {
            if (sheet.Name?.Value is not { } name || sheet.Id?.Value is not { } relationship
                || !workbook.TryGetPartById(relationship, out var part) || part is not WorksheetPart worksheet)
                return [];
            columnLayouts[name] = worksheet.Worksheet is { } worksheetXml
                ? ReadColumnLayout(worksheetXml, cancellationToken)
                : new SheetColumnLayout(8.43, false, []);
            return ReadSheet(name, worksheet, people);
        }).ToLookup(a => a.Sheet, SheetNameComparison.Comparer);
        return new(annotations, columnLayouts, fontName, fontSize);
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
    IReadOnlyDictionary<string, SheetColumnLayout> ColumnLayouts,
    string DefaultFontName,
    double DefaultFontSize);

internal sealed record SheetColumnLayout(double DefaultWidth, bool DefaultWidthIsOpenXml, ColumnWidthSnapshot[] Widths);

internal sealed record SheetAnnotation(string Sheet, string Address, CellAnnotation Content);
