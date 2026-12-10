using System.IO;
using CellTrace.Domain.Workbooks;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using Threads = DocumentFormat.OpenXml.Office2019.Excel.ThreadedComments;

namespace CellTrace.Infrastructure.Excel;

internal static class WorkbookAnnotations
{
    public static ILookup<string, SheetAnnotation> Read(Stream input)
    {
        using var document = SpreadsheetDocument.Open(input, false);
        if (document.WorkbookPart is not { } workbook || workbook.Workbook?.Sheets is not { } sheets)
            return Array.Empty<SheetAnnotation>().ToLookup(a => a.Sheet);
        var people = workbook.WorkbookPersonParts
            .SelectMany(part => part.PersonList?.Elements<Threads.Person>() ?? [])
            .Where(person => person.Id?.Value is not null)
            .ToLookup(person => person.Id!.Value!, StringComparer.OrdinalIgnoreCase);

        return sheets.Elements<Sheet>().SelectMany(sheet =>
        {
            if (sheet.Name?.Value is not { } name || sheet.Id?.Value is not { } relationship
                || !workbook.TryGetPartById(relationship, out var part) || part is not WorksheetPart worksheet)
                return [];
            return ReadSheet(name, worksheet, people);
        }).ToLookup(a => a.Sheet, StringComparer.OrdinalIgnoreCase);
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

    private static string? NormalizeAddress(string? address)
    {
        if (address is null) return null;
        var text = address.AsSpan().Trim();
        var i = 0;
        var column = 0;
        while (i < text.Length && char.ToUpperInvariant(text[i]) is >= 'A' and <= 'Z')
        {
            if (i == 3) return null;
            column = column * 26 + (char.ToUpperInvariant(text[i++]) - 'A' + 1);
        }
        var row = text[i..];
        if (column is < 1 or > 16384 || row.IsEmpty || row.Length > 7 || row[0] is < '1' or > '9'
            || !uint.TryParse(row, System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out var value)
            || value > 1048576)
            return null;
        return text.ToString().ToUpperInvariant();
    }
}

internal sealed record SheetAnnotation(string Sheet, string Address, CellAnnotation Content);
