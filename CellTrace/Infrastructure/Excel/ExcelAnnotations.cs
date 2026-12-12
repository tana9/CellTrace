using CellTrace.Domain.Workbooks;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using Threads = DocumentFormat.OpenXml.Office2019.Excel.ThreadedComments;

namespace CellTrace.Infrastructure.Excel;

/// <summary>The notes and threaded comments of a workbook's sheets, with their authors' names.</summary>
internal sealed class ExcelAnnotations(WorkbookPart workbook)
{
    private readonly ILookup<string, Threads.Person> _people = workbook.WorkbookPersonParts
        .SelectMany(part => part.PersonList?.Elements<Threads.Person>() ?? [])
        .Where(person => person.Id?.Value is not null)
        .ToLookup(person => person.Id!.Value!, StringComparer.OrdinalIgnoreCase);

    /// <summary>The sheet's comments and notes; a note kept beside a comment at the same address is left out.</summary>
    public SheetAnnotation[] Read(WorksheetPart part)
    {
        var threaded = ReadThreadedComments(part);
        // Modern Excel can store a compatibility note for a threaded comment at the same address.
        var threadedAddresses = threaded.Select(c => c.Address).ToHashSet(StringComparer.OrdinalIgnoreCase);
        return [.. threaded, .. ReadNotes(part).Where(note => !threadedAddresses.Contains(note.Address))];
    }

    /// <summary>The sheet's threaded comments, each thread's first comment before its replies.</summary>
    private SheetAnnotation[] ReadThreadedComments(WorksheetPart part) =>
        [.. part.WorksheetThreadedCommentsParts
            .SelectMany(p => p.ThreadedComments?.Elements<Threads.ThreadedComment>() ?? [])
            .Select(comment => new
            {
                Address = NormalizeAddress(comment.Ref?.Value),
                Body = comment.ThreadedCommentText?.InnerText,
                Author = comment.PersonId?.Value is { } id ? _people[id].FirstOrDefault()?.DisplayName?.Value : null,
                IsReply = !string.IsNullOrEmpty(comment.ParentId?.Value)
            })
            .Where(c => c.Address is not null && c.Body is not null)
            .OrderBy(c => c.IsReply)
            .Select(c => new SheetAnnotation(c.Address!, new(AnnotationKind.Comment, c.Author, c.Body!, c.IsReply)))];

    /// <summary>The sheet's notes (Excel's older comments).</summary>
    private static IEnumerable<SheetAnnotation> ReadNotes(WorksheetPart part)
    {
        if (part.WorksheetCommentsPart?.Comments is not { } legacy) yield break;
        var authors = legacy.Authors?.Elements<Author>().Select(a => a.InnerText).ToArray() ?? [];
        foreach (var note in legacy.CommentList?.Elements<Comment>() ?? [])
        {
            var address = NormalizeAddress(note.Reference?.Value);
            if (address is null || note.CommentText?.InnerText is not { } body)
                continue;
            var author = note.AuthorId?.Value is { } index && index < authors.Length ? authors[index] : null;
            yield return new(address, new(AnnotationKind.Note, author, body));
        }
    }

    private static string? NormalizeAddress(string? address) =>
        CellPoint.TryParse(address.AsSpan().Trim(), out var cell) ? cell.ToA1() : null;
}

internal sealed record SheetAnnotation(string Address, CellAnnotation Content);
