using System.IO;
using System.Security.Cryptography;
using CellTrace.Domain.Workbooks;
using CellTrace.Infrastructure.Excel;
using ClosedXML.Excel;
using DocumentFormat.OpenXml.Packaging;
using NUnit.Framework;
using Threads = DocumentFormat.OpenXml.Office2019.Excel.ThreadedComments;

namespace CellTrace.Tests.Infrastructure;

public sealed class WorkbookAnnotationsTests
{
    [Test]
    public void ReadsNotesAndThreadsIncludingCommentOnlyCells()
    {
        var path = Path.Combine(Path.GetTempPath(), $"CellTrace-annotations-{Guid.NewGuid():N}.xlsx");
        try
        {
            using (var file = new XLWorkbook())
            {
                var a = file.AddWorksheet("A");
                var b = file.AddWorksheet("B");
                a.Cell("A1").Value = 9;
                a.Cell("A1").CreateComment().SetAuthor("Legacy user").AddText("Plain note\nSecond line");
                a.Cell("C4").CreateComment().SetAuthor("Legacy user").AddText("Blank cell");
                b.Cell("B3").CreateComment().SetAuthor("Legacy placeholder").AddText("Fallback");
                file.SaveAs(path);
            }
            using (var document = SpreadsheetDocument.Open(path, true))
            {
                const string personId = "{132E6D05-91DD-46E9-A689-55F629FCC4AF}";
                const string rootId = "{3D340781-B031-478F-A7AD-A0B71E89D62D}";
                var book = document.WorkbookPart!;
                var people = book.AddNewPart<WorkbookPersonPart>();
                people.PersonList = new Threads.PersonList(new Threads.Person { Id = personId, DisplayName = "Review user" });
                people.PersonList.Save();
                var sheet = book.Workbook!.Sheets!.Elements<DocumentFormat.OpenXml.Spreadsheet.Sheet>().Single(s => s.Name?.Value == "B");
                var worksheet = (WorksheetPart)book.GetPartById(sheet.Id!.Value!);
                var comments = worksheet.AddNewPart<WorksheetThreadedCommentsPart>();
                comments.ThreadedComments = new Threads.ThreadedComments(
                    new Threads.ThreadedComment(new Threads.ThreadedCommentText("Review <b>text</b>"))
                    { Ref = "B3", PersonId = personId, Id = rootId },
                    new Threads.ThreadedComment(new Threads.ThreadedCommentText("A reply"))
                    { Ref = "B3", PersonId = personId, Id = "{95475D75-42EB-4357-94E0-050263E3F945}", ParentId = rootId });
                comments.ThreadedComments.Save();
            }
            var before = SHA256.HashData(File.ReadAllBytes(path));
            var snapshot = new ClosedXmlWorkbookReader().Read(path);
            var a1 = snapshot.Sheets[0].Cells.Single(c => c.Address == "A1");
            var note = Enumerable.Single(a1.Annotations!);
            Assert.That((note.Kind, note.Author, note.Text.Replace("\r\n", "\n")), Is.EqualTo((AnnotationKind.Note, "Legacy user", "Plain note\nSecond line")));
            var blank = snapshot.Sheets[0].Cells.Single(c => c.Address == "C4");
            Assert.That(blank.ValueState, Is.EqualTo(CellValueState.Blank));
            Assert.That(Enumerable.Single(blank.Annotations!).Text, Is.EqualTo("Blank cell"));
            var thread = snapshot.Sheets[1].Cells.Single(c => c.Address == "B3");
            Assert.That(thread.Annotations!.Select(comment => (comment.Kind, comment.Author, comment.Text, comment.IsReply)),
                Is.EqualTo(new[]
                {
                    (AnnotationKind.Comment, "Review user", "Review <b>text</b>", false),
                    (AnnotationKind.Comment, "Review user", "A reply", true)
                }));
            Assert.That(SHA256.HashData(File.ReadAllBytes(path)), Is.EqualTo(before));
        }
        finally
        {
            if (File.Exists(path)) File.Delete(path);
        }
    }
}
