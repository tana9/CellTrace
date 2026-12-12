using CellTrace.Application.Workbooks;
using CellTrace.Domain.Workbooks;
using CellTrace.Presentation.WebView;
using NUnit.Framework;

namespace CellTrace.Tests.Presentation;

public sealed class FormulaReviewCacheTests
{
    [Test]
    public async Task ReviewsEachWorkbookOnceAndRetriesAfterAFailure()
    {
        var review = new CountingReview();
        var cache = new FormulaReviewCache(new ReviewWorkbook(review));
        var first = Workbook("一.xlsx");

        var payload = await cache.GetPayloadAsync(first);
        Assert.That(await cache.GetPayloadAsync(first), Is.EqualTo(payload));
        Assert.That(review.Scans, Is.EqualTo(1));

        await cache.GetPayloadAsync(Workbook("二.xlsx"));
        Assert.That(review.Scans, Is.EqualTo(2));

        review.Failure = new InvalidOperationException("scan failed");
        var failing = Workbook("三.xlsx");
        Assert.That(await cache.GetPayloadAsync(failing), Is.EqualTo("null"));
        review.Failure = null;
        Assert.That(await cache.GetPayloadAsync(failing), Is.Not.EqualTo("null"));
        Assert.That(review.Scans, Is.EqualTo(4));
    }

    [Test]
    public async Task AnswersARequestMadeDuringATransferOnceItSettles()
    {
        var sent = new List<int>();
        var responder = new FormulaReviewResponder(new FormulaReviewCache(new ReviewWorkbook(new CountingReview())),
            (revision, _) =>
            {
                sent.Add(revision);
                return Task.CompletedTask;
            });

        await responder.AnswerAsync();
        Assert.That(sent, Is.Empty, "nothing is shown yet");

        responder.BeginTransfer();
        await responder.AnswerAsync();
        Assert.That(sent, Is.Empty, "a request waits while a workbook is sent");
        await responder.EndTransfer(Workbook("一.xlsx"), 1);
        Assert.That(sent, Is.EqualTo([1]), "and is answered for the workbook the transfer settled on");

        await responder.AnswerAsync();
        Assert.That(sent, Is.EqualTo([1, 1]));
    }

    private static WorkbookSnapshot Workbook(string name) => new(name, [new("Sheet1", [], [])], []);

    private sealed class CountingReview : IFormulaReview
    {
        private int _scans;
        public int Scans => Volatile.Read(ref _scans);
        public Exception? Failure { get; set; }

        public FormulaReviewFinding[] Find(SheetSnapshot sheet)
        {
            Interlocked.Increment(ref _scans);
            return Failure is null ? [] : throw Failure;
        }
    }
}
