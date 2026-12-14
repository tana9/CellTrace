using CellTrace.Presentation.Views;
using NUnit.Framework;

namespace CellTrace.Tests.Presentation;

public sealed class HelpDocumentTests
{
    [Test]
    public void LoadsTheBundledGuideAsHtml()
    {
        var html = HelpDocument.Load();

        Assert.That(html, Does.Contain("<h1 id=\"section-1\">CellTrace 操作ガイド</h1>"));
        Assert.That(html, Does.Contain("<a href=\"#section-3\">ブックを開く</a>"));
        Assert.That(html, Does.Contain("<h2 id=\"section-3\">ブックを開く</h2>"));
        Assert.That(html, Does.Contain("<table>"));
        Assert.That(html, Does.Contain("F1"));
        Assert.That(html, Does.Contain("default-src 'none'"));
    }
}
