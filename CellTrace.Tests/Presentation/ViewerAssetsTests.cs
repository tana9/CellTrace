using CellTrace.Presentation.WebView;
using NUnit.Framework;

namespace CellTrace.Tests.Presentation;

public sealed class ViewerAssetsTests
{
    [TestCase("Viewer.html", "text/html; charset=utf-8")]
    [TestCase("viewer.css", "text/css; charset=utf-8")]
    [TestCase("viewer.js", "text/javascript; charset=utf-8")]
    public void ServesKnownViewerFiles(string name, string contentType)
    {
        Assert.That(ViewerAssets.TryResolve(ViewerAssets.Origin + name, out var resource, out var type), Is.True);
        Assert.That(resource, Is.EqualTo("CellTrace.Viewer." + name));
        Assert.That(type, Is.EqualTo(contentType));
        Assert.That(typeof(ViewerAssets).Assembly.GetManifestResourceStream(resource), Is.Not.Null);
    }

    [TestCase("https://celltrace.invalid/report-bootstrap.js")] // report-only script
    [TestCase("https://celltrace.invalid/Other.html")]
    [TestCase("https://celltrace.invalid/sub/viewer.js")]
    [TestCase("https://celltrace.invalid/..%2Fviewer.js")]
    [TestCase("https://celltrace.invalid/viewer.js?x=1")]
    [TestCase("https://celltrace.invalid/image.png")]
    [TestCase("https://example.com/viewer.js")]
    public void RefusesAnythingElse(string uri) =>
        Assert.That(ViewerAssets.TryResolve(uri, out _, out _), Is.False);
}
