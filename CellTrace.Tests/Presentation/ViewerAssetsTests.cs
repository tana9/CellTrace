using CellTrace.Presentation.WebView;
using Xunit;

namespace CellTrace.Tests.Presentation;

public sealed class ViewerAssetsTests
{
    [Theory]
    [InlineData("Viewer.html", "text/html; charset=utf-8")]
    [InlineData("viewer.css", "text/css; charset=utf-8")]
    [InlineData("viewer.js", "text/javascript; charset=utf-8")]
    public void ServesKnownViewerFiles(string name, string contentType)
    {
        Assert.True(ViewerAssets.TryResolve(ViewerAssets.Origin + name, out var resource, out var type));
        Assert.Equal("CellTrace.Viewer." + name, resource);
        Assert.Equal(contentType, type);
        Assert.NotNull(typeof(ViewerAssets).Assembly.GetManifestResourceStream(resource));
    }

    [Theory]
    [InlineData("https://celltrace.invalid/report-bootstrap.js")] // report-only script
    [InlineData("https://celltrace.invalid/Other.html")]
    [InlineData("https://celltrace.invalid/sub/viewer.js")]
    [InlineData("https://celltrace.invalid/..%2Fviewer.js")]
    [InlineData("https://celltrace.invalid/viewer.js?x=1")]
    [InlineData("https://celltrace.invalid/image.png")]
    [InlineData("https://example.com/viewer.js")]
    public void RefusesAnythingElse(string uri) =>
        Assert.False(ViewerAssets.TryResolve(uri, out _, out _));
}
