using System.IO;
using System.Text.RegularExpressions;
using NUnit.Framework;

namespace CellTrace.Tests.Presentation;

public sealed partial class ViewerPolicyTests
{
    [Test]
    public void ContentPolicyAllowsTheDataImagesTheStylesheetUses()
    {
        // Icons are CSS masks drawn from data: images. Without img-src data: the policy hides them silently.
        var root = RepositoryRoot();
        var css = File.ReadAllText(Path.Combine(root, "CellTrace", "Presentation", "WebUi", "viewer.css"));
        var html = File.ReadAllText(Path.Combine(root, "CellTrace", "Presentation", "WebUi", "Viewer.html"));
        var csp = ContentSecurityPolicy().Match(html).Groups[1].Value;
        Assert.That(css, Does.Contain("url(\"data:image/"));
        Assert.That(csp, Does.Contain("img-src data:;"));
        Assert.That(csp, Does.Contain("default-src 'none'"));
    }

    private static string RepositoryRoot()
    {
        for (var folder = new DirectoryInfo(AppContext.BaseDirectory); folder is not null; folder = folder.Parent)
            if (File.Exists(Path.Combine(folder.FullName, "CellTrace.slnx")))
                return folder.FullName;
        throw new DirectoryNotFoundException("CellTrace.slnx が見つかりません。");
    }

    [GeneratedRegex("""http-equiv="Content-Security-Policy" content="([^"]+)">""")]
    private static partial Regex ContentSecurityPolicy();
}
