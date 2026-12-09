using System.IO;
using Microsoft.Web.WebView2.Core;

namespace CellTrace.Presentation.WebView;

/// <summary>Serves the embedded viewer page, scripts and styles from a private origin; nothing else is reachable.</summary>
internal static class ViewerAssets
{
    public const string Origin = "https://celltrace.invalid/";
    public const string PageUrl = Origin + "Viewer.html";

    public static void Install(CoreWebView2 view)
    {
        view.AddWebResourceRequestedFilter(Origin + "*", CoreWebView2WebResourceContext.All,
            CoreWebView2WebResourceRequestSourceKinds.All);
        view.WebResourceRequested += Serve;
    }

    /// <summary>Maps a request to an embedded resource. Only flat, known file types are served.</summary>
    internal static bool TryResolve(string uri, out string resourceName, out string contentType)
    {
        var name = uri.StartsWith(Origin, StringComparison.Ordinal) ? uri[Origin.Length..] : "";
        contentType = Path.GetExtension(name) switch
        {
            ".html" when name == "Viewer.html" => "text/html; charset=utf-8",
            ".css" => "text/css; charset=utf-8",
            // The report bootstrap reads embedded report data; the app's viewer never loads it.
            ".js" when name != "report-bootstrap.js" => "text/javascript; charset=utf-8",
            _ => ""
        };
        resourceName = "CellTrace.Viewer." + name;
        return contentType.Length > 0 && name.All(ch => char.IsAsciiLetterOrDigit(ch) || ch is '.' or '-');
    }

    private static void Serve(object? sender, CoreWebView2WebResourceRequestedEventArgs args)
    {
        if (sender is not CoreWebView2 view)
            return;

        var resource = TryResolve(args.Request.Uri, out var resourceName, out var contentType)
            ? typeof(ViewerAssets).Assembly.GetManifestResourceStream(resourceName)
            : null;
        args.Response = resource is null
            ? view.Environment.CreateWebResourceResponse(null, 404, "Not Found", "Cache-Control: no-store")
            : view.Environment.CreateWebResourceResponse(resource, 200, "OK",
                $"Content-Type: {contentType}\r\nX-Content-Type-Options: nosniff\r\nCache-Control: no-store");
    }
}
