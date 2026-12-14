using CellTrace.Application.Viewer;
using CellTrace.Application.Workbooks;
using Microsoft.Web.WebView2.Core;

namespace CellTrace.Presentation.WebView;

/// <summary>Turns the viewer page's messages into events. Messages from anywhere but the viewer page are ignored.</summary>
internal sealed class ViewerMessages
{
    /// <summary>A supported workbook was dropped onto the page.</summary>
    public event Action<string>? WorkbookDropped;

    /// <summary>Something other than one supported workbook was dropped onto the page.</summary>
    public event Action? InvalidDrop;

    /// <summary>The page asks for the formula review of the shown workbook.</summary>
    public event Action? FormulaReviewRequested;

    public event Action? HelpRequested;

    public void Attach(CoreWebView2 view) => view.WebMessageReceived += Receive;

    private void Receive(object? sender, CoreWebView2WebMessageReceivedEventArgs args)
    {
        if (!string.Equals(args.Source, ViewerAssets.PageUrl, StringComparison.Ordinal))
            return;

        var message = args.WebMessageAsJson;
        if (message == $"\"{ViewerCommands.FormulaReview}\"")
            FormulaReviewRequested?.Invoke();
        else if (message == $"\"{ViewerCommands.Help}\"")
            HelpRequested?.Invoke();
        else if (message == $"\"{ViewerCommands.InvalidDrop}\"")
            InvalidDrop?.Invoke();
        else if (message == $"\"{ViewerCommands.WorkbookDrop}\""
            && args.AdditionalObjects is { Count: 1 } objects
            && objects[0] is CoreWebView2File file
            // Accept only the path supplied by WebView2 for a user-dropped file, never a JSON path.
            && WorkbookFormats.IsSupported(file.Path))
            WorkbookDropped?.Invoke(file.Path);
    }
}
