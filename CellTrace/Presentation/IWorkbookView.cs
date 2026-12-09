using CellTrace.Domain.Workbooks;

namespace CellTrace.Presentation;

/// <summary>The surface that displays a workbook. The window's view model drives it without knowing about WebView2.</summary>
internal interface IWorkbookView
{
    /// <summary>Replaces the displayed workbook. Until it completes, the previous workbook stays on screen.</summary>
    Task ShowWorkbookAsync(WorkbookSnapshot workbook, Action<int, int>? progress, CancellationToken cancellationToken);
}
