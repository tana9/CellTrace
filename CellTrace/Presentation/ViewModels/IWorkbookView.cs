using CellTrace.Application.Viewer;
using CellTrace.Application.Workbooks;
using CellTrace.Domain.Workbooks;

namespace CellTrace.Presentation.ViewModels;

/// <summary>
/// The surface that displays a workbook. The window's view model drives it without knowing about WebView2: a surface
/// that cannot do what is asked, such as one that has closed, throws <see cref="WorkbookViewException"/>.
/// </summary>
internal interface IWorkbookView
{
    /// <summary>Replaces the displayed workbook. Until it completes, the previous workbook stays on screen.</summary>
    /// <param name="keepPosition">The same file was read again: stay on the current sheet and cell if they still exist.</param>
    Task ShowWorkbookAsync(WorkbookSnapshot workbook, Action<int, int>? progress, bool keepPosition,
        CancellationToken cancellationToken);

    /// <summary>
    /// Moves to the previous (negative step) or next sheet and puts the keyboard focus on it.
    /// Returns whether the sheet changed.
    /// </summary>
    Task<bool> SwitchSheetAsync(int step);

    /// <summary>The selected cell, or none while no workbook shows.</summary>
    Task<ReportStartCell?> SelectedCellAsync();
}

/// <summary>The workbook view could not do what was asked; the reason is the inner exception.</summary>
internal sealed class WorkbookViewException(Exception inner) : Exception(inner.Message, inner);
