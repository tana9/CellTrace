using CellTrace.Application.Workbooks;
using CommunityToolkit.Mvvm.ComponentModel;

namespace CellTrace.Presentation.ViewModels;

/// <summary>
/// Files dragged onto the main window: shows the drop cue while one supported workbook is over it, opens it when
/// dropped, and explains anything else.
/// </summary>
/// <param name="canOpen">Whether a workbook can be opened now.</param>
/// <param name="open">Opens a workbook file.</param>
/// <param name="report">Shows a status message.</param>
internal sealed partial class WorkbookDropViewModel(Func<bool> canOpen, Func<string, Task> open, Action<string> report)
    : ObservableObject, IFileDropTarget
{
    /// <summary>True while files that can be opened are dragged over the window.</summary>
    [ObservableProperty]
    public partial bool IsCueVisible { get; private set; }

    /// <summary>Whether a workbook is shown, so a drop replaces it. Set by the window's view model.</summary>
    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(CueText))]
    public partial bool HasWorkbook { get; set; }

    public string CueText => HasWorkbook ? "ここに Excel ブックをドロップして切り替え" : "ここに Excel ブックをドロップ";

    /// <summary>Files are dragged over the window: shows the drop cue and returns whether they can be dropped.</summary>
    /// <param name="paths">The dragged files, or null when the drag carries none.</param>
    public bool PreviewDrop(IReadOnlyList<string>? paths) =>
        IsCueVisible = canOpen() && DroppedWorkbook(paths) is not null;

    public void CancelDrop() => IsCueVisible = false;

    /// <summary>Opens a dropped workbook, or explains that only one supported workbook can be dropped.</summary>
    public Task DropAsync(IReadOnlyList<string>? paths)
    {
        IsCueVisible = false;
        if (!canOpen())
            return Task.CompletedTask;
        if (DroppedWorkbook(paths) is { } path)
            return open(path);
        ReportInvalid();
        return Task.CompletedTask;
    }

    /// <summary>Explains that only one supported workbook can be dropped; the viewer page reports its own drops here.</summary>
    public void ReportInvalid() => report($"Excel ブック（{WorkbookFormats.Names}）を1つ選んでください。");

    private static string? DroppedWorkbook(IReadOnlyList<string>? paths) =>
        paths is [var path] && WorkbookFormats.IsSupported(path) ? path : null;
}
