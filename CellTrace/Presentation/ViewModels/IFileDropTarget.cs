namespace CellTrace.Presentation.ViewModels;

/// <summary>Accepts files dragged from Explorer. The view reads the dragged paths and forwards them here.</summary>
internal interface IFileDropTarget
{
    /// <summary>Files are dragged over the target. Returns whether they can be dropped.</summary>
    /// <param name="paths">The dragged files, or null when the drag carries none.</param>
    bool PreviewDrop(IReadOnlyList<string>? paths);

    /// <summary>The drag left the target without dropping.</summary>
    void CancelDrop();

    Task DropAsync(IReadOnlyList<string>? paths);
}
