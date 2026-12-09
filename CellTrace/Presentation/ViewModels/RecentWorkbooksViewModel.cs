using CellTrace.Application.Desktop;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;

namespace CellTrace.Presentation.ViewModels;

/// <summary>The recently opened workbooks shown in the main window's menu, kept in step with the saved list.</summary>
internal sealed partial class RecentWorkbooksViewModel(IRecentWorkbooks store) : ObservableObject
{
    private readonly IRecentWorkbooks _store = store;

    /// <summary>Full paths, newest first.</summary>
    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(Entries), nameof(HasEntries))]
    public partial IReadOnlyList<string> Paths { get; private set; } = store.Load();

    public IReadOnlyList<RecentWorkbookEntry> Entries => [.. Paths.Select(path => new RecentWorkbookEntry(path))];

    public bool HasEntries => Paths.Count > 0;

    /// <summary>Moves a workbook that was just opened to the top.</summary>
    public void Add(string path) => Paths = _store.Add(path);

    /// <summary>Drops a workbook whose file is gone.</summary>
    public void Remove(string path) => Paths = _store.Remove(path);

    [RelayCommand]
    public void Clear() => Paths = _store.Clear();
}
