namespace CellTrace.Application.Desktop;

/// <summary>The most recently opened workbook paths, newest first.</summary>
internal interface IRecentWorkbooks
{
    IReadOnlyList<string> Load();

    /// <summary>Puts the path first and returns the updated list.</summary>
    IReadOnlyList<string> Add(string workbookPath);

    IReadOnlyList<string> Remove(string workbookPath);

    IReadOnlyList<string> Clear();
}
