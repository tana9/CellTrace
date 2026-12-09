namespace CellTrace.Presentation;

internal sealed record WorkbookLoadError(string FileName, string Detail, string? PreviousFileName)
{
    public string Title => $"「{FileName}」を開けませんでした。";

    public string CurrentView => PreviousFileName is null
        ? "まだブックは開いていません。"
        : $"前のブック「{PreviousFileName}」を表示中です。";

    public string Status => "読み込めませんでした: " + Detail;
}
