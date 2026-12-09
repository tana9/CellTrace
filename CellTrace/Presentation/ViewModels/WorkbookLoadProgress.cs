namespace CellTrace.Presentation.ViewModels;

internal sealed record WorkbookLoadProgress(string FileName, int? LoadedCells = null, int TotalCells = 0)
{
    public bool IsIndeterminate => LoadedCells is null || TotalCells == 0;

    public double Percent => IsIndeterminate ? 0 : Math.Clamp(100d * LoadedCells.GetValueOrDefault() / TotalCells, 0, 100);

    public string Title => LoadedCells is null ? "Excelを解析中…" : "画面を準備中…";

    public string Detail => LoadedCells is null
        ? "セルの値や数式、参照関係を読み取っています。"
        : TotalCells == 0 ? "シートを表示できるように準備しています。"
        : $"{LoadedCells:N0} / {TotalCells:N0} セル";

    public string Status => IsIndeterminate ? Title : $"{Title} {Detail}";
}
