using System.IO;
using CellTrace.Application.Workbooks;

namespace CellTrace.Presentation.ViewModels;

internal sealed record WorkbookLoadError(string FileName, string Detail, string? PreviousFileName)
{
    public string Title => $"「{FileName}」を開けませんでした。";

    public string CurrentView => PreviousFileName is null
        ? "まだブックは開いていません。"
        : $"前のブック「{PreviousFileName}」を表示中です。";

    public string Status => "読み込めませんでした: " + Detail;

    /// <summary>True when the failure was unexpected and written to the error log.</summary>
    public bool IsLogged { get; init; }

    public static WorkbookLoadError FromException(string fileName, Exception error, string? previousFileName) =>
        new(fileName, Describe(error), previousFileName) { IsLogged = IsUnexpected(error) };

    // Library exceptions are usually English and technical; explain the common causes in the user's terms.
    internal static string Describe(Exception error) => error switch
    {
        WorkbookNotSupportedException => error.Message,
        FileNotFoundException or DirectoryNotFoundException => "ファイルが見つかりません。移動または削除されていないか確認してください。",
        UnauthorizedAccessException => "ファイルを読む権限がありません。",
        InvalidDataException => WorkbookNotSupportedException.Corrupt().Message,
        IOException => "ファイルを読み込めませんでした。ネットワークやディスクの状態を確認してください。（詳細: " + error.Message + "）",
        _ => "予期しないエラーが発生しました。記録をログに残しました。（詳細: " + error.Message + "）"
    };

    /// <summary>Failures worth recording in the error log; the explained, everyday ones are not.</summary>
    internal static bool IsUnexpected(Exception error) => error is not (WorkbookNotSupportedException
        or FileNotFoundException or DirectoryNotFoundException or UnauthorizedAccessException or InvalidDataException);
}
