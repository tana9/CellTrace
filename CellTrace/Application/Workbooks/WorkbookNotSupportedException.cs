namespace CellTrace.Application.Workbooks;

/// <summary>A workbook CellTrace refuses on purpose. The message is written for the user, in Japanese.</summary>
internal sealed class WorkbookNotSupportedException(string message, Exception? innerException = null)
    : NotSupportedException(message, innerException)
{
    public static WorkbookNotSupportedException Corrupt(Exception? innerException = null) =>
        new("ファイルが壊れているか、Excelブック（.xlsx / .xlsm）ではありません。", innerException);
}
