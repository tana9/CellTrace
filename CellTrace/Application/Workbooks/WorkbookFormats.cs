using System.IO;

namespace CellTrace.Application.Workbooks;

/// <summary>The workbook file types CellTrace opens. Macros in .xlsm files are never run; only cells are read.</summary>
internal static class WorkbookFormats
{
    public static IReadOnlyList<string> Extensions { get; } = [".xlsx", ".xlsm"];

    /// <summary>For messages: ".xlsx / .xlsm".</summary>
    public static string Names { get; } = string.Join(" / ", Extensions);

    /// <summary>For the file pattern of an open dialog: "*.xlsx;*.xlsm".</summary>
    public static string Pattern { get; } = string.Join(";", Extensions.Select(e => "*" + e));

    public static bool IsSupported(string? path) =>
        path is not null && Extensions.Contains(Path.GetExtension(path), StringComparer.OrdinalIgnoreCase);
}
