namespace CellTrace.Domain.Workbooks;

/// <summary>Excel treats sheet names that differ only in letter case as the same sheet.</summary>
internal static class SheetNameComparison
{
    public static StringComparer Comparer => StringComparer.OrdinalIgnoreCase;

    public static bool Same(string? first, string? second) => Comparer.Equals(first, second);
}
