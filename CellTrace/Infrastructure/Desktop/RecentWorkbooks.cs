using System.IO;
using System.Text.Json;
using CellTrace.Application.Desktop;

namespace CellTrace.Infrastructure.Desktop;

/// <summary>The most recently opened workbook paths, newest first, kept in the user's local app data.</summary>
internal sealed class RecentWorkbooks(string path) : IRecentWorkbooks
{
    public const int Capacity = 10;

    public static RecentWorkbooks Default { get; } = new(AppDataFolder.File("recent.json"));

    public IReadOnlyList<string> Load()
    {
        try
        {
            var saved = JsonSerializer.Deserialize<string[]>(File.ReadAllText(path)) ?? [];
            return Normalize(saved);
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or JsonException)
        {
            return [];
        }
    }

    public IReadOnlyList<string> Add(string workbookPath) => Save([workbookPath, .. Load()]);

    public IReadOnlyList<string> Remove(string workbookPath) =>
        Save(Load().Where(p => !string.Equals(p, workbookPath, StringComparison.OrdinalIgnoreCase)));

    public IReadOnlyList<string> Clear() => Save([]);

    private IReadOnlyList<string> Save(IEnumerable<string> paths)
    {
        var list = Normalize(paths);
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(path)!);
            File.WriteAllText(path, JsonSerializer.Serialize(list));
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            // The list is a convenience; keep it for this session only.
        }
        return list;
    }

    private static string[] Normalize(IEnumerable<string> paths) => paths
        .Where(p => !string.IsNullOrWhiteSpace(p) && Path.IsPathFullyQualified(p))
        .Distinct(StringComparer.OrdinalIgnoreCase)
        .Take(Capacity)
        .ToArray();
}
