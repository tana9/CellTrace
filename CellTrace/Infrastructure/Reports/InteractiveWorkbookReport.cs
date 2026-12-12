using System.IO;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using CellTrace.Application.Viewer;
using CellTrace.Application.Workbooks;
using CellTrace.Domain.Workbooks;

namespace CellTrace.Infrastructure.Reports;

internal static partial class InteractiveWorkbookReport
{
    private const string DataId = "celltrace-report-data";
    // PublicationOnly does not cache an exception, so one failed build cannot block every later export.
    private static readonly Lazy<(byte[] Head, byte[] Tail)> Template =
        new(BuildTemplate, LazyThreadSafetyMode.PublicationOnly);

    /// <summary>Writes the viewer page with <paramref name="workbook"/> embedded as it is given.</summary>
    /// <param name="includeReview">Whether the page shows the formula review panel.</param>
    /// <param name="startCell">The cell the page opens on with its reference tree; none for the first sheet.</param>
    public static void Render(Stream stream, WorkbookSnapshot workbook, bool includeReview, ReportStartCell? startCell = null)
    {
        var (head, tail) = Template.Value;
        stream.Write(head);
        JsonSerializer.Serialize(stream, new InteractiveReportPayload(workbook, includeReview, startCell), WorkbookWireJson.Options);
        stream.Write(tail);
    }

    private static (byte[] Head, byte[] Tail) BuildTemplate()
    {
        var hashes = new List<string>();
        var styleHashes = new List<string>();
        var shell = ReadAsset("Viewer.html").Replace("<html lang=\"ja\">", "<html lang=\"ja\" class=\"celltrace-report\">", StringComparison.Ordinal);
        var body = InlineAssets(shell, hashes, styleHashes);
        var bootstrap = InlineAsset("report-bootstrap.js", "script", hashes);
        var csp = ContentSecurityPolicy(hashes, styleHashes);
        body = ShowNoScriptNotice(PolicyTag().Replace(body, _ => csp));
        var closing = body.LastIndexOf("</html>", StringComparison.Ordinal);
        if (closing < 0 || !body.Contains(csp, StringComparison.Ordinal))
            throw new IOException("操作できるHTMLのテンプレートが見つかりません。");

        return (Encoding.UTF8.GetBytes(body[..closing] + $"<script type=\"application/json\" id=\"{DataId}\">"),
            Encoding.UTF8.GetBytes("</script>" + bootstrap + body[closing..]));
    }

    /// <summary>
    /// Puts each stylesheet and script into the page itself. The app-only scripts for dropping and receiving
    /// a workbook are left out: a report carries its workbook.
    /// </summary>
    private static string InlineAssets(string shell, List<string> hashes, List<string> styleHashes) =>
        AssetTags().Replace(shell, match =>
        {
            if (match.Groups["css"].Success)
                return InlineAsset(match.Groups["css"].Value, "style", styleHashes);

            var script = match.Groups["js"].Value;
            return script is "workbook-drop.js" or "workbook-transfer.js" ? "" : InlineAsset(script, "script", hashes);
        });

    /// <summary>A policy that runs only the inlined scripts and styles and loads nothing from outside.</summary>
    private static string ContentSecurityPolicy(List<string> hashes, List<string> styleHashes) =>
        $"<meta http-equiv=\"Content-Security-Policy\" content=\"default-src 'none'; style-src {string.Join(' ', styleHashes)}; script-src {string.Join(' ', hashes)}; img-src data:; base-uri 'none'; form-action 'none'\">";

    /// <summary>Hides the app's welcome screen and explains instead that the report needs JavaScript.</summary>
    private static string ShowNoScriptNotice(string body) =>
        body.Replace("<section id=\"welcome\" class=\"panel welcome\">",
            "<noscript><p>操作できるHTMLを表示するにはJavaScriptを有効にしてください。</p></noscript>" +
            "<section id=\"welcome\" class=\"panel welcome\" hidden>", StringComparison.Ordinal);

    private static string InlineAsset(string name, string tag, List<string> hashes)
    {
        var content = ReadAsset(name);
        if (content.Contains($"</{tag}", StringComparison.OrdinalIgnoreCase))
            throw new IOException($"操作できるHTMLに {name} を埋め込めません。");
        hashes.Add($"'sha256-{Convert.ToBase64String(SHA256.HashData(Encoding.UTF8.GetBytes(content)))}'");
        return $"<{tag}>{content}</{tag}>";
    }

    private static string ReadAsset(string name)
    {
        using var asset = typeof(InteractiveWorkbookReport).Assembly.GetManifestResourceStream("CellTrace.Viewer." + name)
            ?? throw new IOException($"操作できるHTMLのリソースがありません: {name}");
        using var reader = new StreamReader(asset);
        return reader.ReadToEnd().ReplaceLineEndings("\n");
    }

    [GeneratedRegex("""<link rel="stylesheet" href="(?<css>[\w.-]+\.css)">|<script src="(?<js>[\w.-]+\.js)"></script>""", RegexOptions.CultureInvariant)]
    private static partial Regex AssetTags();

    [GeneratedRegex("""<meta http-equiv="Content-Security-Policy" content="[^"]*">""", RegexOptions.CultureInvariant)]
    private static partial Regex PolicyTag();
}
