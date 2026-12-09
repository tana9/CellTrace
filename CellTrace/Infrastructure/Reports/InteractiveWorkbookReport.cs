using System.IO;
using System.Security.Cryptography;
using System.Text;
using System.Text.Encodings.Web;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Text.RegularExpressions;
using System.Text.Unicode;
using CellTrace.Domain.Workbooks;

namespace CellTrace.Infrastructure.Reports;

internal static partial class InteractiveWorkbookReport
{
    private const string DataId = "celltrace-report-data";
    private static readonly JsonSerializerOptions JsonOptions = new(JsonSerializerDefaults.Web)
    {
        // Workbook text must never end the data element: this encoder still escapes < > & ' ".
        // Only non-ASCII text is kept as is, so Japanese does not grow sixfold as \uXXXX.
        Encoder = JavaScriptEncoder.Create(UnicodeRanges.All),
        DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull
    };

    // PublicationOnly does not cache an exception, so one failed build cannot block every later export.
    private static readonly Lazy<(string Head, string Tail)> Template =
        new(BuildTemplate, LazyThreadSafetyMode.PublicationOnly);

    public static void Render(TextWriter writer, WorkbookSnapshot workbook, bool includeReview)
    {
        var sheets = workbook.Sheets.Select(sheet => sheet with
        {
            Tables = null,
            ReviewFindings = includeReview ? sheet.ReviewFindings : null,
            Cells = sheet.Cells.Where(cell => cell.Formula is not null || cell.Value is not null)
                .Select(cell => cell with { Annotations = null }).ToArray()
        }).ToArray();
        var snapshot = workbook with { FileName = Path.GetFileName(workbook.FileName), Sheets = sheets, Names = [] };

        var (head, tail) = Template.Value;
        writer.Write(head);
        writer.Write(JsonSerializer.Serialize(new { workbook = snapshot, includeReview }, JsonOptions));
        writer.Write(tail);
    }

    private static (string Head, string Tail) BuildTemplate()
    {
        var hashes = new List<string>();
        var styleHashes = new List<string>();
        var body = AssetTags().Replace(ReadAsset("Viewer.html"), match =>
        {
            if (match.Groups["css"].Success)
                return InlineAsset(match.Groups["css"].Value, "style", styleHashes);

            var script = match.Groups["js"].Value;
            return script is "workbook-drop.js" or "workbook-transfer.js" ? "" : InlineAsset(script, "script", hashes);
        });

        var bootstrap = InlineAsset("report-bootstrap.js", "script", hashes);
        var csp = $"<meta http-equiv=\"Content-Security-Policy\" content=\"default-src 'none'; style-src {string.Join(' ', styleHashes)}; script-src {string.Join(' ', hashes)}; img-src data:; base-uri 'none'; form-action 'none'\">";
        body = PolicyTag().Replace(body, _ => csp);
        body = body.Replace("<section id=\"welcome\" class=\"panel welcome\">",
            "<noscript><p>操作できるHTMLを表示するにはJavaScriptを有効にしてください。</p></noscript>" +
            "<section id=\"welcome\" class=\"panel welcome\" hidden>", StringComparison.Ordinal);
        var closing = body.LastIndexOf("</html>", StringComparison.Ordinal);
        if (closing < 0 || !body.Contains(csp, StringComparison.Ordinal))
            throw new IOException("操作できるHTMLのテンプレートが見つかりません。");

        return (body[..closing] + $"<script type=\"application/json\" id=\"{DataId}\">",
            "</script>" + bootstrap + body[closing..]);
    }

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
