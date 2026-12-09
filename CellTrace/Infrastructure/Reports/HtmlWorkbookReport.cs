using System.IO;
using System.Net;
using CellTrace.Domain.Workbooks;

namespace CellTrace.Infrastructure.Reports;

internal sealed class HtmlWorkbookReport
{
    private readonly TextWriter output;
    private readonly WorkbookSnapshot workbook;
    private readonly ReportIndex index;

    internal HtmlWorkbookReport(TextWriter output, WorkbookSnapshot workbook)
    {
        this.output = output;
        this.workbook = IndirectReportReferences.IncludeSavedTargets(workbook);
        index = new(this.workbook);
    }

    internal void Render()
    {
        var targets = index.CollectTargets();
        output.WriteLine("""
            <!doctype html>
            <html lang="ja">
            <head>
            <meta charset="utf-8">
            <meta name="viewport" content="width=device-width, initial-scale=1">
            <meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src 'unsafe-inline'; base-uri 'none'; form-action 'none'">
            """);
        output.WriteLine($"<title>{Encode(workbook.FileName)} | CellTrace レポート</title>");
        output.WriteLine(Styles);
        output.WriteLine($"""
            </head>
            <body>
            <header id="top">
            <p class="brand">CELLTRACE / ブックレポート</p>
            <h1>{Encode(workbook.FileName)}</h1>
            <p>{workbook.Sheets.Length:N0} シート · {workbook.Sheets.Sum(CountCells):N0} セル · {workbook.Sheets.Sum(s => s.Cells.Count(c => c.Formula is not null)):N0} 数式</p>
            <p class="notice">値はブックに保存されていた内容です。数式の再計算はしていません。出力したシートの非表示行・列も含まれます。セルのメモ・コメントは含まれません。</p>
            </header>
            <nav aria-label="シート一覧">
            <h2>シート一覧</h2><ul>
            """);

        for (var i = 0; i < workbook.Sheets.Length; i++)
        {
            var sheet = workbook.Sheets[i];
            output.WriteLine($"<li><a href=\"#sheet-{i}\">{Encode(sheet.Name)}</a>{VisibilityBadge(sheet)} <small>{CountCells(sheet):N0} セル</small></li>");
        }

        output.WriteLine("</ul></nav><main>");
        for (var i = 0; i < workbook.Sheets.Length; i++)
            WriteSheet(workbook.Sheets[i], i, targets[i]);
        output.WriteLine("</main></body></html>");
    }

    private void WriteSheet(SheetSnapshot sheet, int number, HashSet<string> targets)
    {
        output.WriteLine($"""
            <section aria-labelledby="sheet-{number}" class="sheet">
            <div class="sheet-heading"><h2 id="sheet-{number}">{Encode(sheet.Name)}{VisibilityBadge(sheet)}</h2><a href="#top">シート一覧へ</a></div>
            """);
        var cells = sheet.Cells.Where(HasContent).ToDictionary(cell => cell.Address, StringComparer.OrdinalIgnoreCase);
        var addresses = cells.Keys.Concat(targets).Distinct(StringComparer.OrdinalIgnoreCase).OrderBy(ReportIndex.SortKey);
        var findings = (sheet.ReviewFindings ?? []).ToDictionary(f => f.Address, StringComparer.OrdinalIgnoreCase);
        if (cells.Count > 0 || targets.Count > 0)
        {
            output.WriteLine($"""
                <div class="table-wrap" tabindex="0" aria-label="{Encode(sheet.Name)} のセル一覧">
                <table>
                <thead><tr><th scope="col">セル</th><th scope="col">値</th><th scope="col">数式</th><th scope="col">参照元・要確認</th></tr></thead>
                <tbody>
                """);
            foreach (var address in addresses)
                WriteCell(number, address, cells.GetValueOrDefault(address), findings.GetValueOrDefault(address));
            output.WriteLine("</tbody></table></div>");
        }
        else
            output.WriteLine("<p class=\"muted\">値や数式のあるセルはありません。</p>");

        output.WriteLine("</section>");
    }

    private void WriteCell(int sheet, string address, CellSnapshot? cell, FormulaReviewFinding? finding)
    {
        var anchor = CellId(sheet, address);
        output.Write($"<tr id=\"{anchor}\"><th scope=\"row\"><a href=\"#{anchor}\">{Encode(address)}</a></th><td class=\"value\">");
        if (cell is null)
            output.Write("<span class=\"muted\">空欄</span>");
        else if (cell.ValueState == CellValueState.MissingCache)
            output.Write("<span class=\"muted\">保存値なし</span>");
        else
            output.Write(Encode(cell.FormattedValue ?? cell.Value));

        output.Write($"</td><td class=\"formula\"><code>{Encode(cell?.Formula)}</code></td><td>");
        if (cell?.Analysis is { } analysis)
            WriteAnalysis(analysis);

        if (finding is not null)
        {
            var reason = cell?.Formula is null ? "上下は数式、このセルは数値入力" : "上下と数式のパターンが異なります";
            output.Write($"<p class=\"warning\"><strong>要確認：</strong>{reason}<br>上下と同じパターンの式: <code>{Encode(finding.ExpectedFormula)}</code></p>");
        }
        output.WriteLine("</td></tr>");
    }

    private void WriteAnalysis(FormulaAnalysis analysis)
    {
        if (analysis.Refs.Length > 0)
        {
            output.Write("<ul class=\"refs\">");
            foreach (var reference in analysis.Refs)
                WriteReference(reference);
            output.Write("</ul>");
        }

        foreach (var warning in analysis.Warnings)
            output.Write($"<p class=\"warning\">{Encode(warning)}</p>");
    }

    private void WriteReference(FormulaReference reference)
    {
        output.Write("<li>");
        if (index.TryResolve(reference, out var targetSheet, out var address))
        {
            var label = $"{workbook.Sheets[targetSheet].Name}!{reference.Addr}";
            if (reference.Alias is not null)
                label = $"{reference.Alias} ({label})";

            output.Write($"<a href=\"#{CellId(targetSheet, address)}\">{Encode(label)}</a>");
            if (reference.R1 != reference.R2 || reference.C1 != reference.C2)
                output.Write(" <small>（範囲の先頭へ）</small>");
        }
        else if (reference.Literal is not null)
            output.Write($"{Encode(reference.Alias)} = <code>{Encode(reference.Literal)}</code>");
        else
            output.Write("<span class=\"muted\">出力対象外</span>");

        output.Write("</li>");
    }

    private static int CountCells(SheetSnapshot sheet) => sheet.Cells.Count(HasContent);
    private static bool HasContent(CellSnapshot cell) => cell.Formula is not null || cell.Value is not null;
    private static string CellId(int sheet, string address) => $"cell-{sheet}-{Encode(address)}";
    private static string Encode(string? text) => WebUtility.HtmlEncode(text ?? "");
    private static string VisibilityBadge(SheetSnapshot sheet) =>
        sheet.IsHidden ? " <span class=\"badge\">非表示</span>" : "";

    private const string Styles = """
        <style>
        :root { color-scheme:light; font:15px/1.55 system-ui,sans-serif; color:#172c24; background:#f4f8f6 }
        body { width:min(94%,76rem); margin:2.5rem auto; }
        header,nav,section { background:#fff; border:1px solid #cddcd4; border-radius:.75rem; padding:1.25rem; margin-block:1rem }
        h1,h2,p,ul { margin-block:0 .55rem; overflow-wrap:anywhere }
        h1 { font-size:clamp(1.35rem,4vw,2.1rem) }
        h2 { font-size:1.15rem }
        a { color:#075c95; text-underline-offset:.16em }
        a:focus-visible, .table-wrap:focus-visible { outline:2px solid #075c95; outline-offset:2px }
        .brand { color:#225a43; font-size:.8rem; font-weight:700; letter-spacing:.09em }
        .notice { background:#eef5f1; padding:.65rem .8rem; border-radius:.4rem }
        .sheet-heading { display:flex; justify-content:space-between; align-items:baseline; gap:1rem; flex-wrap:wrap }
        nav ul { display:flex; flex-wrap:wrap; gap:.5rem 1.25rem; padding:0; list-style:none }
        .table-wrap { overflow-x:auto }
        table { width:100%; border-collapse:collapse; table-layout:fixed; min-width:32rem; font-size:.92rem }
        th,td { border-bottom:1px solid #e0eae4; padding:.55rem .65rem; text-align:left; vertical-align:top; overflow-wrap:anywhere }
        thead { background:#ebf3ee }
        th:first-child { width:4.5rem }
        th:nth-child(2) { width:24% }
        th:nth-child(3) { width:30% }
        td.value,code { white-space:pre-wrap }
        code { color:#234237 }
        .refs { padding-left:1.1rem }
        .warning { color:#6c4000; background:#fff5dd; border-left:3px solid #dfaa49; padding:.18rem .45rem; margin-top:.35rem }
        .badge { font-size:.72rem; padding:.12rem .35rem; border-radius:.25rem; background:#edf0ee }
        .muted,small { color:#53645b }
        :target { outline:2px solid #198157; outline-offset:-2px; background-color:#e9fbec }
        @media print {
          body { width:auto; margin:0 }
          header,nav,section { border:0; padding:.3rem }
          table { min-width:0 }
          thead { display:table-header-group }
          tr { break-inside:avoid }
        }
        </style>
        """;
}
