using System.Net;
using System.Security.Cryptography;
using System.Text;
using Markdig;
using Markdig.Renderers.Html;
using Markdig.Syntax;

if (args.Length is < 2 or > 3 || (args.Length == 3 && args[2] != "--check"))
{
    Console.Error.WriteLine("Usage: CellTrace.HelpGen <markdown> <html> [--check]");
    return 1;
}

var markdown = File.ReadAllText(args[0]).Replace("\r\n", "\n");
var pipeline = new MarkdownPipelineBuilder().UsePipeTables().DisableHtml().Build();
var document = Markdown.Parse(markdown, pipeline);
var toc = new StringBuilder();
var number = 0;
foreach (var heading in document.Descendants<HeadingBlock>())
{
    var id = $"section-{++number}";
    heading.GetAttributes().Id = id;
    if (heading.Level == 1)
        continue;
    var source = markdown[heading.Span.Start..(heading.Span.End + 1)];
    var label = WebUtility.HtmlEncode(Markdown.ToPlainText(source, pipeline).Trim());
    toc.AppendLine($"""<li class="level-{heading.Level}"><a href="#{id}">{label}</a></li>""");
}

var body = Markdown.ToHtml(document, pipeline).Replace("\r\n", "\n");
var css = ReadAsset("help.css");
var script = ReadAsset("help.js");
var scriptHash = Convert.ToBase64String(SHA256.HashData(Encoding.UTF8.GetBytes(script)));
var html = $$"""
    <!doctype html>
    <html lang="ja">
    <head>
      <meta charset="utf-8">
      <meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src 'unsafe-inline'; script-src 'sha256-{{scriptHash}}'">
      <meta name="viewport" content="width=device-width, initial-scale=1">
      <title>CellTrace 操作ガイド</title>
      <style>{{css}}</style>
    </head>
    <body>
      <header class="header">
        <strong>CellTrace ヘルプ</strong>
        <div class="search">
          <label for="help-search">ガイド内を検索</label>
          <input id="help-search" type="search" placeholder="キーワードを入力" autocomplete="off">
          <p id="search-status" role="status" aria-live="polite"></p>
        </div>
      </header>
      <div class="layout">
        <nav class="sidebar" aria-label="目次">
          <details open>
            <summary>目次</summary>
            <ol>{{toc}}</ol>
          </details>
        </nav>
        <main>
          <section id="search-results" aria-label="検索結果" hidden>
            <h1>検索結果</h1>
            <ol id="result-list"></ol>
          </section>
          <article id="guide">{{body}}</article>
        </main>
      </div>
      <script>{{script}}</script>
    </body>
    </html>
    """.Replace("\r\n", "\n") + "\n";

if (args.Length == 3)
{
    if (!File.Exists(args[1]) || File.ReadAllText(args[1]).Replace("\r\n", "\n") != html)
    {
        Console.Error.WriteLine("Help HTML is out of date. Run task help:build.");
        return 1;
    }

    Console.WriteLine("Help HTML is up to date.");
}
else
{
    Directory.CreateDirectory(Path.GetDirectoryName(Path.GetFullPath(args[1]))!);
    File.WriteAllText(args[1], html, new UTF8Encoding(false));
    Console.WriteLine($"Generated {args[1]}.");
}

return 0;

static string ReadAsset(string name)
{
    using var stream = typeof(Program).Assembly.GetManifestResourceStream($"CellTrace.HelpGen.{name}")
        ?? throw new InvalidOperationException($"Missing help asset: {name}");
    using var reader = new StreamReader(stream);
    return reader.ReadToEnd().Replace("\r\n", "\n");
}
