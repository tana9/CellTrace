using System.IO;
using System.Text.Json;
using System.Text.Json.Serialization;
using CellTrace.Application.Workbooks;
using CellTrace.Domain.Workbooks;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.Wpf;

namespace CellTrace.Presentation.WebView;

internal sealed class WorkbookWebView(WebView2 control, ReviewWorkbook review) : IDisposable
{
    private const string Origin = "https://celltrace.invalid/";
    private const string PageUrl = Origin + "Viewer.html";
    private const int MaximumPayloadLength = 16_000_000;
    private static readonly JsonSerializerOptions JsonOptions = new(JsonSerializerDefaults.Web)
    {
        DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull
    };

    private WorkbookSnapshot? workbook;
    private int revision;
    private Task<string>? reviewJson;
    private bool disposed;

    public event Action<string>? WorkbookDropped;
    public event Action? InvalidDrop;

    public async Task InitializeAsync()
    {
        await control.EnsureCoreWebView2Async();
        var view = control.CoreWebView2;
        ConfigureLocalViewer(view);
        await NavigateAsync(view);
        if (await view.ExecuteScriptAsync("typeof window.loadWorkbook") != "\"function\"")
        {
            throw new InvalidOperationException("参照ビューを初期化できません。");
        }
    }

    public async Task ShowWorkbookAsync(WorkbookSnapshot workbook)
    {
        var json = await Task.Run(() => Serialize(workbook));
        var nextRevision = revision + 1;
        var result = await control.CoreWebView2.ExecuteScriptAsync($"window.loadWorkbook({json},{nextRevision})");
        if (result != "true")
        {
            throw new InvalidOperationException("シートの表示に失敗しました。");
        }
        this.workbook = workbook;
        revision = nextRevision;
        reviewJson = null;
    }

    public async Task<bool> SwitchSheetAsync(int step)
    {
        var script = step < 0 ? "window.switchSheet(-1)" : "window.switchSheet(1)";
        return await control.CoreWebView2.ExecuteScriptAsync(script) == "true";
    }

    public void Dispose()
    {
        disposed = true;
        control.Dispose();
    }

    private void ConfigureLocalViewer(CoreWebView2 view)
    {
        control.AllowExternalDrop = true;
        view.Profile.PreferredColorScheme = CoreWebView2PreferredColorScheme.Light;
        view.Settings.IsWebMessageEnabled = true;
        view.WebMessageReceived += ReceiveMessage;
        view.Settings.AreHostObjectsAllowed = false;
        view.Settings.AreDevToolsEnabled = false;
        view.NewWindowRequested += (_, args) => args.Handled = true;
        view.NavigationStarting += (_, args) =>
            args.Cancel = !string.Equals(args.Uri, PageUrl, StringComparison.Ordinal);

        view.AddWebResourceRequestedFilter(Origin + "*", CoreWebView2WebResourceContext.All,
            CoreWebView2WebResourceRequestSourceKinds.All);
        view.WebResourceRequested += ServeViewerAsset;
    }

    private static void ServeViewerAsset(object? sender, CoreWebView2WebResourceRequestedEventArgs args)
    {
        if (sender is not CoreWebView2 view)
            return;

        var uri = args.Request.Uri;
        var name = uri.StartsWith(Origin, StringComparison.Ordinal) ? uri[Origin.Length..] : "";
        var contentType = Path.GetExtension(name) switch
        {
            ".html" when name == "Viewer.html" => "text/html; charset=utf-8",
            ".css" => "text/css; charset=utf-8",
            ".js" when name != "report-bootstrap.js" => "text/javascript; charset=utf-8",
            _ => null
        };
        var resource = contentType is not null && name.All(ch => char.IsAsciiLetterOrDigit(ch) || ch is '.' or '-')
            ? typeof(WorkbookWebView).Assembly.GetManifestResourceStream("CellTrace.Viewer." + name)
            : null;
        args.Response = resource is null
            ? view.Environment.CreateWebResourceResponse(null, 404, "Not Found", "Cache-Control: no-store")
            : view.Environment.CreateWebResourceResponse(resource, 200, "OK",
                $"Content-Type: {contentType}\r\nX-Content-Type-Options: nosniff\r\nCache-Control: no-store");
    }

    private async void ReceiveMessage(object? sender, CoreWebView2WebMessageReceivedEventArgs args)
    {
        if (!string.Equals(args.Source, PageUrl, StringComparison.Ordinal))
        {
            return;
        }

        if (args.WebMessageAsJson == "\"celltrace:formula-review\"")
        {
            await ShowReviewAsync();
            return;
        }

        if (args.WebMessageAsJson == "\"celltrace:invalid-drop\"")
        {
            InvalidDrop?.Invoke();
            return;
        }

        if (args.WebMessageAsJson != "\"celltrace:workbook-drop\""
            || args.AdditionalObjects is not { Count: 1 } objects
            || objects[0] is not CoreWebView2File file)
        {
            return;
        }

        // Accept only the path supplied by WebView2 for a user-dropped file, never a JSON path.
        if (string.Equals(Path.GetExtension(file.Path), ".xlsx", StringComparison.OrdinalIgnoreCase))
        {
            WorkbookDropped?.Invoke(file.Path);
        }
    }

    private async Task ShowReviewAsync()
    {
        if (disposed || workbook is not { } source)
            return;

        var requestedRevision = revision;
        var result = reviewJson ??= Task.Run(() =>
        {
            var sheets = review.Execute(source).Sheets
                .Where(sheet => sheet.ReviewFindings is { Length: > 0 })
                .Select(sheet => new { sheet.Name, findings = sheet.ReviewFindings });
            var json = JsonSerializer.Serialize(sheets, JsonOptions);
            return json.Length <= MaximumPayloadLength ? json : "null";
        });
        string payload;
        try
        {
            payload = await result;
        }
        catch (Exception)
        {
            payload = "null";
            if (ReferenceEquals(reviewJson, result))
                reviewJson = null;
        }

        if (disposed || requestedRevision != revision || !ReferenceEquals(workbook, source))
            return;

        try
        {
            await control.CoreWebView2.ExecuteScriptAsync($"window.receiveFormulaReview({requestedRevision},{payload})");
        }
        catch (Exception ex) when (ex is InvalidOperationException or System.Runtime.InteropServices.COMException)
        {
            // The viewer closed or disconnected while the scan was running.
        }
    }

    private static async Task NavigateAsync(CoreWebView2 view)
    {
        var navigated = new TaskCompletionSource<CoreWebView2NavigationCompletedEventArgs>(
            TaskCreationOptions.RunContinuationsAsynchronously);

        void Complete(object? sender, CoreWebView2NavigationCompletedEventArgs args)
        {
            if (string.Equals(view.Source, PageUrl, StringComparison.Ordinal))
            {
                navigated.TrySetResult(args);
            }
        }

        view.NavigationCompleted += Complete;
        try
        {
            view.Navigate(PageUrl);
            var result = await navigated.Task.WaitAsync(TimeSpan.FromSeconds(15));
            if (!result.IsSuccess)
            {
                throw new InvalidOperationException($"画面の読み込みに失敗しました ({result.WebErrorStatus}, HTTP {result.HttpStatusCode})。");
            }
        }
        finally
        {
            view.NavigationCompleted -= Complete;
        }
    }

    private static string Serialize(WorkbookSnapshot workbook)
    {
        var json = JsonSerializer.Serialize(workbook, JsonOptions);
        if (json.Length > MaximumPayloadLength)
        {
            throw new NotSupportedException("シートのデータが大きすぎます。");
        }

        return json;
    }
}
