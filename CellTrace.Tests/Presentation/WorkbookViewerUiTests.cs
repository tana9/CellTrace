using System.IO;
using System.Text.Json;
using System.Windows;
using System.Windows.Threading;
using CellTrace.Application.Workbooks;
using CellTrace.Infrastructure.Excel;
using CellTrace.Presentation.WebView;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.Wpf;
using NUnit.Framework;

namespace CellTrace.Tests.Presentation;

[Category("UI")]
[Apartment(ApartmentState.STA)]
[NonParallelizable]
public sealed class WorkbookViewerUiTests
{
    [Test]
    public void OpensSampleAndNavigatesSheetSearchWithF3()
    {
        RunViewer(async browser =>
        {
            var results = await EvaluateAsync<string[]>(browser, """
                (() => {
                    const field = document.querySelector('#address');
                    field.value = '=';
                    field.focus();
                    document.querySelector('#jump').requestSubmit();
                    return [...document.querySelectorAll('#search-results .search-result strong')]
                        .map(result => result.textContent);
                })()
                """);
            Assert.That(results, Has.Length.GreaterThanOrEqualTo(2), "Search must find two real formula cells.");

            await PressF3Async(browser);
            Assert.That(await SelectedCellAsync(browser), Is.EqualTo(results[0]));
            await PressF3Async(browser);
            Assert.That(await SelectedCellAsync(browser), Is.EqualTo(results[1]));
            await PressF3Async(browser, shift: true);
            Assert.That(await SelectedCellAsync(browser), Is.EqualTo(results[0]));
        });
    }

    [Test]
    public void OpensFormulaListAndReturnsToTheSelectedCell()
    {
        RunViewer(async browser =>
        {
            Assert.That(await EvaluateAsync<bool>(browser, """
                (() => {
                    document.querySelector('#workbook-view-formulas').click();
                    // The list opens in the layout last chosen; this test uses the list in place of the sheet.
                    const expand = document.querySelector('#formula-list-expand');
                    if (expand.getAttribute('aria-pressed') !== 'true') expand.click();
                    return !document.querySelector('#formula-list-panel').hidden
                        && document.querySelector('#sheet-view').hidden
                        && document.querySelectorAll('#formula-list-rows tr').length > 0;
                })()
                """), Is.True, "The formula list must display real workbook formulas.");

            Assert.That(await EvaluateAsync<bool>(browser, """
                (() => {
                    const open = document.querySelector('#formula-list-open-cell');
                    if (open.hidden) return false;
                    const inspected = document.querySelector('#selected').textContent;
                    open.click();
                    return document.querySelector('#formula-list-panel').hidden
                        && document.querySelector('#selected').textContent === inspected;
                })()
                """), Is.True, "Opening the inspected formula must keep its cell selected in the sheet.");
        });
    }

    private static void RunViewer(Func<CoreWebView2, Task> scenario)
    {
        if (Environment.GetEnvironmentVariable("CELLTRACE_RUN_UI_TESTS") != "1")
            Assert.Ignore("Run task test:ui on Windows with Microsoft Edge WebView2 Runtime.");

        // A private profile and a non-activated window avoid changing the user's settings or taking keyboard focus.
        const string profileVariable = "WEBVIEW2_USER_DATA_FOLDER";
        var previousProfile = Environment.GetEnvironmentVariable(profileVariable);
        var profile = Directory.CreateTempSubdirectory("CellTrace-UiTest-");
        Environment.SetEnvironmentVariable(profileVariable, profile.FullName);
        try
        {
            var preview = new WebView2();
            var review = new ReviewWorkbook(new FormulaPatternReview());
            using var viewer = new WorkbookWebView(preview, new FormulaReviewCache(review));
            var window = new Window
            {
                Content = preview,
                Width = 1180,
                Height = 760,
                ShowActivated = false,
                ShowInTaskbar = false,
                Opacity = 0
            };

            try
            {
                window.Show();
                RunWithDispatcher(async () =>
                {
                    await viewer.InitializeAsync().WaitAsync(TimeSpan.FromSeconds(30));
                    var sample = Path.Combine(AppContext.BaseDirectory, "samples", "SalesSample.xlsx");
                    var workbook = new ClosedXmlWorkbookReader().Read(sample);
                    await viewer.ShowWorkbookAsync(workbook).WaitAsync(TimeSpan.FromSeconds(15));
                    await scenario(preview.CoreWebView2).WaitAsync(TimeSpan.FromSeconds(15));
                });
            }
            finally
            {
                window.Close();
            }
        }
        finally
        {
            Environment.SetEnvironmentVariable(profileVariable, previousProfile);
            try
            {
                profile.Delete(recursive: true);
            }
            catch (IOException)
            {
                // The isolated WebView process can briefly retain profile files after disposal.
            }
            catch (UnauthorizedAccessException)
            {
                // The profile is test-only; cleanup must not mask the scenario result.
            }
        }
    }

    internal static void RunWithDispatcher(Func<Task> run)
    {
        var frame = new DispatcherFrame();
        var done = new TaskCompletionSource();
        Dispatcher.CurrentDispatcher.InvokeAsync(async () =>
        {
            try
            {
                await run();
                done.SetResult();
            }
            catch (Exception error)
            {
                done.SetException(error);
            }
            finally
            {
                frame.Continue = false;
            }
        });
        Dispatcher.PushFrame(frame);
        done.Task.GetAwaiter().GetResult();
    }

    private static async Task<T> EvaluateAsync<T>(CoreWebView2 browser, string script) =>
        JsonSerializer.Deserialize<T>(await browser.ExecuteScriptAsync(script))!;

    private static Task<string> SelectedCellAsync(CoreWebView2 browser) =>
        EvaluateAsync<string>(browser, "document.querySelector('#selected').textContent");

    private static async Task PressF3Async(CoreWebView2 browser, bool shift = false)
    {
        foreach (var type in new[] { "rawKeyDown", "keyUp" })
        {
            var parameters = JsonSerializer.Serialize(new
            {
                type,
                key = "F3",
                code = "F3",
                windowsVirtualKeyCode = 114,
                modifiers = shift ? 8 : 0
            });
            await browser.CallDevToolsProtocolMethodAsync("Input.dispatchKeyEvent", parameters);
        }
    }
}
