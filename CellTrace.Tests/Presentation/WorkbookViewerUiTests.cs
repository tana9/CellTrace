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
            Assert.That(results, Has.Length.GreaterThanOrEqualTo(3), "Search must find three real formula cells.");

            // As Excel's Find Next, the search goes to its first match at once; F3 then goes on from there.
            Assert.That(await SelectedCellAsync(browser), Is.EqualTo(results[0]));
            await PressF3Async(browser);
            Assert.That(await SelectedCellAsync(browser), Is.EqualTo(results[1]));
            await PressF3Async(browser);
            Assert.That(await SelectedCellAsync(browser), Is.EqualTo(results[2]));
            await PressF3Async(browser, shift: true);
            Assert.That(await SelectedCellAsync(browser), Is.EqualTo(results[1]));
        });
    }

    [Test]
    public void ScrollsToTheSheetsLastRowWithoutMovingTheSelection()
    {
        RunViewer(async browser =>
        {
            var selected = await EvaluateAsync<string>(browser, """
                (() => {
                    // The sample's sheets are short, so load a long one.
                    const cells = Array.from({ length: 1000 }, (_, i) =>
                        ({ address: 'A' + (i + 1), value: 'row ' + (i + 1), valueType: 'Text', valueState: 'input' }));
                    loadWorkbook({ fileName: 'long.xlsx', sheets: [{ name: 'long', mergedRanges: [], cells }] });
                    document.querySelector('#sheet-scroll').scrollTop = 1e9;
                    return document.querySelector('#selected').textContent;
                })()
                """);
            const string lastRowShows = """
                (() => {
                    const area = document.querySelector('#sheet-scroll');
                    const last = sheetExtent(grid.sheet).r;
                    const head = grid.rowHeads.get(last)?.getBoundingClientRect();
                    const bottom = area.getBoundingClientRect().top + area.clientHeight;
                    return last === 1000 && area.scrollTop > area.clientHeight && !!head
                        && head.height > 0 && head.bottom <= bottom + 1 && head.bottom > bottom - 60;
                })()
                """;
            var shows = false;
            for (var attempt = 0; attempt < 40 && !shows; attempt++)
            {
                await Task.Delay(50);
                shows = await EvaluateAsync<bool>(browser, lastRowShows);
            }

            Assert.That(shows, Is.True, "Scrolling must reach the sheet's last row, not only the rows drawn first.");
            Assert.That(await SelectedCellAsync(browser), Is.EqualTo(selected));
        });
    }

    [Test]
    public void ArrowKeysScrollTheSheetOneCellAtATime()
    {
        RunViewer(async browser =>
        {
            // The longest scroll of one key press each way, over far more cells than are drawn at once.
            var leaps = await EvaluateAsync<double[]>(browser, """
                (() => {
                    const cells = Array.from({ length: 6000 }, (_, i) => ({
                        address: a1(1 + Math.floor(i / 60), 1 + i % 60), value: 'x', valueType: 'Text', valueState: 'input' }));
                    loadWorkbook({ fileName: 'keys.xlsx', sheets: [{ name: 'keys', mergedRanges: [], cells }] });
                    go(state('keys', 'A1'), { focusGrid: true });
                    const area = document.querySelector('#sheet-scroll');
                    return [['ArrowDown', 90], ['ArrowRight', 55], ['ArrowUp', 90], ['ArrowLeft', 55]].map(([key, times]) => {
                        let longest = 0;
                        for (let i = 0; i < times; i++) {
                            const { scrollTop, scrollLeft } = area;
                            document.activeElement.dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true }));
                            longest = Math.max(longest, Math.abs(area.scrollTop - scrollTop), Math.abs(area.scrollLeft - scrollLeft));
                        }
                        return longest;
                    });
                })()
                """);
            Assert.That(leaps, Has.Length.EqualTo(4).And.All.InRange(20, 100), "Each key press scrolls by about one cell.");
            Assert.That(await SelectedCellAsync(browser), Is.EqualTo("keys!A1"));
        });
    }

    [Test]
    public void KeysAndScrollingStopAtTheLastCellWithContent()
    {
        RunViewer(async browser =>
        {
            var reached = await EvaluateAsync<string[]>(browser, """
                (() => {
                    const cells = Array.from({ length: 6000 }, (_, i) => ({
                        address: a1(1 + Math.floor(i / 60), 1 + i % 60), value: 'x', valueType: 'Text', valueState: 'input' }));
                    loadWorkbook({ fileName: 'end.xlsx', sheets: [{ name: 'end', mergedRanges: [], cells }] });
                    const area = document.querySelector('#sheet-scroll');
                    const press = (key, options = {}) => document.activeElement.dispatchEvent(
                        new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true, ...options }));
                    const from = (address, ...keys) => {
                        go(state('end', address), { focusGrid: true });
                        for (const [key, options] of keys) press(key, options);
                        return nav.current.addr;
                    };
                    const reached = [
                        from('BH99', ['ArrowDown'], ['ArrowDown'], ['ArrowRight']),
                        from('BG100', ['Enter'], ['Tab'], ['Tab']),
                        from('C90', ['PageDown'], ['PageDown']),
                        from('BH100', ['ArrowDown', { ctrlKey: true }], ['ArrowRight', { ctrlKey: true }]),
                        // A cell past the content is still reached by its address, and goes no further out by key.
                        from('BK120', ['ArrowDown'], ['ArrowRight'], ['ArrowUp']),
                    ];
                    from('A1');
                    from('BH100');
                    area.scrollTop = area.scrollLeft = 1e9;
                    coverVisibleCells();
                    reached.push(a1(grid.r0 + grid.rows - 1, grid.c0 + grid.columns - 1));
                    // A change of size leaves the sheet where it was scrolled to, away from the selection.
                    area.scrollTop = area.scrollLeft = 0;
                    coverVisibleCells();
                    gridCapacity = { rows: 1, columns: 1, rowSpace: 28 };
                    resizeCurrentGrid();
                    return [...reached, `${area.scrollTop},${area.scrollLeft}`];
                })()
                """);
            Assert.That(reached, Is.EqualTo(["BH100", "BH100", "C100", "BH100", "BK119", "BH100", "0,0"]));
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

    [Test]
    public void ShowsIfBranchesAndKeepsNavigationAvailableAtDifferentWidths()
    {
        RunViewer(async browser =>
        {
            Assert.That(await EvaluateAsync<bool>(browser, """
                (() => {
                    go(state('集計', 'B24'));
                    document.querySelector('#sources').click();
                    const panel = document.querySelector('#detail-panel');
                    const filler = document.createElement('div');
                    filler.style.height = '1500px';
                    document.querySelector('#inspector-body').append(filler);
                    panel.scrollTop = 300;
                    const selection = document.querySelector('.inspector-selection');
                    const rect = selection.getBoundingClientRect();
                    const top = panel.getBoundingClientRect().top;
                    return document.querySelectorAll('#trace-tree .trace-if').length === 2
                        && document.querySelectorAll('#trace-tree [data-branch="unused"]').length === 2
                        && getComputedStyle(panel).overflowY === 'auto'
                        && panel.scrollTop > 0 && rect.top >= top && rect.top <= top + 5
                        && getComputedStyle(document.querySelector('#jump-to-detail')).display === 'none';
                })()
                """), Is.True, "The selected cell remains visible while scrolling past the IF rows of the tree.");

            await browser.CallDevToolsProtocolMethodAsync("Emulation.setDeviceMetricsOverride",
                """{"width":800,"height":700,"deviceScaleFactor":1,"mobile":false}""");
            Assert.That(await EvaluateAsync<bool>(browser, """
                (() => {
                    go(state('集計', 'B16'));
                    const warning = document.querySelector('#formula-warning');
                    const toDetail = document.querySelector('#jump-to-detail');
                    const toGrid = document.querySelector('#jump-to-grid');
                    if (warning.hidden || !warning.textContent.includes('INDIRECT')
                        || getComputedStyle(toDetail).display === 'none') return false;
                    toDetail.click();
                    if (document.activeElement.id !== 'detail-title') return false;
                    toGrid.click();
                    return document.activeElement.matches('.cell[tabindex="0"]')
                        && document.querySelector('#selected').textContent === '集計!B16';
                })()
                """), Is.True, "Compact navigation moves focus between the selected cell and its details.");
        });
    }

    [Test]
    public void DrawsIconsAndRunsTheMainOperationsWithoutBlockedContent()
    {
        RunViewer(async browser =>
        {
            Assert.That(await EvaluateAsync<string[]>(browser, """
                (() => {
                    const done = [];
                    go(state('集計', 'B3'));
                    document.querySelector('#trace-expand').click();
                    if (nav.mode === 'src' && document.querySelector('#trace-tree').textContent.includes('売上明細!C4'))
                        done.push('trace');
                    document.querySelector('#impact').click();
                    if (nav.mode === 'impact') done.push('impact');
                    document.querySelector('#sheet-list-toggle').click();
                    if (!document.querySelector('#sheet-list').hidden) done.push('sheets');
                    document.querySelector('#sheet-list-toggle').click();
                    document.querySelector('#pin-current').click();
                    if (document.querySelector('#pinned-list').children.length > 0) done.push('pin');
                    document.querySelector('#workbook-view-formulas').click();
                    if (!document.querySelector('#formula-list-panel').hidden) done.push('formulas');
                    document.querySelector('#formula-list-close').click();
                    return done;
                })()
                """), Is.EqualTo(new[] { "trace", "impact", "sheets", "pin", "formulas" }),
                "The main panels open on the real page.");

            await Task.Delay(300);
            Assert.That(await EvaluateAsync<string[]>(browser, "window.cellTraceViolations"), Is.Empty,
                "The page's content security policy blocks nothing it uses.");

            var icons = await EvaluateAsync<IconBox[]>(browser, """
                [...document.querySelectorAll('#back, #forward, #history-toggle')]
                    .map(button => button.getBoundingClientRect())
                    .filter(box => box.width > 0)
                    .map(box => ({ X: box.x, Y: box.y, Width: box.width, Height: box.height }))
                """);
            Assert.That(icons, Is.Not.Empty, "The history buttons show.");
            foreach (var icon in icons)
            {
                var share = await IconShareAsync(browser, icon);
                Assert.That(share, Is.InRange(0.05, 0.8),
                    $"An icon draws its shape: not blank, and not a filled square ({share:P0} drawn at {icon}).");
            }
        });
    }

    private sealed record IconBox(double X, double Y, double Width, double Height);

    /// <summary>
    /// The share of the pixels in the middle 16px of a button, where its icon is drawn, that are not white, from a
    /// screenshot of the real page. A blocked icon image leaves none, or fills the whole square.
    /// </summary>
    private static async Task<double> IconShareAsync(CoreWebView2 browser, IconBox box)
    {
        var parameters = JsonSerializer.Serialize(new
        {
            format = "png",
            clip = new { x = box.X + box.Width / 2 - 8, y = box.Y + box.Height / 2 - 8, width = 16, height = 16, scale = 1 }
        });
        using var shot = JsonDocument.Parse(await browser.CallDevToolsProtocolMethodAsync("Page.captureScreenshot", parameters));
        var png = Convert.FromBase64String(shot.RootElement.GetProperty("data").GetString()!);
        var frame = System.Windows.Media.Imaging.BitmapDecoder.Create(new MemoryStream(png),
            System.Windows.Media.Imaging.BitmapCreateOptions.None, System.Windows.Media.Imaging.BitmapCacheOption.OnLoad).Frames[0];
        var pixels = new System.Windows.Media.Imaging.FormatConvertedBitmap(frame, System.Windows.Media.PixelFormats.Bgra32, null, 0);
        var bytes = new byte[pixels.PixelWidth * pixels.PixelHeight * 4];
        pixels.CopyPixels(bytes, pixels.PixelWidth * 4, 0);
        var drawn = 0;
        for (var i = 0; i < bytes.Length; i += 4)
            if (Math.Min(bytes[i], Math.Min(bytes[i + 1], bytes[i + 2])) < 200)
                drawn++;
        return drawn / (double)(bytes.Length / 4);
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
                    // Record every blocked load or script from the page's start, before the viewer navigates to it.
                    await preview.EnsureCoreWebView2Async().WaitAsync(TimeSpan.FromSeconds(30));
                    await preview.CoreWebView2.AddScriptToExecuteOnDocumentCreatedAsync("""
                        window.cellTraceViolations = [];
                        document.addEventListener('securitypolicyviolation', event =>
                            window.cellTraceViolations.push(event.effectiveDirective + ' ' + event.blockedURI));
                        """);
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
