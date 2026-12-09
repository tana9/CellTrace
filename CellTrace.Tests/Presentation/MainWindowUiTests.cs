using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Threading;
using CellTrace.Application.Desktop;
using CellTrace.Application.Workbooks;
using CellTrace.Infrastructure.Desktop;
using CellTrace.Infrastructure.Excel;
using CellTrace.Infrastructure.Reports;
using CellTrace.Presentation;
using CellTrace.Presentation.Views;
using NUnit.Framework;

namespace CellTrace.Tests.Presentation;

[Category("UI")]
[Apartment(ApartmentState.STA)]
[NonParallelizable]
public sealed class MainWindowUiTests
{
    [Test]
    public void RecentMenuListsWorkbooksAndSwitchesToTheEmptyStateWhenCleared()
    {
        if (Environment.GetEnvironmentVariable("CELLTRACE_RUN_UI_TESTS") != "1")
            Assert.Ignore("Run task test:ui on Windows with Microsoft Edge WebView2 Runtime.");

        const string profileVariable = "WEBVIEW2_USER_DATA_FOLDER";
        var previousProfile = Environment.GetEnvironmentVariable(profileVariable);
        var data = Directory.CreateTempSubdirectory("CellTrace-MainWindowUiTest-");
        Environment.SetEnvironmentVariable(profileVariable, Path.Combine(data.FullName, "profile"));
        try
        {
            var recent = new RecentWorkbooks(Path.Combine(data.FullName, "recent.json"));
            var newest = Path.Combine(data.FullName, "月次", "_売上.xlsx");
            recent.Add(Path.Combine(data.FullName, "古い.xlsx"));
            recent.Add(newest);
            var review = new ReviewWorkbook(new LocalFormulaReview());
            var services = new DesktopServices(recent, new ErrorLog(Path.Combine(data.FullName, "error.log")),
                WorkbookFileWatcher.Default, new NoPlacement());
            var window = new MainWindow(new OpenWorkbook(new ClosedXmlWorkbookReader()),
                new ExportWorkbookReport(new HtmlWorkbookReportWriter(), review), review, services)
            {
                ShowActivated = false,
                ShowInTaskbar = false,
                Opacity = 0
            };

            try
            {
                window.Show();
                WorkbookViewerUiTests.RunWithDispatcher(async () =>
                {
                    window.RecentButton.RaiseEvent(new RoutedEventArgs(ButtonBase.ClickEvent));
                    await Idle();
                    var menu = window.RecentMenu;
                    Assert.That(menu.IsOpen, Is.True);

                    var items = Containers(menu);
                    Assert.That(items, Has.Length.EqualTo(5)); // two workbooks, the empty notice, a separator, clear
                    var first = (MenuItem)items[0];
                    Assert.That(first.InputGestureText, Is.EqualTo("月次"));
                    Assert.That(first.ToolTip, Is.EqualTo(newest));
                    Assert.That(first.Command, Is.Not.Null);
                    // The file name is shown as plain text, so its leading underscore is not an access key.
                    Assert.That(Texts(first), Does.Contain("_売上.xlsx"));
                    Assert.That(items[2].Visibility, Is.EqualTo(Visibility.Collapsed));
                    Assert.That(items[3].Visibility, Is.EqualTo(Visibility.Visible));
                    var clear = (MenuItem)items[4];
                    Assert.That(clear.Visibility, Is.EqualTo(Visibility.Visible));

                    clear.Command.Execute(null);
                    await Idle();
                    items = Containers(menu);
                    Assert.That(items, Has.Length.EqualTo(3));
                    Assert.That(items[0].Visibility, Is.EqualTo(Visibility.Visible)); // 最近開いたブックはありません
                    Assert.That(items[1].Visibility, Is.EqualTo(Visibility.Collapsed));
                    Assert.That(items[2].Visibility, Is.EqualTo(Visibility.Collapsed));
                    menu.IsOpen = false;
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
                data.Delete(recursive: true);
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                // The isolated WebView process can briefly retain profile files after disposal.
            }
        }
    }

    private static FrameworkElement[] Containers(ItemsControl menu) => Enumerable.Range(0, menu.Items.Count)
        .Select(index => (FrameworkElement)menu.ItemContainerGenerator.ContainerFromIndex(index))
        .ToArray();

    private static Task Idle() => Dispatcher.CurrentDispatcher.InvokeAsync(() => { }, DispatcherPriority.ApplicationIdle).Task;

    private static IEnumerable<string> Texts(DependencyObject root)
    {
        for (var i = 0; i < System.Windows.Media.VisualTreeHelper.GetChildrenCount(root); i++)
        {
            var child = System.Windows.Media.VisualTreeHelper.GetChild(root, i);
            if (child is TextBlock text)
                yield return text.Text;
            foreach (var nested in Texts(child))
                yield return nested;
        }
    }

    private sealed class NoPlacement : IWindowPlacementStore
    {
        public WindowPlacement? Load() => null;

        public void Save(WindowPlacement placement) { }
    }
}
