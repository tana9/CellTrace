using System.IO;
using System.Windows;
using Microsoft.Web.WebView2.Core;

namespace CellTrace.Presentation.Views;

/// <summary>Shows the bundled guide without accessing the network.</summary>
public partial class HelpWindow : Window
{
    private bool _closed;

    public HelpWindow()
    {
        InitializeComponent();
        Loaded += LoadGuide;
        Closed += (_, _) =>
        {
            _closed = true;
            Guide.Dispose();
        };
    }

    private async void LoadGuide(object sender, RoutedEventArgs e)
    {
        Loaded -= LoadGuide;
        try
        {
            await Guide.EnsureCoreWebView2Async();
            if (_closed)
                return;
            var browser = Guide.CoreWebView2;
            browser.Settings.IsWebMessageEnabled = false;
            browser.Settings.AreHostObjectsAllowed = false;
            browser.Settings.AreDevToolsEnabled = false;
            browser.Settings.AreBrowserAcceleratorKeysEnabled = false;
            browser.NewWindowRequested += (_, args) => args.Handled = true;
            var firstNavigation = true;
            browser.NavigationStarting += (_, args) =>
            {
                args.Cancel = !firstNavigation;
                firstNavigation = false;
            };
            browser.NavigateToString(HelpDocument.Load());
        }
        catch (Exception ex) when (ex is WebView2RuntimeNotFoundException or InvalidOperationException
            or IOException or System.Runtime.InteropServices.COMException)
        {
            if (!_closed)
                MessageBox.Show(this, $"ヘルプを開けませんでした: {ex.Message}", "CellTrace ヘルプ",
                    MessageBoxButton.OK, MessageBoxImage.Error);
        }
    }
}

internal static class HelpDocument
{
    internal static string Load()
    {
        using var stream = typeof(HelpDocument).Assembly.GetManifestResourceStream("CellTrace.Help.UserGuide.html")
            ?? throw new InvalidOperationException("操作ガイドが見つかりません。");
        using var reader = new StreamReader(stream);
        return reader.ReadToEnd();
    }
}
