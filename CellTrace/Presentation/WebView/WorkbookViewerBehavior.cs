using System.Windows;
using CellTrace.Application.Workbooks;
using CellTrace.Presentation.ViewModels;
using CellTrace.Presentation.Views;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.Wpf;
using Microsoft.Xaml.Behaviors;

namespace CellTrace.Presentation.WebView;

/// <summary>
/// Turns the WebView2 control into the main window's workbook view: starts the viewer page once the control is
/// loaded, connects it to the view model, and releases it when the window closes.
/// </summary>
internal sealed class WorkbookViewerBehavior : Behavior<WebView2>
{
    public static readonly DependencyProperty HostProperty = DependencyProperty.Register(
        nameof(Host), typeof(MainWindowViewModel), typeof(WorkbookViewerBehavior));

    public static readonly DependencyProperty ReviewProperty = DependencyProperty.Register(
        nameof(Review), typeof(ReviewWorkbook), typeof(WorkbookViewerBehavior));

    private WorkbookWebView? _viewer;
    private Window? _window;
    private bool _closed;

    public MainWindowViewModel? Host
    {
        get => (MainWindowViewModel?)GetValue(HostProperty);
        set => SetValue(HostProperty, value);
    }

    /// <summary>The formula review the viewer runs when its page asks for it.</summary>
    public ReviewWorkbook? Review
    {
        get => (ReviewWorkbook?)GetValue(ReviewProperty);
        set => SetValue(ReviewProperty, value);
    }

    protected override void OnAttached() => AssociatedObject.Loaded += StartOnLoad;

    protected override void OnDetaching()
    {
        AssociatedObject.Loaded -= StartOnLoad;
        _window?.Closed -= Release;
    }

    private async void StartOnLoad(object sender, RoutedEventArgs e)
    {
        AssociatedObject.Loaded -= StartOnLoad;
        if (Host is not { } host || Review is not { } review)
            throw new InvalidOperationException("The workbook viewer needs its view model and formula review.");

        _window = Window.GetWindow(AssociatedObject);
        _window?.Closed += Release;
        var started = CreateViewer(host, review);
        _viewer = started;
        if (await TryInitializeAsync(started, host) && !_closed)
            await host.AttachViewAsync(started);
    }

    /// <summary>The viewer for this control, with the page's drops forwarded to the view model.</summary>
    private WorkbookWebView CreateViewer(MainWindowViewModel host, ReviewWorkbook review)
    {
        var viewer = new WorkbookWebView(AssociatedObject, new FormulaReviewCache(review));
        viewer.Messages.WorkbookDropped += path => _ = host.OpenAsync(path);
        viewer.Messages.InvalidDrop += host.Drop.ReportInvalid;
        viewer.Messages.HelpRequested += () => (_window as MainWindow)?.ShowHelp();
        return viewer;
    }

    /// <summary>Starts the viewer page; when it cannot start, tells the view model why and returns false.</summary>
    private static async Task<bool> TryInitializeAsync(WorkbookWebView viewer, MainWindowViewModel host)
    {
        try
        {
            await viewer.InitializeAsync();
            return true;
        }
        catch (WebView2RuntimeNotFoundException)
        {
            host.ReportViewUnavailable("Microsoft Edge WebView2 Runtime が必要です。");
        }
        catch (Exception ex)
        {
            host.ReportViewFailed(ex);
        }
        return false;
    }

    private void Release(object? sender, EventArgs e)
    {
        _closed = true;
        _viewer?.Dispose();
    }
}
