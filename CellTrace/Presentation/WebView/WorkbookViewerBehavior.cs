using System.Windows;
using CellTrace.Application.Workbooks;
using CellTrace.Presentation.ViewModels;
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

    private WorkbookWebView? viewer;
    private Window? window;
    private bool closed;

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
        if (window is not null)
            window.Closed -= Release;
    }

    private async void StartOnLoad(object sender, RoutedEventArgs e)
    {
        AssociatedObject.Loaded -= StartOnLoad;
        if (Host is not { } host || Review is not { } review)
            throw new InvalidOperationException("The workbook viewer needs its view model and formula review.");

        window = Window.GetWindow(AssociatedObject);
        if (window is not null)
            window.Closed += Release;
        var started = new WorkbookWebView(AssociatedObject, new FormulaReviewCache(review));
        viewer = started;
        started.WorkbookDropped += path => _ = host.OpenAsync(path);
        started.InvalidDrop += host.ReportInvalidDrop;
        try
        {
            await started.InitializeAsync();
        }
        catch (WebView2RuntimeNotFoundException)
        {
            host.ReportViewUnavailable("Microsoft Edge WebView2 Runtime が必要です。");
            return;
        }
        catch (Exception ex)
        {
            host.ReportViewFailed(ex);
            return;
        }

        if (!closed)
            await host.AttachViewAsync(started);
    }

    private void Release(object? sender, EventArgs e)
    {
        closed = true;
        viewer?.Dispose();
    }
}
