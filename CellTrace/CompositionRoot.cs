using System.IO;
using System.Windows;
using System.Windows.Threading;
using CellTrace.Application.Desktop;
using CellTrace.Application.Workbooks;
using CellTrace.Infrastructure.Desktop;
using CellTrace.Infrastructure.Excel;
using CellTrace.Infrastructure.Reports;
using CellTrace.Presentation;
using CellTrace.Presentation.ViewModels;
using CellTrace.Presentation.Views;
using Microsoft.Extensions.DependencyInjection;

namespace CellTrace;

/// <summary>
/// The one place that chooses implementations and wires the app together. Only this class and the app use the
/// container; the layers receive their dependencies through constructors (or, for XAML, resources).
/// </summary>
internal static class CompositionRoot
{
    /// <summary>The resource keys the main window's XAML reads with StaticResource.</summary>
    internal const string WindowPlacementStoreKey = "WindowPlacementStore";
    internal const string FormulaReviewKey = "FormulaReview";

    /// <param name="resources">Where the main window's XAML looks up its StaticResource services: the app's resources.</param>
    /// <param name="uiThread">The dispatcher of the UI thread, where file change notices are delivered.</param>
    /// <param name="replace">
    /// Registers substitutes after the app's own services; the last registration of a service wins.
    /// Tests use it to keep storage in a temporary folder.
    /// </param>
    public static ServiceProvider Build(ResourceDictionary resources, Dispatcher uiThread,
        Action<IServiceCollection>? replace = null)
    {
        var services = new ServiceCollection();

        // Workbook use cases and the libraries behind them.
        services.AddSingleton<IWorkbookReader, ClosedXmlWorkbookReader>();
        services.AddSingleton<IFormulaReview>(new CombinedFormulaReview(new FormulaPatternReview(), new SumRangeReview()));
        services.AddSingleton<IWorkbookReportWriter, HtmlWorkbookReportWriter>();
        services.AddSingleton<OpenWorkbook>();
        services.AddSingleton<ReviewWorkbook>();
        services.AddSingleton<ExportWorkbookReport>();
        services.AddSingleton<ISampleWorkbook, EmbeddedSampleWorkbook>();

        // Per-user storage and OS services.
        services.AddSingleton<IRecentWorkbooks>(_ => new RecentWorkbooks(AppDataFolder.File("recent.json")));
        services.AddSingleton<IErrorLog>(_ => new ErrorLog(AppDataFolder.File(Path.Combine("logs", "celltrace.log"))));
        services.AddSingleton<IWindowPlacementStore>(_ => new WindowPlacementFile(AppDataFolder.File("window.json")));
        // File change notices arrive on a background thread; the view model expects them on the UI thread.
        services.AddSingleton<IWorkbookFileWatcher>(_ => new DispatcherFileWatcher(new WorkbookFileWatcher(), uiThread));
        services.AddSingleton<IFileExplorer, FileExplorer>();
        services.AddSingleton(_ => SingleInstance.Start());

        // Windows.
        services.AddSingleton<IWorkbookDialogs, WorkbookDialogs>();
        services.AddSingleton<MainWindowViewModel>();
        services.AddSingleton(provider =>
        {
            // The window's XAML reads these as it is created, so they must be in place first.
            resources[WindowPlacementStoreKey] = provider.GetRequiredService<IWindowPlacementStore>();
            resources[FormulaReviewKey] = provider.GetRequiredService<ReviewWorkbook>();
            return new MainWindow { DataContext = provider.GetRequiredService<MainWindowViewModel>() };
        });

        replace?.Invoke(services);
        return services.BuildServiceProvider(new ServiceProviderOptions { ValidateOnBuild = true });
    }
}
