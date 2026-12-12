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
using NUnit.Framework;

namespace CellTrace.Tests.Architecture;

public sealed class CompositionRootTests
{
    [Test]
    public void EveryServiceResolvesToTheIntendedImplementation()
    {
        var data = Directory.CreateTempSubdirectory("CellTrace-composition-");
        try
        {
            // Building validates every constructor-created service; storage stays in a temporary folder.
            using var services = CompositionRoot.Build(new ResourceDictionary(), Dispatcher.CurrentDispatcher, replace =>
            {
                replace.AddSingleton<IRecentWorkbooks>(new RecentWorkbooks(Path.Combine(data.FullName, "recent.json")));
                replace.AddSingleton<IErrorLog>(new ErrorLog(Path.Combine(data.FullName, "error.log")));
            });

            Assert.That(services.GetRequiredService<IWorkbookReader>(), Is.TypeOf<ClosedXmlWorkbookReader>());
            Assert.That(services.GetRequiredService<IFormulaReview>(), Is.TypeOf<CombinedFormulaReview>());
            Assert.That(services.GetRequiredService<IWorkbookReportWriter>(), Is.TypeOf<HtmlWorkbookReportWriter>());
            Assert.That(services.GetRequiredService<IWindowPlacementStore>(), Is.TypeOf<WindowPlacementFile>());
            Assert.That(services.GetRequiredService<IWorkbookFileWatcher>(), Is.TypeOf<DispatcherFileWatcher>());
            Assert.That(services.GetRequiredService<IWorkbookDialogs>(), Is.TypeOf<WorkbookDialogs>());
            Assert.That(services.GetRequiredService<IFileExplorer>(), Is.TypeOf<FileExplorer>());
            Assert.That(services.GetRequiredService<ISampleWorkbook>(), Is.TypeOf<EmbeddedSampleWorkbook>());
            Assert.That(services.GetRequiredService<ExportWorkbookReport>(), Is.Not.Null);

            // One view model for the window's whole life, with the substituted storage.
            var state = services.GetRequiredService<MainWindowViewModel>();
            Assert.That(services.GetRequiredService<MainWindowViewModel>(), Is.SameAs(state));
        }
        finally
        {
            data.Delete(recursive: true);
        }
    }
}
