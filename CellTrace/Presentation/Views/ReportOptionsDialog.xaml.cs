using System.Windows;
using CellTrace.Application.Workbooks;
using CellTrace.Domain.Workbooks;
using CellTrace.Presentation.ViewModels;

namespace CellTrace.Presentation.Views;

public partial class ReportOptionsDialog : Window
{
    private readonly ReportOptionsViewModel state;

    internal ReportOptionsDialog(WorkbookSnapshot workbook)
    {
        InitializeComponent();
        state = new ReportOptionsViewModel(workbook);
        DataContext = state;
    }

    internal WorkbookReportOptions Options => state.BuildOptions();

    // Closing a dialog with a result is the window's job, so the confirm button stays a click handler.
    private void Confirm_Click(object sender, RoutedEventArgs e)
    {
        if (state.CanContinue)
            DialogResult = true;
    }
}
