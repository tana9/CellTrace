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

    private void SelectAll_Click(object sender, RoutedEventArgs e) => state.SelectAllSheets();

    private void SelectVisible_Click(object sender, RoutedEventArgs e) => state.SelectVisibleSheets();

    private void ClearSelection_Click(object sender, RoutedEventArgs e) => state.ClearSheetSelection();

    private void Confirm_Click(object sender, RoutedEventArgs e)
    {
        if (state.CanContinue)
            DialogResult = true;
    }
}
