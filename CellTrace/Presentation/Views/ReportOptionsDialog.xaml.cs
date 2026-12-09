using System.Windows;

namespace CellTrace.Presentation.Views;

/// <summary>Asks which sheets to export. Bound to <see cref="ViewModels.ReportOptionsViewModel"/>.</summary>
public partial class ReportOptionsDialog : Window
{
    public ReportOptionsDialog() => InitializeComponent();
}
