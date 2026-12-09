using System.Windows;

namespace CellTrace.Presentation.Views;

/// <summary>
/// The main window. Everything it does is declared in XAML: bindings to <see cref="ViewModels.MainWindowViewModel"/>
/// and behaviors for the viewer, drag and drop, the recent list and the remembered window position.
/// </summary>
public partial class MainWindow : Window
{
    public MainWindow() => InitializeComponent();
}
