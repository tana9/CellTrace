using System.Windows;
using System.Windows.Input;

namespace CellTrace.Presentation.Views;

/// <summary>
/// The main window and its help window.
/// </summary>
public partial class MainWindow : Window
{
    private HelpWindow? _help;

    public MainWindow()
    {
        InitializeComponent();
#if !DEBUG
        // A shortcut for development only. The release ships Sample.xlsx beside the app instead.
        SampleButton.Visibility = Visibility.Collapsed;
#endif
    }

    private void OnHelpClick(object sender, RoutedEventArgs e) => ShowHelp();

    private void OnPreviewKeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key != Key.F1 || Keyboard.Modifiers != ModifierKeys.None)
            return;

        e.Handled = true;
        ShowHelp();
    }

    internal void ShowHelp()
    {
        if (_help is not null)
        {
            if (_help.WindowState == WindowState.Minimized)
                _help.WindowState = WindowState.Normal;
            _help.Activate();
            return;
        }

        _help = new HelpWindow { Owner = this };
        _help.Closed += (_, _) => _help = null;
        _help.Show();
    }
}
