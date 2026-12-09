using System.Windows;
using CellTrace.Application.Desktop;
using Microsoft.Xaml.Behaviors;

namespace CellTrace.Presentation.Behaviors;

/// <summary>Restores the window's last bounds when it is created and saves them when it closes.</summary>
internal sealed class WindowPlacementBehavior : Behavior<Window>
{
    public static readonly DependencyProperty StoreProperty = DependencyProperty.Register(
        nameof(Store), typeof(IWindowPlacementStore), typeof(WindowPlacementBehavior));

    public IWindowPlacementStore? Store
    {
        get => (IWindowPlacementStore?)GetValue(StoreProperty);
        set => SetValue(StoreProperty, value);
    }

    protected override void OnAttached()
    {
        // Attached while the window is being created, before it is shown, so the start location still applies.
        Restore();
        AssociatedObject.Closing += Save;
    }

    protected override void OnDetaching() => AssociatedObject.Closing -= Save;

    private void Restore()
    {
        var window = AssociatedObject;
        var saved = Store?.Load()?.FitTo(SystemParameters.VirtualScreenLeft, SystemParameters.VirtualScreenTop,
            SystemParameters.VirtualScreenWidth, SystemParameters.VirtualScreenHeight, window.MinWidth, window.MinHeight);
        if (saved is null)
            return;

        window.WindowStartupLocation = WindowStartupLocation.Manual;
        (window.Left, window.Top, window.Width, window.Height) = (saved.Left, saved.Top, saved.Width, saved.Height);
        if (saved.Maximized)
            window.WindowState = WindowState.Maximized;
    }

    private void Save(object? sender, System.ComponentModel.CancelEventArgs e)
    {
        var window = AssociatedObject;
        // RestoreBounds keeps the normal size while the window is maximized or minimized.
        var bounds = window.WindowState == WindowState.Normal
            ? new Rect(window.Left, window.Top, window.Width, window.Height)
            : window.RestoreBounds;
        if (!bounds.IsEmpty)
            Store?.Save(new WindowPlacement(bounds.Left, bounds.Top, bounds.Width, bounds.Height,
                window.WindowState == WindowState.Maximized));
    }
}
