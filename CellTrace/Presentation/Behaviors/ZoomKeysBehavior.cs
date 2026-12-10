using System.Windows.Input;
using Microsoft.Web.WebView2.Wpf;
using Microsoft.Xaml.Behaviors;

namespace CellTrace.Presentation.Behaviors;

/// <summary>
/// Zooms the page with Ctrl+Plus, Ctrl+Minus and Ctrl+0. The viewer turns the browser's own shortcut keys off,
/// and those include zooming.
/// </summary>
internal sealed class ZoomKeysBehavior : Behavior<WebView2>
{
    internal const double MinZoom = 0.5;
    internal const double MaxZoom = 3;
    private const double Step = 1.1;

    protected override void OnAttached() => AssociatedObject.PreviewKeyDown += OnPreviewKeyDown;

    protected override void OnDetaching() => AssociatedObject.PreviewKeyDown -= OnPreviewKeyDown;

    /// <summary>The zoom after <paramref name="key"/> is pressed with Ctrl, or null when the key does not zoom.</summary>
    internal static double? ZoomAfter(Key key, double zoom) => key switch
    {
        Key.OemPlus or Key.Add => Math.Min(MaxZoom, zoom * Step),
        Key.OemMinus or Key.Subtract => Math.Max(MinZoom, zoom / Step),
        Key.D0 or Key.NumPad0 => 1,
        _ => null
    };

    private void OnPreviewKeyDown(object sender, KeyEventArgs e)
    {
        if ((Keyboard.Modifiers & ~ModifierKeys.Shift) != ModifierKeys.Control
            || ZoomAfter(e.Key, AssociatedObject.ZoomFactor) is not { } zoom)
            return;

        AssociatedObject.ZoomFactor = zoom;
        e.Handled = true;
    }
}
