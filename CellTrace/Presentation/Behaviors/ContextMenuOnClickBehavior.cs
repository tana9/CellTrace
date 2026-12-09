using System.Windows.Controls.Primitives;
using Microsoft.Xaml.Behaviors;

namespace CellTrace.Presentation.Behaviors;

/// <summary>Opens the button's context menu below it on a normal click, like a drop-down button.</summary>
internal sealed class ContextMenuOnClickBehavior : Behavior<ButtonBase>
{
    protected override void OnAttached() => AssociatedObject.Click += Open;

    protected override void OnDetaching() => AssociatedObject.Click -= Open;

    private void Open(object sender, System.Windows.RoutedEventArgs e)
    {
        if (AssociatedObject.ContextMenu is not { } menu)
            return;

        // A context menu opened from code has no placement target until one is given.
        menu.PlacementTarget = AssociatedObject;
        menu.Placement = PlacementMode.Bottom;
        menu.IsOpen = true;
    }
}
