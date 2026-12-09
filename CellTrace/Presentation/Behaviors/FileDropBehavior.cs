using System.Windows;
using CellTrace.Presentation.ViewModels;
using Microsoft.Xaml.Behaviors;

namespace CellTrace.Presentation.Behaviors;

/// <summary>Forwards files dragged from Explorer onto the element to an <see cref="IFileDropTarget"/>.</summary>
internal sealed class FileDropBehavior : Behavior<UIElement>
{
    public static readonly DependencyProperty TargetProperty = DependencyProperty.Register(
        nameof(Target), typeof(IFileDropTarget), typeof(FileDropBehavior));

    public IFileDropTarget? Target
    {
        get => (IFileDropTarget?)GetValue(TargetProperty);
        set => SetValue(TargetProperty, value);
    }

    protected override void OnAttached()
    {
        AssociatedObject.AllowDrop = true;
        // Preview events: the drop must reach the window even over controls that handle drops themselves.
        AssociatedObject.PreviewDragOver += DragOver;
        AssociatedObject.PreviewDragLeave += DragLeave;
        AssociatedObject.PreviewDrop += Drop;
    }

    protected override void OnDetaching()
    {
        AssociatedObject.PreviewDragOver -= DragOver;
        AssociatedObject.PreviewDragLeave -= DragLeave;
        AssociatedObject.PreviewDrop -= Drop;
    }

    private void DragOver(object sender, DragEventArgs e)
    {
        e.Effects = Target?.PreviewDrop(DroppedFiles(e.Data)) == true ? DragDropEffects.Copy : DragDropEffects.None;
        e.Handled = true;
    }

    private void DragLeave(object sender, DragEventArgs e) => Target?.CancelDrop();

    private async void Drop(object sender, DragEventArgs e)
    {
        e.Handled = true;
        if (Target is { } target)
            await target.DropAsync(DroppedFiles(e.Data));
    }

    private static string[]? DroppedFiles(IDataObject data) =>
        data.GetDataPresent(DataFormats.FileDrop) ? data.GetData(DataFormats.FileDrop) as string[] : null;
}
