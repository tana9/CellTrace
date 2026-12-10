using System.ComponentModel;
using System.Windows;
using System.Windows.Automation.Peers;
using System.Windows.Controls;
using Microsoft.Xaml.Behaviors;

namespace CellTrace.Presentation.Behaviors;

/// <summary>
/// Has screen readers read the text block when its text changes or it appears. WPF does not raise the live region
/// event by itself, so AutomationProperties.LiveSetting alone is not read.
/// </summary>
internal sealed class LiveRegionBehavior : Behavior<TextBlock>
{
    public static readonly DependencyProperty IsPausedProperty = DependencyProperty.Register(
        nameof(IsPaused), typeof(bool), typeof(LiveRegionBehavior));

    private static readonly DependencyPropertyDescriptor Text =
        DependencyPropertyDescriptor.FromProperty(TextBlock.TextProperty, typeof(TextBlock));

    /// <summary>While true, changes are not read, for example because another region reports the same progress.</summary>
    public bool IsPaused
    {
        get => (bool)GetValue(IsPausedProperty);
        set => SetValue(IsPausedProperty, value);
    }

    protected override void OnAttached()
    {
        Text.AddValueChanged(AssociatedObject, OnTextChanged);
        AssociatedObject.IsVisibleChanged += OnIsVisibleChanged;
    }

    protected override void OnDetaching()
    {
        Text.RemoveValueChanged(AssociatedObject, OnTextChanged);
        AssociatedObject.IsVisibleChanged -= OnIsVisibleChanged;
    }

    private void OnTextChanged(object? sender, EventArgs e) => Announce();

    private void OnIsVisibleChanged(object sender, DependencyPropertyChangedEventArgs e) => Announce();

    private void Announce()
    {
        if (IsPaused || !AssociatedObject.IsVisible || AssociatedObject.Text.Length == 0
            || !AutomationPeer.ListenerExists(AutomationEvents.LiveRegionChanged))
            return;

        var peer = UIElementAutomationPeer.FromElement(AssociatedObject)
            ?? UIElementAutomationPeer.CreatePeerForElement(AssociatedObject);
        peer?.RaiseAutomationEvent(AutomationEvents.LiveRegionChanged);
    }
}
