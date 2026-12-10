using System.Collections;
using System.ComponentModel;
using System.Windows;
using Microsoft.Win32;
using Microsoft.Xaml.Behaviors;

namespace CellTrace.Presentation.Behaviors;

/// <summary>
/// Gives the element's own colors up to the system colors while Windows uses a contrast theme, so text keeps the
/// contrast the user chose. Each entry of <see cref="Palette"/> names one of the element's resources and what it
/// becomes: a system resource key, or a brush.
/// </summary>
internal sealed class ContrastPaletteBehavior : Behavior<FrameworkElement>
{
    private readonly Dictionary<object, object> _own = [];

    public ResourceDictionary Palette { get; set; } = [];

    protected override void OnAttached()
    {
        SystemParameters.StaticPropertyChanged += OnSystemParameterChanged;
        SystemEvents.UserPreferenceChanged += OnUserPreferenceChanged;
        // In XAML the behavior is attached before the element's resources are read.
        if (AssociatedObject.IsInitialized)
            Apply(SystemParameters.HighContrast);
        else
            AssociatedObject.Initialized += OnInitialized;
    }

    protected override void OnDetaching()
    {
        AssociatedObject.Initialized -= OnInitialized;
        SystemParameters.StaticPropertyChanged -= OnSystemParameterChanged;
        SystemEvents.UserPreferenceChanged -= OnUserPreferenceChanged;
    }

    /// <summary>Uses the contrast palette when <paramref name="contrast"/> is true, and the element's own colors otherwise.</summary>
    internal void Apply(bool contrast)
    {
        var resources = AssociatedObject.Resources;
        foreach (DictionaryEntry entry in Palette)
        {
            if (!_own.ContainsKey(entry.Key))
                _own[entry.Key] = resources[entry.Key];
            resources[entry.Key] = contrast ? ContrastValue(entry.Value) : _own[entry.Key];
        }
    }

    private object? ContrastValue(object? value) =>
        value is ResourceKey key ? AssociatedObject.FindResource(key) : value;

    private void OnInitialized(object? sender, EventArgs e)
    {
        AssociatedObject.Initialized -= OnInitialized;
        Apply(SystemParameters.HighContrast);
    }

    private void OnSystemParameterChanged(object? sender, PropertyChangedEventArgs e)
    {
        if (e.PropertyName == nameof(SystemParameters.HighContrast))
            Reapply();
    }

    // Switching between contrast themes changes the system colors without changing HighContrast.
    private void OnUserPreferenceChanged(object sender, UserPreferenceChangedEventArgs e)
    {
        if (e.Category == UserPreferenceCategory.Color)
            Reapply();
    }

    private void Reapply() =>
        AssociatedObject?.Dispatcher.InvokeAsync(() =>
        {
            if (AssociatedObject is not null)
                Apply(SystemParameters.HighContrast);
        });
}
