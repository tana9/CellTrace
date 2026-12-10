using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using CellTrace.Presentation.Behaviors;
using Microsoft.Xaml.Behaviors;
using NUnit.Framework;

namespace CellTrace.Tests.Presentation;

[Apartment(ApartmentState.STA)]
public sealed class AccessibilityBehaviorTests
{
    [Test]
    public void ContrastPaletteSwapsToSystemColorsAndBack()
    {
        var own = new SolidColorBrush(Colors.Bisque);
        var fill = new SolidColorBrush(Colors.Transparent);
        var element = new Border();
        element.Resources["Background"] = own;
        element.Resources["Fill"] = own;
        var palette = new ContrastPaletteBehavior
        {
            Palette = new ResourceDictionary { ["Background"] = SystemColors.WindowBrushKey, ["Fill"] = fill }
        };
        Interaction.GetBehaviors(element).Add(palette);

        palette.Apply(contrast: true);
        Assert.That(element.Resources["Background"], Is.SameAs(element.FindResource(SystemColors.WindowBrushKey)));
        Assert.That(element.Resources["Fill"], Is.SameAs(fill));

        palette.Apply(contrast: false);
        Assert.That(element.Resources["Background"], Is.SameAs(own));
        Assert.That(element.Resources["Fill"], Is.SameAs(own));
    }

    [Test]
    public void ContrastPaletteWaitsForResourcesReadAfterIt()
    {
        var element = new Border();
        element.BeginInit();
        var palette = new ContrastPaletteBehavior
        {
            Palette = new ResourceDictionary { ["Background"] = SystemColors.WindowBrushKey }
        };
        Interaction.GetBehaviors(element).Add(palette);
        var own = new SolidColorBrush(Colors.Bisque);
        element.Resources["Background"] = own;
        element.EndInit();

        palette.Apply(contrast: false);
        Assert.That(element.Resources["Background"], Is.SameAs(own));
    }

    [TestCase(Key.OemPlus, 1.0, 1.1)]
    [TestCase(Key.Add, 1.0, 1.1)]
    [TestCase(Key.OemMinus, 1.1, 1.0)]
    [TestCase(Key.Subtract, 1.1, 1.0)]
    [TestCase(Key.D0, 2.0, 1.0)]
    [TestCase(Key.NumPad0, 0.5, 1.0)]
    [TestCase(Key.OemPlus, ZoomKeysBehavior.MaxZoom, ZoomKeysBehavior.MaxZoom)]
    [TestCase(Key.OemMinus, ZoomKeysBehavior.MinZoom, ZoomKeysBehavior.MinZoom)]
    public void ZoomKeysStepWithinLimits(Key key, double zoom, double expected) =>
        Assert.That(ZoomKeysBehavior.ZoomAfter(key, zoom), Is.EqualTo(expected).Within(1e-9));

    [Test]
    public void OtherKeysDoNotZoom() => Assert.That(ZoomKeysBehavior.ZoomAfter(Key.C, 1), Is.Null);
}
