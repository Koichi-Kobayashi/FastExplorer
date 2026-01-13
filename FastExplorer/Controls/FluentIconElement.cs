using FluentIcons.Common;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using Wpf.Ui.Controls;

namespace FastExplorer.Controls;

/// <summary>
/// Wpf.Ui の <see cref="IconElement"/> スロットで FluentIcons.Wpf の <see cref="FluentIcons.Wpf.FluentIcon"/> を使うためのラッパー。
/// </summary>
public sealed class FluentIconElement : IconElement
{
    public static readonly DependencyProperty IconProperty = DependencyProperty.Register(
        nameof(Icon),
        typeof(Icon),
        typeof(FluentIconElement),
        new PropertyMetadata(Icon.Tag, static (d, _) => ((FluentIconElement)d).UpdateChild())
    );

    public static readonly DependencyProperty IconVariantProperty = DependencyProperty.Register(
        nameof(IconVariant),
        typeof(IconVariant),
        typeof(FluentIconElement),
        new PropertyMetadata(IconVariant.Filled, static (d, _) => ((FluentIconElement)d).UpdateChild())
    );

    public static readonly DependencyProperty FontSizeProperty = DependencyProperty.Register(
        nameof(FontSize),
        typeof(double),
        typeof(FluentIconElement),
        new PropertyMetadata(20d, static (d, _) => ((FluentIconElement)d).UpdateChild())
    );

    public Icon Icon
    {
        get => (Icon)GetValue(IconProperty);
        set => SetValue(IconProperty, value);
    }

    public IconVariant IconVariant
    {
        get => (IconVariant)GetValue(IconVariantProperty);
        set => SetValue(IconVariantProperty, value);
    }

    public double FontSize
    {
        get => (double)GetValue(FontSizeProperty);
        set => SetValue(FontSizeProperty, value);
    }

    private FluentIcons.Wpf.FluentIcon? _icon;

    protected override UIElement InitializeChildren()
    {
        _icon = new FluentIcons.Wpf.FluentIcon
        {
            HorizontalAlignment = HorizontalAlignment.Center,
            VerticalAlignment = VerticalAlignment.Center,
        };

        UpdateChild();
        return _icon;
    }

    protected override void OnForegroundChanged(DependencyPropertyChangedEventArgs args)
    {
        base.OnForegroundChanged(args);
        UpdateChild();
    }

    private void UpdateChild()
    {
        if (_icon is null)
            return;

        _icon.Icon = Icon;
        _icon.IconVariant = IconVariant;
        _icon.FontSize = FontSize;
        _icon.Foreground = Foreground;
    }
}

