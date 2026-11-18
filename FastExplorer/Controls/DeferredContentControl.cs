using System.Windows;
using System.Windows.Controls;

namespace FastExplorer.Controls;

/// <summary>Creates the content on first display and keeps the realized view for later use.</summary>
public sealed class DeferredContentControl : ContentControl
{
    public static readonly DependencyProperty DeferredTemplateProperty = DependencyProperty.Register(
        nameof(DeferredTemplate), typeof(DataTemplate), typeof(DeferredContentControl),
        new PropertyMetadata(null, (owner, _) => ((DeferredContentControl)owner).ApplyDeferredTemplate()));

    public DataTemplate? DeferredTemplate
    {
        get => (DataTemplate?)GetValue(DeferredTemplateProperty);
        set => SetValue(DeferredTemplateProperty, value);
    }

    public DeferredContentControl() => IsVisibleChanged += (_, _) => ApplyDeferredTemplate();

    private void ApplyDeferredTemplate()
    {
        if (IsVisible && DeferredTemplate is { } template)
            SetCurrentValue(ContentTemplateProperty, template);
    }
}
