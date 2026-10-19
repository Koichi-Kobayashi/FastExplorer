using System.Windows;

namespace FastExplorer.Helpers;

/// <summary>Exposes Loaded/Unloaded as a bindable state for animation trigger conditions.</summary>
public static class ElementLoadState
{
    public static readonly DependencyProperty TrackProperty = DependencyProperty.RegisterAttached("Track", typeof(bool), typeof(ElementLoadState), new PropertyMetadata(false, Changed));
    private static readonly DependencyPropertyKey IsLoadedPropertyKey = DependencyProperty.RegisterAttachedReadOnly("IsLoaded", typeof(bool), typeof(ElementLoadState), new PropertyMetadata(false));
    public static readonly DependencyProperty IsLoadedProperty = IsLoadedPropertyKey.DependencyProperty;
    public static bool GetTrack(DependencyObject element) => (bool)element.GetValue(TrackProperty);
    public static void SetTrack(DependencyObject element, bool value) => element.SetValue(TrackProperty, value);
    public static bool GetIsLoaded(DependencyObject element) => (bool)element.GetValue(IsLoadedProperty);
    private static void Changed(DependencyObject sender, DependencyPropertyChangedEventArgs args)
    {
        if (sender is not FrameworkElement element) return;
        if ((bool)args.NewValue) { element.Loaded += Loaded; element.Unloaded += Unloaded; }
        else { element.Loaded -= Loaded; element.Unloaded -= Unloaded; }
        element.SetValue(IsLoadedPropertyKey, (bool)args.NewValue && element.IsLoaded);
    }
    private static void Loaded(object sender, RoutedEventArgs args) => ((FrameworkElement)sender).SetValue(IsLoadedPropertyKey, true);
    private static void Unloaded(object sender, RoutedEventArgs args) => ((FrameworkElement)sender).SetValue(IsLoadedPropertyKey, false);
}
