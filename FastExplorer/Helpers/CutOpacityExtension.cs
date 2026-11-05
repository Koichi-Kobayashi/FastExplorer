using System.Globalization;
using System.Windows.Data;
using System.Windows.Markup;
using FastExplorer.Services;

namespace FastExplorer.Helpers;

// Only realized icon/name bindings listen to the snapshot. No item subscriptions,
// collection refreshes, icon notifications, or changes to row virtualization.
public sealed class CutOpacityExtension : MarkupExtension
{
    public bool Icon { get; set; }
    public override object ProvideValue(IServiceProvider serviceProvider)
    {
        var binding = new MultiBinding { Mode = BindingMode.OneWay, Converter = Converter.Instance };
        binding.Bindings.Add(new Binding("FullPath"));
        binding.Bindings.Add(new Binding(nameof(CutClipboardState.Revision)) { Source = CutClipboardState.Current });
        if (Icon) binding.Bindings.Add(new Binding("IsHidden"));
        return binding.ProvideValue(serviceProvider);
    }

    private sealed class Converter : IMultiValueConverter
    {
        internal static readonly Converter Instance = new();
        public object Convert(object[] values, Type targetType, object parameter, CultureInfo culture) =>
            values.Length > 2 && values[2] is true ? 0.5 :
            values[0] is string path && CutClipboardState.Current.Contains(path) ? 0.55 : 1.0;
        public object[] ConvertBack(object value, Type[] targetTypes, object parameter, CultureInfo culture) => throw new NotSupportedException();
    }
}
