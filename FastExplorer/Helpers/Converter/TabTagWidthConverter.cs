using System.Globalization;
using System.Windows.Data;

namespace FastExplorer.Helpers.Converter;

public sealed class TabTagWidthConverter : IValueConverter, IMultiValueConverter
{
    public object Convert(object value, Type targetType, object parameter, CultureInfo culture) =>
        value is double width && (double.IsNaN(width) || width >= 160) ? Visibility.Visible : Visibility.Collapsed;
    public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture) => Binding.DoNothing;

    public object Convert(object[] values, Type targetType, object parameter, CultureInfo culture)
    {
        double width = values.ElementAtOrDefault(0) is double requested ? requested : double.NaN;
        double maximum = values.ElementAtOrDefault(1) is double limit ? limit : double.PositiveInfinity;
        // Auto-sized headers can grow for the label, except when MaxWidth constrains them.
        return Convert(double.IsNaN(width) ? maximum : Math.Min(width, maximum), targetType, parameter, culture);
    }

    public object[] ConvertBack(object value, Type[] targetTypes, object parameter, CultureInfo culture) =>
        targetTypes.Select(_ => Binding.DoNothing).ToArray();
}
