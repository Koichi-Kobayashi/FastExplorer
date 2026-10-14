using System.Globalization;
using System.Windows.Data;

namespace FastExplorer.Helpers.Converter;

public sealed class TabTagWidthConverter : IValueConverter
{
    public object Convert(object value, Type targetType, object parameter, CultureInfo culture) =>
        value is double width && (double.IsNaN(width) || width >= 160) ? Visibility.Visible : Visibility.Collapsed;
    public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture) => Binding.DoNothing;
}
