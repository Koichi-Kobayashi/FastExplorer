using System.Globalization;
using System.Windows.Data;

namespace FastExplorer.Helpers.Converter;

internal sealed class ActivePaneToBooleanConverter : IMultiValueConverter
{
    public object Convert(object[] values, Type targetType, object? parameter, CultureInfo culture) =>
        values is [int activePane, int paneColumn] && paneColumn == (activePane == 2 ? 2 : 0);

    public object[] ConvertBack(object value, Type[] targetTypes, object? parameter, CultureInfo culture) =>
        throw new NotSupportedException();
}
