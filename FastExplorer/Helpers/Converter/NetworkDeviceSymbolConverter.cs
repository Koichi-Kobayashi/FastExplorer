using System.Globalization;
using System.Windows.Data;
using FastExplorer.Models;
using Wpf.Ui.Controls;

namespace FastExplorer.Helpers.Converter;

public sealed class NetworkDeviceSymbolConverter : IValueConverter
{
    public object Convert(object value, Type targetType, object parameter, CultureInfo culture) => value switch
    {
        NetworkDeviceCategory.Computer => SymbolRegular.Desktop24,
        NetworkDeviceCategory.Scanner => SymbolRegular.Scan24,
        NetworkDeviceCategory.Printer => SymbolRegular.Print24,
        NetworkDeviceCategory.Multifunction => SymbolRegular.Print24,
        _ => SymbolRegular.PlugConnected24
    };
    public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture) => throw new NotSupportedException();
}
