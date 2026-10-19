using System.Globalization;
using System.Windows.Data;

namespace FastExplorer.Helpers.Converter;

/// <summary>Preserves the WPF-UI ring's height / 8 stroke without using its internal converter.</summary>
public sealed class ProgressRingStrokeConverter : IValueConverter
{
    public object Convert(object value, Type targetType, object parameter, CultureInfo culture) => value is double height ? height / 8 : 12d;
    public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture) => Binding.DoNothing;
}
