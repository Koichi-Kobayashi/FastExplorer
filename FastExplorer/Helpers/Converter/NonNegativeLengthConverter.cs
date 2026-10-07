using System.Globalization;
using System.Windows.Data;

namespace FastExplorer.Helpers.Converter;

// DataGridのレイアウト丸めで生じる負のオフセットを、Widthに有効な値へ補正する。
public sealed class NonNegativeLengthConverter : IValueConverter
{
    public object Convert(object value, Type targetType, object parameter, CultureInfo culture)
        => value is double length && double.IsFinite(length) ? Math.Max(0, length) : 0d;

    public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture)
        => Binding.DoNothing;
}
