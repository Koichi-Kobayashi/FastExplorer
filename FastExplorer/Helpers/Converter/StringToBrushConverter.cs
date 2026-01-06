using System.Globalization;
using System.Windows.Data;
using System.Windows.Media;

namespace FastExplorer.Helpers.Converter
{
    /// <summary>
    /// 文字列（#RRGGBB形式）をBrushに変換するコンバーター
    /// </summary>
    public class StringToBrushConverter : IValueConverter
    {
        public object? Convert(object? value, Type targetType, object? parameter, CultureInfo culture)
        {
            // Color型の場合はそのままSolidColorBrushに変換
            if (value is Color color)
            {
                return new SolidColorBrush(color);
            }

            // string型の場合は16進数文字列として解析
            if (value is string colorString && !string.IsNullOrWhiteSpace(colorString))
            {
                try
                {
                    // FastColorConverterを使用して高速に変換
                    var parsedColor = FastColorConverter.ParseHexColor(colorString);
                    return new SolidColorBrush(parsedColor);
                }
                catch
                {
                    return new SolidColorBrush(Colors.Gray);
                }
            }

            return new SolidColorBrush(Colors.Gray);
        }

        public object? ConvertBack(object? value, Type targetType, object? parameter, CultureInfo culture)
        {
            throw new NotImplementedException();
        }
    }
}
