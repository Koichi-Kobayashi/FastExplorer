using System.Globalization;
using System.Windows.Data;
using System.Windows.Media;

namespace FastExplorer.Helpers
{
    /// <summary>
    /// 文字列（#RRGGBB形式）をBrushに変換するコンバーター
    /// </summary>
    public class StringToBrushConverter : IValueConverter
    {
        public object? Convert(object? value, Type targetType, object? parameter, CultureInfo culture)
        {
            if (value is not string colorString || string.IsNullOrWhiteSpace(colorString))
                return new SolidColorBrush(Colors.Gray);

            try
            {
                // FastColorConverterを使用して高速に変換
                var color = FastColorConverter.ParseHexColor(colorString);
                return new SolidColorBrush(color);
            }
            catch
            {
                return new SolidColorBrush(Colors.Gray);
            }
        }

        public object? ConvertBack(object? value, Type targetType, object? parameter, CultureInfo culture)
        {
            throw new NotImplementedException();
        }
    }
}
