using System.Globalization;
using System.Windows.Data;

namespace FastExplorer.Helpers.Converter
{
    /// <summary>
    /// 隠しファイル/フォルダのアイコン用不透明度コンバーター
    /// true (隠し) → 0.5 (半透明)、false → 1.0 (不透明)
    /// </summary>
    public class BoolToHiddenIconOpacityConverter : IValueConverter
    {
        public object Convert(object value, Type targetType, object parameter, CultureInfo culture)
        {
            return value is true ? 0.5 : 1.0;
        }

        public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture)
        {
            throw new NotImplementedException();
        }
    }
}
