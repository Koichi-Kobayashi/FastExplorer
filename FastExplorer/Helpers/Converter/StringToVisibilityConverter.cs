using System;
using System.Globalization;
using System.Windows;
using System.Windows.Data;

namespace FastExplorer.Helpers.Converter
{
    /// <summary>
    /// 文字列をVisibilityに変換するコンバーター
    /// 空文字列またはnullの場合はCollapsed、それ以外の場合はVisibleを返します
    /// </summary>
    public class StringToVisibilityConverter : IValueConverter
    {
        public object Convert(object value, Type targetType, object parameter, CultureInfo culture)
        {
            if (value is string str)
            {
                return string.IsNullOrWhiteSpace(str) ? Visibility.Collapsed : Visibility.Visible;
            }
            return Visibility.Collapsed;
        }

        public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture)
        {
            throw new NotImplementedException();
        }
    }
}

