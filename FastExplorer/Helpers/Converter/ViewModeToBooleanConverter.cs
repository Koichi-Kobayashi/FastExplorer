using System;
using System.Globalization;
using System.Windows.Data;
using FastExplorer.Models;

namespace FastExplorer.Helpers.Converter
{
    /// <summary>
    /// ViewMode列挙型をブール値に変換するコンバーター
    /// </summary>
    public class ViewModeToBooleanConverter : IValueConverter
    {
        public object Convert(object value, Type targetType, object parameter, CultureInfo culture)
        {
            if (value is ViewMode viewMode && parameter is ViewMode targetViewMode)
            {
                return viewMode == targetViewMode;
            }
            return false;
        }

        public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture)
        {
            return value is true && parameter is ViewMode mode && Enum.IsDefined(mode) ? mode : Binding.DoNothing;
        }
    }
}

