using System;
using System.Globalization;
using System.Windows;
using System.Windows.Data;
using FastExplorer.Models;

namespace FastExplorer.Helpers.Converter
{
    /// <summary>
    /// 列挙型をVisibilityに変換するコンバーター
    /// </summary>
    public class EnumToVisibilityConverter : IValueConverter
    {
        /// <summary>
        /// 値を変換します
        /// </summary>
        /// <param name="value">変換する値（列挙型）</param>
        /// <param name="targetType">変換先の型</param>
        /// <param name="parameter">変換パラメータ（列挙型の名前を表す文字列）</param>
        /// <param name="culture">カルチャ情報</param>
        /// <returns>値がパラメータで指定された列挙値と等しい場合はVisible、それ以外の場合はCollapsed</returns>
        public object Convert(object value, Type targetType, object parameter, CultureInfo culture)
        {
            if (value == null || parameter == null)
                return Visibility.Collapsed;

            if (value is PreviewType previewType && parameter is string enumString)
            {
                if (Enum.TryParse<PreviewType>(enumString, out var enumValue))
                {
                    return previewType == enumValue ? Visibility.Visible : Visibility.Collapsed;
                }
            }

            return Visibility.Collapsed;
        }

        /// <summary>
        /// 値を逆変換します（使用しない）
        /// </summary>
        public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture)
        {
            throw new NotImplementedException();
        }
    }
}
