using System;
using System.Globalization;
using System.Windows;
using System.Windows.Data;

namespace FastExplorer.Helpers.Converter
{
    /// <summary>
    /// ブール値をGridLengthに変換するコンバーター
    /// </summary>
    public class BooleanToGridLengthConverter : IValueConverter
    {
        /// <summary>
        /// 値を変換します
        /// </summary>
        /// <param name="value">変換する値（bool）</param>
        /// <param name="targetType">変換先の型</param>
        /// <param name="parameter">変換パラメータ（表示時の幅、例: "350"）</param>
        /// <param name="culture">カルチャ情報</param>
        /// <returns>値がtrueの場合は指定された幅、falseの場合は0</returns>
        public object Convert(object value, Type targetType, object parameter, CultureInfo culture)
        {
            if (value is bool boolValue && boolValue)
            {
                // パラメータから幅を取得（デフォルトは350）
                if (parameter is string widthString && double.TryParse(widthString, out var width))
                {
                    return new GridLength(width);
                }
                return new GridLength(350); // デフォルト値
            }
            return new GridLength(0); // 非表示の場合は幅0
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
