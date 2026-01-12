using System;
using System.Globalization;
using System.Windows.Data;

namespace FastExplorer.Helpers.Converter
{
    /// <summary>
    /// アイコンサイズに応じて、アイコン表示（WrapPanel）での各アイテム幅を返すコンバーター。
    /// テキストを折り返しつつ、横スクロールを不要にするための固定幅を決めます。
    /// </summary>
    public class IconSizeToItemWidthConverter : IValueConverter
    {
        public object Convert(object value, Type targetType, object parameter, CultureInfo culture)
        {
            if (value is double d)
            {
                // だいたい「アイコン + 余白 + 2行くらいの名前」を見やすくする幅
                if (d <= 32) return 96d;
                if (d <= 64) return 120d;
                return 160d; // 128など
            }
            return 120d;
        }

        public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture)
            => throw new NotImplementedException();
    }
}

