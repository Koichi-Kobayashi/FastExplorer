using System;
using System.Globalization;
using System.Windows.Data;

namespace FastExplorer.Helpers.Converter
{
    /// <summary>
    /// ドライブカードの幅を「利用可能幅」から計算します。
    /// - 横スクロールを出さず、幅に応じて 1～N 列で折り返すためのカード幅を返します。
    /// </summary>
    public sealed class DriveCardWidthConverter : IValueConverter
    {
        public object Convert(object value, Type targetType, object parameter, CultureInfo culture)
        {
            try
            {
                // ItemsControl.ActualWidth を想定
                if (value is not double availableWidth || double.IsNaN(availableWidth) || availableWidth <= 0)
                    return 300d; // 初期値

                const double gap = 12.0;      // カード間の横間隔（Marginと合わせる）
                const double minWidth = 240.0; // これ未満にはしない（狭いときは1列）
                const int maxCols = 3;

                // 端数誤差で折り返しが暴れないように少し余裕を見る
                var w = availableWidth - 1.0;

                // 何列入るか（minWidth と gap を考慮）
                var cols = (int)Math.Floor((w + gap) / (minWidth + gap));
                if (cols < 1) cols = 1;
                if (cols > maxCols) cols = maxCols;

                // 1列のときは幅いっぱい
                if (cols == 1)
                    return Math.Max(120.0, w);

                // 列数に応じて等分（間隔分を差し引く）
                var cardWidth = (w - gap * (cols - 1)) / cols;
                return Math.Max(120.0, cardWidth);
            }
            catch
            {
                return 300d;
            }
        }

        public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture)
            => throw new NotImplementedException();
    }
}

