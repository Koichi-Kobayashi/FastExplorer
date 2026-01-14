using System;
using System.Globalization;
using System.Windows.Data;

namespace FastExplorer.Helpers.Converter
{
    /// <summary>
    /// ドライブカード表示用に、利用可能幅から列数(1～3)を計算します。
    /// - 幅に応じて列数を変え、横スクロール無しで見切れを防ぎます。
    /// </summary>
    public sealed class DriveColumnsConverter : IValueConverter
    {
        public object Convert(object value, Type targetType, object parameter, CultureInfo culture)
        {
            try
            {
                if (value is not double availableWidth || double.IsNaN(availableWidth) || availableWidth <= 0)
                    return 1;

                // Homeページ内の StackPanel(Margin=16) を考慮して左右余白を差し引く
                // (厳密に取るのは難しいので、過小にならない程度に保守的に)
                var w = availableWidth - 32.0; // 左右16px程度
                if (w <= 0)
                    return 1;

                const double minCardWidth = 320.0; // 1カードが無理なく収まる最小幅（現テンプレート基準）
                const double gap = 12.0;           // カード間の余白（Margin等）

                // 3列→2列→1列 の順で入るか判定（安定性優先）
                if (w >= (minCardWidth * 3) + (gap * 2))
                    return 3;
                if (w >= (minCardWidth * 2) + gap)
                    return 2;
                return 1;
            }
            catch
            {
                return 1;
            }
        }

        public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture)
            => throw new NotImplementedException();
    }
}

