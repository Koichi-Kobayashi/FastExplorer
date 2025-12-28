using System.Windows.Media;

namespace FastExplorer.DesignTime
{
    /// <summary>
    /// デザイン時専用のカラースウォッチ
    /// 実行時ロジックとは完全に切り離す
    /// </summary>
    public sealed class DesignTimeColorSwatch
    {
        public string Family { get; set; } = "";
        public int Shade { get; set; }
        public string Hex { get; set; } = "#FFFFFF";

        public string DisplayName => $"{Family} {Shade}";

        public Brush Brush =>
            new SolidColorBrush(
                (Color)ColorConverter.ConvertFromString(Hex));
    }
}
