using System.Windows.Media;

namespace FastExplorer.Models
{
    /// <summary>
    /// 一覧表示用のタグ（アイコン＋表示名）モデル
    /// </summary>
    public sealed class TagBadge
    {
        public string Key { get; init; } = string.Empty;
        public string DisplayName { get; init; } = string.Empty;
        public Brush Brush { get; init; } = Brushes.DodgerBlue;
    }
}

