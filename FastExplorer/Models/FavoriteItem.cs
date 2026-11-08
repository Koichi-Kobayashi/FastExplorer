namespace FastExplorer.Models
{
    using System.Text.Json.Serialization;
    using FastExplorer.Helpers;

    /// <summary>
    /// お気に入りアイテムを表すクラス
    /// </summary>
    public class FavoriteItem
    {
        /// <summary>
        /// お気に入りの一意のIDを取得または設定します
        /// </summary>
        public string Id { get; set; } = Guid.NewGuid().ToString();

        /// <summary>
        /// お気に入りの表示名を取得または設定します
        /// </summary>
        public string Name { get; set; } = string.Empty;

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? NameResourceKey { get; set; }

        [JsonIgnore]
        public string DisplayName => NameResourceKey is { } key ? LocalizationHelper.GetString(key, Name) : Name;

        /// <summary>
        /// お気に入りのパスを取得または設定します
        /// </summary>
        public string Path { get; set; } = string.Empty;

        // 旧形式の JSON にはこのプロパティがないため、従来の表示を引き継ぐ。
        public bool IsPinned { get; set; } = true;
    }
}


