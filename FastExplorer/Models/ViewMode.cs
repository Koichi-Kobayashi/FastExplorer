namespace FastExplorer.Models
{
    /// <summary>
    /// エクスプローラーの表示モード
    /// </summary>
    public enum ViewMode
    {
        /// <summary>
        /// 詳細表示（GridView形式、複数列表示）
        /// </summary>
        Details,

        /// <summary>
        /// リスト表示（1列のみ、名前のみ）
        /// </summary>
        List,

        /// <summary>
        /// タイル表示（アイコンとメタデータを表示）
        /// </summary>
        Tiles,

        /// <summary>
        /// アイコン表示（大）
        /// </summary>
        LargeIcons,

        /// <summary>
        /// アイコン表示（中）
        /// </summary>
        MediumIcons,

        /// <summary>
        /// アイコン表示（小）
        /// </summary>
        SmallIcons,

        /// <summary>
        /// コンテンツ表示（大きなアイコンとプレビュー情報）
        /// </summary>
        Content
    }
}

