namespace FastExplorer.Models
{
    /// <summary>
    /// エクスプローラーのタブを表すクラス
    /// </summary>
    public partial class ExplorerTab : ObservableObject
    {
        /// <summary>
        /// タブの一意のIDを取得または設定します
        /// </summary>
        public string Id { get; set; } = Guid.NewGuid().ToString();

        /// <summary>
        /// タブのタイトルを取得または設定します
        /// </summary>
        [ObservableProperty]
        private string _title = string.Empty;

        [ObservableProperty]
        [NotifyPropertyChangedFor(nameof(CanClose))]
        private bool _isLocked;

        public bool CanClose => !IsLocked;

        [ObservableProperty]
        private string? _groupId;

        /// <summary>
        /// 現在表示しているパスを取得または設定します
        /// </summary>
        [ObservableProperty]
        [NotifyPropertyChangedFor(nameof(ParentPath))]
        private string _currentPath = string.Empty;

        public string ParentPath
        {
            get
            {
                if (string.IsNullOrWhiteSpace(CurrentPath)) return string.Empty;
                try
                {
                    var path = System.IO.Path.TrimEndingDirectorySeparator(CurrentPath);
                    return System.IO.Path.GetDirectoryName(path) ?? path;
                }
                catch (ArgumentException) { return CurrentPath; }
            }
        }

        /// <summary>
        /// タブに関連付けられたViewModelを取得または設定します
        /// </summary>
        public ViewModels.Pages.ExplorerViewModel ViewModel { get; set; } = null!;

        /// <summary>
        /// アイテムが読み込まれたかどうかを示す値
        /// </summary>
        public bool IsItemsLoaded { get; set; } = false;
    }
}

