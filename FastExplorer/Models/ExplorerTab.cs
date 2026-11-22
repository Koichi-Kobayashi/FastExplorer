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

        [ObservableProperty]
        private bool _isHomeQuickAccessExpanded = true;

        [ObservableProperty]
        private bool _isHomeDrivesExpanded = true;

        [ObservableProperty]
        private bool _isHomeNetworkPlacesExpanded = true;

        [ObservableProperty]
        private bool _isHomeRecentFilesExpanded = true;

        /// <summary>
        /// 現在表示しているパスを取得または設定します
        /// </summary>
        [ObservableProperty]
        [NotifyPropertyChangedFor(nameof(ParentPath))]
        [NotifyPropertyChangedFor(nameof(TagToolTip))]
        [NotifyPropertyChangedFor(nameof(HasTabToolTip))]
        private string _currentPath = string.Empty;

        [ObservableProperty]
        private string _folderTagLabel = string.Empty;

        private string[] _folderTagNames = Array.Empty<string>();
        internal int TagLoadGeneration { get; set; }
        public bool HasTabToolTip => !string.IsNullOrWhiteSpace(CurrentPath) || _folderTagNames.Length > 0;

        public string TagToolTip => _folderTagNames.Length == 0 ? CurrentPath :
            CurrentPath + "\n\n" + Helpers.LocalizationHelper.GetString("Tags", "タグ") + ":\n" + string.Join("\n", _folderTagNames);

        internal void SetFolderTags(IEnumerable<string> names)
        {
            _folderTagNames = names.ToArray();
            FolderTagLabel = Services.TabTagPresentation.Label(_folderTagNames);
            OnPropertyChanged(nameof(TagToolTip));
            OnPropertyChanged(nameof(HasTabToolTip));
        }

        internal void RefreshTagToolTip() => OnPropertyChanged(nameof(TagToolTip));

        partial void OnCurrentPathChanged(string value)
        {
            ++TagLoadGeneration;
            SetFolderTags(Array.Empty<string>());
            Services.TabTagPresentation.RequestRefresh(this);
        }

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

