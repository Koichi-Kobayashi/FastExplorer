using System.Collections.ObjectModel;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using FastExplorer.Data;
using FastExplorer.Services;

namespace FastExplorer.ViewModels.Windows
{
    /// <summary>
    /// タグ編集ダイアログのViewModel
    /// </summary>
    public partial class TagEditDialogViewModel : ObservableObject
    {
        private readonly string _filePath;
        private readonly TagDatabaseService _database;
        private readonly TagCollectionLoader<TagItemViewModel> _loader = new();
        private int _loadRevision;
        private bool _hasLoaded;

        [ObservableProperty]
        [NotifyPropertyChangedFor(nameof(CanSave))]
        private bool _isLoading;
        [ObservableProperty]
        [NotifyPropertyChangedFor(nameof(CanSave))]
        private bool _isSaving;
        public bool CanSave => _hasLoaded && !IsLoading && !IsSaving;

        #region プロパティ

        /// <summary>
        /// ファイルのフルパス
        /// </summary>
        [ObservableProperty]
        private string _filePathDisplay = string.Empty;

        /// <summary>
        /// タグ一覧（チェックボックス付き）
        /// </summary>
        [ObservableProperty]
        private ObservableCollection<TagItemViewModel> _tags = new();

        #endregion

        #region コンストラクタ

        /// <summary>
        /// <see cref="TagEditDialogViewModel"/>クラスの新しいインスタンスを初期化します
        /// </summary>
        /// <param name="filePath">編集対象のファイルパス</param>
        public TagEditDialogViewModel(string filePath, TagDatabaseService? database = null)
        {
            _filePath = filePath;
            _database = database ?? new();
            FilePathDisplay = filePath;
        }

        #endregion

        #region メソッド

        /// <summary>
        /// タグ情報を読み込みます
        /// </summary>
        public async Task LoadTagsAsync(CancellationToken cancellationToken = default)
        {
            if (IsSaving) return;
            int revision = ++_loadRevision;
            _hasLoaded = false;
            IsLoading = true;
            try
            {
                bool loaded = await _loader.LoadAsync(ct => _database.ReadAsync<ObservableCollection<TagItemViewModel>?>(async (conn, token) =>
                {
                    var all = await TagKeysRepository.GetAllTagKeysAsync(conn, null, token);
                    var current = await TagAssignmentsRepository.GetTagsForPathAsync(conn, _filePath, null, token);
                    var keys = current.Select(t => t.key).ToHashSet(StringComparer.OrdinalIgnoreCase);
                    return new ObservableCollection<TagItemViewModel>(all.Select(t => new TagItemViewModel
                    {
                        Key = t.key, DisplayName = t.displayName, Color = t.color, IsChecked = keys.Contains(t.key)
                    }));
                }, null, ct), items => Tags = items, cancellationToken);
                if (revision == _loadRevision) _hasLoaded = loaded;
            }
            finally
            {
                if (revision == _loadRevision)
                {
                    IsLoading = false;
                    OnPropertyChanged(nameof(CanSave));
                }
            }
        }

        /// <summary>
        /// タグを保存します
        /// </summary>
        public async Task<bool> SaveTagsAsync(CancellationToken cancellationToken = default)
        {
            if (!CanSave || string.IsNullOrWhiteSpace(_filePath)) return false;
            // チェック状態はUI側で確定し、待機中の編集を保存対象に混ぜない。
            var selected = Tags.Where(t => t.IsChecked).Select(t => t.Key).ToArray();
            IsSaving = true;
            try
            {
                string[] changedKeys = Array.Empty<string>();
                bool saved = await _database.WriteAsync(async (conn, ct) =>
                {
                    await using var tx = (Microsoft.Data.Sqlite.SqliteTransaction)await conn.BeginTransactionAsync(ct);
                    var before = await TagLookupRepository.GetTagsByPathsAsync(conn, new[] { _filePath }, tx, ct);
                    changedKeys = selected.Concat(before.Values.SelectMany(tags => tags).Select(tag => tag.key)).Distinct().ToArray();
                    await TagAssignmentsRepository.SetTagsAsync(conn, _filePath, selected, tx, ct);
                    await tx.CommitAsync(ct);
                }, cancellationToken);
                if (saved) TagAssignmentsChangeNotifier.NotifyTagAssignmentsChanged(changedKeys, new[] { _filePath });
                return saved;
            }
            catch { return false; }
            finally { IsSaving = false; }
        }

        #endregion
    }

    /// <summary>
    /// タグアイテムのViewModel（チェックボックス付き）
    /// </summary>
    public partial class TagItemViewModel : ObservableObject
    {
        /// <summary>
        /// タグキー（tag_keys.key）
        /// </summary>
        [ObservableProperty]
        private string _key = string.Empty;

        /// <summary>
        /// 表示名
        /// </summary>
        [ObservableProperty]
        private string _displayName = string.Empty;

        /// <summary>
        /// 色（#RRGGBB形式）
        /// </summary>
        [ObservableProperty]
        private string _color = string.Empty;

        /// <summary>
        /// チェックされているかどうか
        /// </summary>
        [ObservableProperty]
        private bool _isChecked;
    }
}
