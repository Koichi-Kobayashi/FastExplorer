using System.Collections.ObjectModel;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using FastExplorer.Data;
using Microsoft.Data.Sqlite;

namespace FastExplorer.ViewModels.Windows
{
    /// <summary>
    /// タグ編集ダイアログのViewModel
    /// </summary>
    public partial class TagEditDialogViewModel : ObservableObject
    {
        private readonly string _filePath;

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
        public TagEditDialogViewModel(string filePath)
        {
            _filePath = filePath;
            FilePathDisplay = filePath;
        }

        #endregion

        #region メソッド

        /// <summary>
        /// タグ情報を読み込みます
        /// </summary>
        public async Task LoadTagsAsync(CancellationToken cancellationToken = default)
        {
            try
            {
                var dbPath = DbInitializer.GetDbPath();
                if (!System.IO.File.Exists(dbPath))
                {
                    Tags.Clear();
                    return;
                }

                await using var conn = new SqliteConnection($"Data Source={dbPath}");
                await conn.OpenAsync(cancellationToken).ConfigureAwait(false);

                // すべてのタグキーを取得
                var allTagKeys = await TagKeysRepository.GetAllTagKeysAsync(conn, null, cancellationToken).ConfigureAwait(false);

                // 現在付いているタグを取得
                var currentTags = await TagAssignmentsRepository.GetTagsForPathAsync(conn, _filePath, null, cancellationToken).ConfigureAwait(false);
                var currentTagKeys = new HashSet<string>(currentTags.Select(t => t.key), StringComparer.OrdinalIgnoreCase);

                // タグ一覧を作成
                var tagsList = new List<TagItemViewModel>();
                foreach (var tagKey in allTagKeys)
                {
                    tagsList.Add(new TagItemViewModel
                    {
                        Key = tagKey.key,
                        DisplayName = tagKey.displayName,
                        Color = tagKey.color,
                        IsChecked = currentTagKeys.Contains(tagKey.key)
                    });
                }

                // UIスレッドで更新
                System.Windows.Application.Current?.Dispatcher.Invoke(() =>
                {
                    Tags.Clear();
                    foreach (var tag in tagsList)
                    {
                        Tags.Add(tag);
                    }
                });
            }
            catch (Exception)
            {
                // エラーが発生した場合は空のリストを設定
                System.Windows.Application.Current?.Dispatcher.Invoke(() =>
                {
                    Tags.Clear();
                });
            }
        }

        /// <summary>
        /// タグを保存します
        /// </summary>
        public async Task<bool> SaveTagsAsync(CancellationToken cancellationToken = default)
        {
            try
            {
                // ファイルパスの検証
                if (string.IsNullOrWhiteSpace(_filePath))
                {
                    return false;
                }

                // ファイルが存在することを確認（念のため）
                if (!System.IO.File.Exists(_filePath) && !System.IO.Directory.Exists(_filePath))
                {
                    // ファイルが存在しない場合でも、タグの設定は続行（ファイルが削除された後でもタグ情報を保持する場合がある）
                }

                var dbPath = DbInitializer.GetDbPath();
                if (!System.IO.File.Exists(dbPath))
                {
                    return false;
                }

                await using var conn = new SqliteConnection($"Data Source={dbPath}");
                await conn.OpenAsync(cancellationToken).ConfigureAwait(false);

                // チェックされているタグのキーを取得
                var selectedTagKeys = Tags
                    .Where(t => t.IsChecked)
                    .Select(t => t.Key)
                    .ToList();

                // ログ出力は不要

                // タグを設定（データベースのtag_assignmentsテーブルのみを更新、ファイルシステムには一切影響しない）
                var (added, removed) = await TagAssignmentsRepository.SetTagsAsync(
                    conn,
                    _filePath,
                    selectedTagKeys,
                    null,
                    cancellationToken).ConfigureAwait(false);

                // ログ出力は不要

                return true;
            }
            catch (Exception)
            {
                return false;
            }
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
