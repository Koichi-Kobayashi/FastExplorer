using System.Collections.ObjectModel;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using FastExplorer.Data;
using FastExplorer.Services;
using FastExplorer.Views.Windows;
using Microsoft.Data.Sqlite;
using Wpf.Ui.Controls;
using MessageBox = Wpf.Ui.Controls.MessageBox;
using MessageBoxResult = Wpf.Ui.Controls.MessageBoxResult;

namespace FastExplorer.ViewModels.Pages
{
    /// <summary>
    /// タグ設定ページのViewModel
    /// </summary>
    public partial class TagsSettingsViewModel : ObservableObject
    {
        #region プロパティ

        /// <summary>
        /// タグ一覧
        /// </summary>
        [ObservableProperty]
        private ObservableCollection<TagItemViewModel> _tags = new();

        #endregion

        #region メソッド

        /// <summary>
        /// タグ一覧を読み込みます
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

                // すべてのタグキーを取得（is_systemを含む）
                var allTagKeys = await TagKeysRepository.GetAllTagKeysWithSystemAsync(conn, null, cancellationToken).ConfigureAwait(false);

                // タグ一覧を作成
                var tagsList = new List<TagItemViewModel>();
                foreach (var tagKey in allTagKeys)
                {
                    tagsList.Add(new TagItemViewModel
                    {
                        Key = tagKey.key,
                        DisplayName = tagKey.displayName,
                        Color = tagKey.color,
                        SortOrder = tagKey.sortOrder,
                        IsSystem = tagKey.isSystem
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
        /// タグを編集します
        /// </summary>
        [RelayCommand]
        private async Task EditTagAsync(TagItemViewModel? tag)
        {
            if (tag == null) return;

            // システムタグは編集不可
            if (tag.IsSystem)
            {
                var messageBox = new MessageBox
                {
                    Title = "エラー",
                    Content = "システムタグは編集できません。",
                    PrimaryButtonText = "OK"
                };
                await messageBox.ShowDialogAsync();
                return;
            }

            var dialog = new TagKeyEditDialog(tag.Key, tag.DisplayName, tag.Color, tag.SortOrder);
            if (dialog.ShowDialog() == true)
            {
                // タグ一覧を再読み込み
                await LoadTagsAsync();
            }
        }

        /// <summary>
        /// タグを削除します
        /// </summary>
        [RelayCommand]
        private async Task DeleteTagAsync(TagItemViewModel? tag)
        {
            if (tag == null) return;

            // システムタグは削除不可
            if (tag.IsSystem)
            {
                var messageBox = new MessageBox
                {
                    Title = "エラー",
                    Content = "システムタグは削除できません。",
                    PrimaryButtonText = "OK"
                };
                await messageBox.ShowDialogAsync();
                return;
            }

            // 確認ダイアログ
            var confirmMessageBox = new MessageBox
            {
                Title = "確認",
                Content = $"タグ「{tag.DisplayName}」を削除しますか？",
                PrimaryButtonText = "削除",
                CloseButtonText = "キャンセル"
            };
            var result = await confirmMessageBox.ShowDialogAsync();
            if (result != MessageBoxResult.Primary)
            {
                return;
            }

            try
            {
                var dbPath = DbInitializer.GetDbPath();
                if (!System.IO.File.Exists(dbPath))
                {
                    return;
                }

                await using var conn = new SqliteConnection($"Data Source={dbPath}");
                await conn.OpenAsync();

                // パスに設定されているかチェック
                var hasAssignments = await TagKeysRepository.CheckTagHasAssignmentsAsync(conn, tag.Key);
                if (hasAssignments)
                {
                    var errorMessageBox = new MessageBox
                    {
                        Title = "エラー",
                        Content = "このタグはパスに設定されているため削除できません。",
                        PrimaryButtonText = "OK"
                    };
                    await errorMessageBox.ShowDialogAsync();
                    return;
                }

                // タグを削除
                await TagKeysRepository.DeleteTagKeyAsync(conn, tag.Key);

                // ナビゲーション等へタグ変更を通知
                TagChangeNotifier.NotifyTagsChanged();

                // タグ一覧を再読み込み
                await LoadTagsAsync();
            }
            catch (Exception ex)
            {
                var errorMessageBox = new MessageBox
                {
                    Title = "エラー",
                    Content = $"タグの削除に失敗しました: {ex.Message}",
                    PrimaryButtonText = "OK"
                };
                await errorMessageBox.ShowDialogAsync();
            }
        }

        /// <summary>
        /// タグを新規作成します
        /// </summary>
        [RelayCommand]
        private async Task CreateTagAsync()
        {
            var dialog = new TagCreateDialog();
            if (dialog.ShowDialog() == true)
            {
                // タグ一覧を再読み込み
                await LoadTagsAsync();
            }
        }

        /// <summary>
        /// タグ設定済みファイル一覧を表示します
        /// </summary>
        [RelayCommand]
        private void ShowTaggedFiles()
        {
            var dialog = new TaggedFilesListDialog();
            dialog.ShowDialog();
        }

        #endregion
    }

    /// <summary>
    /// タグアイテムのViewModel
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
        /// 表示順
        /// </summary>
        [ObservableProperty]
        private int _sortOrder;

        /// <summary>
        /// システムタグかどうか
        /// </summary>
        [ObservableProperty]
        private bool _isSystem;
    }
}
